import { app, BrowserWindow, clipboard, dialog, ipcMain, Menu, protocol, safeStorage, session as electronSession, shell, type IpcMainInvokeEvent, type MenuItemConstructorOptions } from "electron";
import { existsSync, promises as fsp, statSync } from "node:fs";
import path from "node:path";
import { randomUUID } from "node:crypto";
import { EXTENSIONS, formatFromName, fromSystemError, IMAGE_EXTENSIONS, isImageName, LEGACY_EXTENSIONS, replaceExt, TakiError, type DocFormat, type ExportFormat } from "@taki/core";
import { IPC, type ExportRequest, type MenuCommand, type Result, type SaveRequest, type ShellEvent } from "../shared/api";
import { AiKeyBaseUrlSchema, AiKeySchema, AiProviderCfgSchema, AiProviderIdSchema, AiRequestSchema, AiRunIdSchema, AiBatchBeginSchema, DocIdSchema, ExportRequestSchema, KV_MAX_BYTES, RenderPdfSchema, KvNamespaceSchema, OpenModesSchema, PathsSchema, RecoveryMetaSchema, SaveRequestSchema, SessionTabsSchema, SettingsPatchSchema, LegacyPasswordSchema } from "../shared/schemas";
import { AI_RESPONSE_MAX_BYTES } from "@taki/ai-provider";
import { sniff } from "@taki/zip-gate";
import { copyDisplayName, FileService, MAX_OPEN_BYTES } from "./file-service";
import { integrationStatus, mcpLaunch, registerIntegration } from "./integrations";
import { AiManager, applyAiConfigPatch, assertAiConfigAllowed } from "./ai";
import { applyOrgPolicyAtStartup, assertKvWriteAllowed, assertMcpRegisterAllowed, settingsPolicyHooks } from "./org";
import { getPolicy, loadPolicy, setPolicy } from "./policy";
import { envProxyFor, makeSecureFetch } from "./netfetch";
import { dedupePrompt, ProxyCredStore } from "./proxyauth";
import { makeProxyPrompt } from "./proxyauth-dialog";
import { renderSectionedPdf } from "./wordpdf";
import { conversionInfo, findLibreOffice, runBuiltin, runLibreOffice } from "./legacy";
import { inspectLegacy, legacyKindFromName } from "@taki/legacy-import";
import { imagesToPdfDocument, readImageHead } from "./images";
import { assertImageSize, imageInfo, sniffImage } from "@taki/pdf-ops";
import { collabConfigFrom, effectiveOpenMode, isLockArtifact, LockManager, loadDeviceId, HEARTBEAT_MS } from "./locks";
import { CatalogService, KV_CATALOGS, KV_TRUST } from "./catalog";
import { CatalogEntryIdSchema, CatalogKeySchema, CatalogUrlSchema, InstalledTemplateIdSchema } from "../shared/schemas";
import { HistoryStore, KvStore, RecentStore, RecoveryStore, SessionStore, SettingsStore, TemplateStore } from "./stores";
import { SyncService } from "./sync";
import { isLaunchableOutput, PathGrants } from "./grants";
import { APP_ORIGIN, APP_SCHEME, appProtocolHandler } from "./app-protocol";
import { makeClipboardPasteHandler } from "./clipboard-read";

/** Loại sự kiện nhập được coi là thao tác chủ ý của người dùng (không tính di chuột/cuộn). */
const USER_GESTURE_INPUTS = new Set<string>(["mouseDown", "mouseUp", "keyDown", "rawKeyDown", "char", "gestureTap", "touchStart", "touchEnd"]);
let lastUserInputAt = 0;

// Biến môi trường dành cho phát triển/kiểm thử: KHÔNG có tác dụng ở bản đóng gói (người dùng/kẻ khác không thể
// dùng chúng để nạp trang lạ vào cửa sổ có cầu nối taki, đổi hồ sơ, hay chạy nhiều phiên bản song song).
const devEnv = (name: string) => (app.isPackaged ? undefined : process.env[name]);
const isDev = !!devEnv("TAKI_DEV_URL");
if (devEnv("TAKI_USER_DATA")) app.setPath("userData", devEnv("TAKI_USER_DATA")!);
// app:// phục vụ giao diện (thay file://) — phải đăng ký trước sự kiện ready.
protocol.registerSchemesAsPrivileged([{ scheme: APP_SCHEME, privileges: { standard: true, secure: true, supportFetchAPI: true, stream: true, codeCache: true } }]);

const userData = app.getPath("userData");
const recent = new RecentStore(userData);
const settings = new SettingsStore(userData, settingsPolicyHooks(getPolicy));
const session = new SessionStore(userData);
const recovery = new RecoveryStore(path.join(userData, "recovery"));
const templatesDir = app.isPackaged ? path.join(process.resourcesPath, "templates") : path.join(app.getAppPath(), "taki/templates");
const kv = new KvStore(path.join(userData, "kv"));
/** TPL-01: mẫu cài từ kho trực tuyến nằm ở userData/templates (installed + cache). */
/**
 * Proxy hệ thống (TPL-01/AG-04): Electron hỏi cấu hình của hệ điều hành/PAC (Chromium cũng đọc HTTPS_PROXY trên Linux).
 * Trước khi app sẵn sàng hoặc khi lỗi → biến môi trường HTTPS_PROXY/HTTP_PROXY/NO_PROXY.
 */
async function systemProxy(u: string): Promise<string> {
  const env = envProxyFor(new URL(u));
  try {
    if (!app.isReady()) return env;
    const r = await electronSession.defaultSession.resolveProxy(u);
    return r && r.trim().toUpperCase() !== "DIRECT" ? r : env;
  } catch {
    return env;
  }
}
// Đăng nhập proxy (407 Basic / SOCKS5): chỉ ở Main; ghi nhớ mã hóa safeStorage; hộp thoại riêng của Main.
const proxyAuth = { store: new ProxyCredStore(path.join(userData, "proxy-auth.bin"), safeStorage), prompt: dedupePrompt(makeProxyPrompt(() => win)) };
const catalog = new CatalogService({ dir: path.join(userData, "templates"), kv, policy: () => getPolicy(), resolveProxy: systemProxy, proxyAuth });
const templates = new TemplateStore(templatesDir, catalog);
const history = new HistoryStore(path.join(userData, "history"));
// COLLAB-01: khóa sửa trên thư mục dùng chung (docs/P2_DAC_TA.md §4).
const locks = new LockManager({ deviceId: loadDeviceId(userData), userName: async () => (await settings.get()).displayName?.trim() ?? "", config: () => collabConfigFrom(getPolicy().policy) });
// AG-04: gọi nhà cung cấp AI qua proxy công ty (nếu có); không chặn địa chỉ nội bộ (Ollama/LLM nội bộ hợp lệ).
const aiFetch = makeSecureFetch({ resolveProxy: systemProxy, maxResponseBytes: AI_RESPONSE_MAX_BYTES, proxyAuth });
const ai = new AiManager(path.join(userData, "ai-keys.bin"), safeStorage, async () => (await settings.get()).aiConfig, ((u: string, init: Parameters<typeof aiFetch>[1]) => aiFetch(u, { ...init, allowPrivate: true })) as never, getPolicy);

// SYNC-01: đồng bộ hồ sơ, cấu hình, cài đặt qua thư mục đám mây/NAS (docs/P2_DAC_TA.md §3).
const sync = new SyncService({
  userData,
  kv,
  settings,
  getPolicy,
  onApplied: (namespaces) => send({ type: "sync-applied", namespaces }),
  onStatus: () => send({ type: "sync-status" }),
});
kv.onChange = (ns) => sync.markDirty(ns);
settings.onChange = () => sync.markDirty("settings");

/**
 * Quyền đường dẫn (bảo mật): renderer chỉ dùng được đường dẫn đến từ nguồn do Main sở hữu — xem grants.ts.
 * TAKI_E2E_GRANT_ALL chỉ có tác dụng ở bản chưa đóng gói (kiểm thử E2E gửi đường dẫn trực tiếp).
 */
const grants = new PathGrants({
  grantAll: !app.isPackaged && process.env.TAKI_E2E_GRANT_ALL === "1",
  trusted: async (p) =>
    !!files.findByPath(p) ||
    lastOutputs.has(p) ||
    (await recent.has(p)) ||
    (await session.load()).some((t) => t.path === p) ||
    (await recovery.list()).some((m) => m.sourcePath === p),
});

let win: BrowserWindow | null = null;
let dirtyCount = 0;
let quitConfirmed = false;
const pendingPaths: string[] = [];
/** Giao diện đã đăng ký nhận sự kiện và lấy hàng đợi mở tệp (xem takePendingPaths). */
let rendererReady = false;
/** Mở tệp từ hệ điều hành: gửi ngay nếu giao diện sẵn sàng, nếu không thì xếp hàng chờ giao diện tự lấy. */
function deliverOpenPaths(paths: string[]) {
  if (!paths.length) return;
  if (rendererReady && win) send({ type: "open-paths", paths });
  else pendingPaths.push(...paths);
}

const FILTER_NAMES: Record<string, string> = {
  docx: "Văn bản Word",
  xlsx: "Bảng tính Excel",
  pptx: "PowerPoint",
  pdf: "PDF",
  html: "HTML",
  md: "Markdown",
  csv: "CSV",
  tsv: "TSV",
  png: "Ảnh PNG",
  txt: "Văn bản thuần",
};

const files = new FileService(
  {
    async chooseSavePath(suggestedName, format) {
      return chooseSave(suggestedName, format);
    },
  },
  (target) => history.snapshot(target),
  // COLLAB-01: không ghi lên tệp người khác đang giữ khóa — trừ "Lưu" bình thường của tài liệu đang sửa
  // (người dùng đã chọn "Vẫn sửa"); khi chính sách bắt buộc tôn trọng khóa thì từ chối cả trường hợp đó.
  async (target, info) => {
    const lock = await locks.foreign(target).catch(() => null);
    if (!lock) return;
    const cfg = collabConfigFrom(getPolicy().policy);
    const plainSave = info.mode === "save" && info.ontoSource && !info.readOnly;
    if (!plainSave || cfg.enforceLocks) throw new TakiError("FILE_LOCKED", "collabLocked");
  },
);

async function chooseSave(suggestedName: string, format: DocFormat | ExportFormat): Promise<string | null> {
  const s = await settings.get();
  const exts = (EXTENSIONS as Record<string, string[]>)[format] ?? [`.${format}`];
  const name = replaceExt(suggestedName || "tai-lieu", exts[0]);
  // Móc kiểm thử E2E: thay hộp thoại hệ thống bằng thư mục cố định (chỉ khi biến môi trường được đặt).
  if (process.env.TAKI_E2E_SAVE_DIR && !app.isPackaged) return path.join(process.env.TAKI_E2E_SAVE_DIR, name);
  const defaultPath = s.outputFolder && existsSync(s.outputFolder) ? path.join(s.outputFolder, name) : path.join(app.getPath("documents"), name);
  const r = await dialog.showSaveDialog(win!, {
    defaultPath,
    filters: [{ name: FILTER_NAMES[format] ?? format, extensions: exts.map((e) => e.slice(1)) }],
    properties: ["createDirectory", "showOverwriteConfirmation"],
  });
  if (r.canceled || !r.filePath) return null;
  let p = r.filePath;
  if (!exts.some((e) => p.toLowerCase().endsWith(e))) p += exts[0];
  grants.grant(p);
  return p;
}

function send(e: ShellEvent) {
  win?.webContents.send(IPC.event, e);
}

/** Chỉ chấp nhận IPC từ khung chính của cửa sổ ứng dụng (xác thực caller). */
function assertSender(e: IpcMainInvokeEvent | Electron.IpcMainEvent) {
  if (!win || e.sender !== win.webContents || e.senderFrame !== win.webContents.mainFrame) throw new TakiError("PERMISSION_DENIED", "sender");
}

function handle<A extends unknown[], T>(channel: string, fn: (...args: A) => Promise<T> | T) {
  ipcMain.handle(channel, async (e, ...args) => {
    assertSender(e);
    return fn(...(args as A));
  });
}

/** Như handle() (đã kiểm người gửi) nhưng chuyển cả sự kiện cho bộ xử lý cần kiểm thêm (cửa sổ đang có tiêu điểm…). */
function handleWithEvent<T>(channel: string, fn: (e: IpcMainInvokeEvent, ...args: unknown[]) => Promise<T> | T) {
  ipcMain.handle(channel, async (e, ...args) => {
    assertSender(e);
    return fn(e, ...args);
  });
}

async function wrap<T>(fn: () => Promise<T>): Promise<Result<T>> {
  try {
    return { ok: true, value: await fn() };
  } catch (e) {
    const err = e instanceof TakiError ? e : fromSystemError(e);
    if (!(e instanceof TakiError)) console.error("[taki]", err.code, (e as Error)?.message);
    return { ok: false, error: err.toPayload() };
  }
}

/** Lý do mà bộ chuyển có sẵn không xử lý được nhưng LibreOffice (nếu có trên máy) thì có thể. */
const LO_FALLBACK = new Set(["legacy.rtf", "legacy.biff5", "legacy.word95", "legacy.htmlDoc"]);

/** docId của bản sao đã chuyển → đường dẫn tệp gốc (để chuyển lại bằng LibreOffice). */
const legacySources = new Map<string, string>();

/** Định dạng cũ/ODF/có macro → bản sao OOXML chưa đặt tên; tệp gốc chỉ được đọc. */
async function openLegacy(p: string, password?: string) {
  const bytes = await files.readSource(p);
  const name = path.basename(p);
  let r;
  try {
    r = await runBuiltin(bytes, name, undefined, password);
  } catch (e) {
    // RTF, Excel 5.0/95: bộ chuyển có sẵn không đọc được → dùng LibreOffice nếu máy có (không bắt buộc).
    const detail = e instanceof TakiError ? e.detail : undefined;
    if (detail && LO_FALLBACK.has(detail) && findLibreOffice()) {
      const lo = await runLibreOffice(bytes, name);
      const ref = files.registerUntitled(lo.format, replaceExt(name, "." + lo.format));
      legacySources.set(ref.id, p);
      return { ref, bytes: lo.bytes, sniff: { format: lo.format, status: "editable" as const, warnings: [] }, converted: conversionInfo({ kind: legacyKindFromName(name)!, notes: [], fonts: [], legacyVnFonts: [] }, name, "libreoffice") };
    }
    throw e;
  }
  const ref = files.registerUntitled(r.format, replaceExt(name, "." + r.format));
  const converted = conversionInfo(r, name, "builtin");
  // Tệp có mật khẩu người dùng: LibreOffice chạy ngầm không nhận được mật khẩu → không đề nghị "chuyển lại bằng LibreOffice".
  // (Chỉ "chống sửa" — mật khẩu mặc định VelvetSweatshop — thì LibreOffice tự mở được.)
  if (r.decrypted && r.passwordUsed) converted.libreOffice = false;
  else legacySources.set(ref.id, p);
  return { ref, bytes: r.bytes, sniff: { format: r.format, status: "editable" as const, warnings: [] }, converted };
}

/** Ảnh (một hoặc nhiều) → một PDF mới chưa đặt tên; tệp ảnh gốc chỉ được đọc (PDF-05). */
async function openImages(paths: string[]) {
  for (const p of paths) await grants.assert(p);
  const r = await imagesToPdfDocument(paths, (p) => files.checkSource(p));
  const ref = files.registerUntitled("pdf", r.displayName);
  return { ref, bytes: r.bytes, sniff: { format: "pdf" as const, status: "editable" as const, warnings: [] }, converted: r.converted };
}

async function openOne(p: string, requested?: "edit" | "readOnly" | "copy") {
  await grants.assert(p);
  if (isLockArtifact(p)) throw new TakiError("FORMAT_UNSUPPORTED", "lockFile");
  if (isImageName(p)) return openImages([p]);
  // Không ghi vào tệp gốc → không cần khóa cộng tác; luôn mở thành bản sao.
  if (legacyKindFromName(p)) return openLegacy(p);
  const cfg = collabConfigFrom(getPolicy().policy);
  const lock = requested === "copy" ? null : await locks.foreign(p).catch(() => null);
  const mode = effectiveOpenMode(requested, lock, cfg);
  if (mode === "copy") return files.openCopy(p, copyDisplayName(p));
  const doc = await files.open(p, { readOnly: mode === "readOnly" });
  await recent.add(p);
  // Chỉ đọc do khóa cộng tác (kể cả khi khóa vừa biến mất giữa lúc hỏi và lúc mở) — khác với thiếu quyền ghi.
  if (mode === "readOnly") {
    doc.collabReadOnly = true;
    if (lock) doc.lockedBy = lock;
  }
  // Chỉ giữ khóa khi thật sự mở để sửa; ghi khóa thất bại không chặn việc mở.
  if (doc.ref.access === "readwrite" && doc.ref.path) await locks.acquire(doc.ref.path).catch(() => false);
  return doc;
}

/** Phân loại ảnh chỉ bằng phần đầu tệp (không giải mã): kích thước, giới hạn điểm ảnh, TIFF chưa hỗ trợ. */
async function classifyImage(p: string, name: string) {
  const unsupported = (size: number, reasonKey: string) => ({ path: p, name, size, sniff: { format: null, status: "unsupported" as const, reasonKey, warnings: [] } });
  try {
    const st = await fsp.stat(p);
    if (!st.isFile()) return unsupported(0, "sniff.imageCorrupt");
    if (st.size > MAX_OPEN_BYTES) return unsupported(st.size, "sniff.imageTooLarge");
    // JPEG: đi qua từng đoạn tới SOF (đoạn XMP/ICC lớn không làm phân loại sai).
    const head = await readImageHead(p, st.size);
    const kind = sniffImage(head);
    if (!kind) return unsupported(st.size, "sniff.imageCorrupt");
    try {
      assertImageSize(imageInfo(head));
    } catch (e) {
      const d = (e as TakiError).detail;
      // TIFF: IFD sau nằm ngoài phần đầu đã đọc → chỉ kiểm đầy đủ khi chuyển đổi (trong worker).
      if (d !== "image.tiffRange" || head.length >= st.size) return unsupported(st.size, d === "image.tooLarge" ? "sniff.imageTooLarge" : kind === "tiff" && /^image\.tiff(Compression|Bits)?$/.test(d ?? "") && (e as TakiError).code === "FORMAT_UNSUPPORTED" ? "sniff.imageTiff" : "sniff.imageCorrupt");
    }
    return { path: p, name, size: st.size, sniff: { format: "pdf" as const, status: "needsConversion" as const, reasonKey: "sniff.image", warnings: [] } };
  } catch {
    return unsupported(0, "sniff.imageCorrupt");
  }
}

/**
 * Phiên in dùng chung (một lần, không tạo phiên mới mỗi lần in): không chia sẻ với cửa sổ chính, không JS, chặn
 * mọi yêu cầu mạng. HTML in được phục vụ từ bộ nhớ qua giao thức riêng `taki-print:` (URL data: bị Chromium giới
 * hạn ~2 MB nên tài liệu dài/có ảnh không in/xuất được).
 */
const PRINT_SCHEME = "taki-print";
const printDocs = new Map<string, string>();
let printSes: Electron.Session | null = null;
function printSession(): Electron.Session {
  if (printSes) return printSes;
  const ses = electronSession.fromPartition("taki-print", { cache: false });
  ses.webRequest.onBeforeRequest((d, cb) => cb({ cancel: !/^(taki-print|data|blob|about|devtools|chrome):/i.test(d.url) }));
  ses.setPermissionRequestHandler((_wc, _p, cb) => cb(false));
  ses.protocol.handle(PRINT_SCHEME, (req) => {
    const id = req.url.slice(`${PRINT_SCHEME}://doc/`.length);
    const html = printDocs.get(id);
    return html === undefined ? new Response("", { status: 404 }) : new Response(html, { headers: { "content-type": "text/html; charset=utf-8" } });
  });
  printSes = ses;
  return ses;
}
function printWindow(): BrowserWindow {
  return new BrowserWindow({ show: false, webPreferences: { javascript: false, sandbox: true, session: printSession() } });
}
/** Giới hạn thời gian cho một bước dựng (tài liệu hỏng/khổng lồ không treo tiến trình chính). */
function withTimeout<T>(p: Promise<T>, ms: number, what: string): Promise<T> {
  let t: NodeJS.Timeout | undefined;
  return Promise.race([p, new Promise<T>((_r, rej) => (t = setTimeout(() => rej(new TakiError("PROCESS_FAILED", `timeout:${what}`)), ms)))]).finally(() => clearTimeout(t));
}
/** Nạp HTML in vào cửa sổ in (qua taki-print:, chỉ tồn tại trong lúc nạp). */
async function loadPrintHtml(w: BrowserWindow, html: string): Promise<void> {
  const id = randomUUID();
  printDocs.set(id, html);
  try {
    await withTimeout(w.loadURL(`${PRINT_SCHEME}://doc/${id}`), 60_000, "load");
  } finally {
    printDocs.delete(id);
  }
}
const PRINT_PDF_TIMEOUT = 300_000;

/** Một lần dựng HTML → PDF trong cửa sổ in cô lập (khổ theo @page của HTML). */
async function renderHtml(html: string, size?: { widthPt: number; heightPt: number }): Promise<Uint8Array> {
  const w = printWindow();
  try {
    await loadPrintHtml(w, html);
    const pdf = await withTimeout(
      w.webContents.printToPDF({
        printBackground: true,
        margins: { top: 0, bottom: 0, left: 0, right: 0 },
        preferCSSPageSize: true,
        ...(size ? { pageSize: { width: size.widthPt / 72, height: size.heightPt / 72 } } : {}),
      }),
      PRINT_PDF_TIMEOUT,
      "pdf",
    );
    return new Uint8Array(pdf);
  } finally {
    w.destroy();
  }
}

async function htmlToPdf(html: string, opts: ExportRequest["pdfOptions"] = {}): Promise<Uint8Array> {
  // DOC-05: tài liệu Word gửi nội dung theo section → khổ trang, đầu/chân trang, đánh số đúng từng section.
  if (opts?.sections?.length) {
    const total = opts.sections.reduce((n, x) => n + x.html.length, 0);
    if (total > 300 * 1024 * 1024) throw new TakiError("PROCESS_FAILED", "pdfTooLarge");
    return renderSectionedPdf(opts.sections, !!opts.evenAndOdd, renderHtml);
  }
  const render = async (hf?: { header: string; footer: string }, pageRanges?: string) => {
    const w = printWindow();
    try {
      await loadPrintHtml(w, html);
      const pdf = await w.webContents.printToPDF({
        printBackground: true,
        landscape: opts?.landscape ?? false,
        pageSize: (typeof opts?.pageSize === "object" ? { width: opts.pageSize.width, height: opts.pageSize.height } : opts?.pageSize) ?? "A4",
        margins: { top: 0, bottom: 0, left: 0, right: 0 },
        preferCSSPageSize: true,
        ...(hf ? { displayHeaderFooter: true, headerTemplate: hf.header || "<span></span>", footerTemplate: hf.footer || "<span></span>" } : {}),
        ...(pageRanges ? { pageRanges } : {}),
      });
      return new Uint8Array(pdf);
    } finally {
      w.destroy();
    }
  };
  const hf = opts?.headerFooter;
  const base = await render(hf?.default);
  if (!hf || (!hf.first && !hf.even)) return base;
  // Trang đầu / trang chẵn dùng mẫu riêng: dựng thêm bản PDF với mẫu đó rồi thay đúng trang (bố cục giống hệt).
  const { PDFDocument } = await import("pdf-lib");
  const doc = await PDFDocument.load(base);
  // Chỉ dựng lại đúng các trang cần mẫu khác (pageRanges) — tài liệu dài không phải dựng toàn bộ lần nữa.
  const swap = async (tpl: { header: string; footer: string }, pick: (i: number) => boolean) => {
    const idx = doc.getPageIndices().filter(pick);
    if (!idx.length) return;
    const other = await PDFDocument.load(await render(tpl, idx.map((i) => i + 1).join(",")));
    const n = Math.min(idx.length, other.getPageCount());
    const copied = await doc.copyPages(other, Array.from({ length: n }, (_, k) => k));
    for (let k = 0; k < n; k++) {
      doc.removePage(idx[k]);
      doc.insertPage(idx[k], copied[k]);
    }
  };
  if (hf.even) await swap(hf.even, (i) => i % 2 === 1);
  if (hf.first) await swap(hf.first, (i) => i === 0);
  return new Uint8Array(await doc.save());
}

/** Lỗi có mã của SyncService (policyLocked, folderUnreachable) → TakiError để renderer hiển thị. */
async function syncCall<T>(fn: () => Promise<T>): Promise<T> {
  try {
    return await fn();
  } catch (err) {
    const code = (err as { code?: string }).code;
    if (code === "policyLocked") throw new TakiError("PERMISSION_DENIED", "syncPolicyLocked");
    if (code === "folderUnreachable") throw new TakiError("NOT_FOUND", "syncFolderUnreachable");
    throw err;
  }
}

function registerIpc() {
  handle(IPC.takePendingPaths, () => {
    rendererReady = true;
    return pendingPaths.splice(0);
  });
  handle(IPC.policyGet, () => getPolicy());
  handle(IPC.info, () => ({
    version: app.getVersion(),
    platform: process.platform,
    arch: process.arch,
    electron: process.versions.electron,
    userData,
    cliHint: "node taki/office.mjs cli --help",
  }));

  handle(IPC.historyList, (docId: unknown) => {
    const ref = files.get(DocIdSchema.parse(docId));
    return ref?.path ? history.list(ref.path) : [];
  });
  handle(IPC.historyRead, (docId: unknown, id: unknown) =>
    wrap(async () => {
      const ref = files.get(DocIdSchema.parse(docId));
      if (!ref?.path) throw new TakiError("NOT_FOUND");
      return history.read(ref.path, String(id));
    }),
  );

  handle(IPC.aiStatus, () => ai.status());
  handle(IPC.aiRun, (id: unknown, req: unknown) => wrap(() => ai.run(AiRunIdSchema.parse(id), AiRequestSchema.parse(req))));
  handle(IPC.aiCancel, (id: unknown) => ai.cancel(AiRunIdSchema.parse(id)));
  handle(IPC.aiBatchBegin, (b: unknown) => wrap(() => ai.beginBatch(AiBatchBeginSchema.parse(b))));
  handle(IPC.aiModels, (cfg: unknown) => wrap(() => ai.listModels(AiProviderCfgSchema.parse(cfg))));
  handle(IPC.aiTest, (cfg: unknown) => wrap(() => ai.test(AiProviderCfgSchema.parse(cfg))));
  handle(IPC.aiSetKey, (p: unknown, key: unknown, baseUrl: unknown) =>
    wrap(async () => {
      await ai.setKey(AiProviderIdSchema.parse(p), AiKeySchema.parse(key), AiKeyBaseUrlSchema.parse(baseUrl) || undefined);
      return true;
    }),
  );

  handle(IPC.kvGet, (ns: unknown) => kv.get(KvNamespaceSchema.parse(ns)));
  handle(IPC.kvSet, async (ns: unknown, value: unknown) => {
    const json = JSON.stringify(value ?? null);
    // Byte UTF-8 (không phải số đơn vị UTF-16) + giới hạn số namespace và tổng dung lượng.
    if (Buffer.byteLength(json, "utf8") > KV_MAX_BYTES) throw new TakiError("STORAGE_FULL", "kvTooLarge");
    const name = KvNamespaceSchema.parse(ns);
    await kv.assertQuota(name, json);
    assertKvWriteAllowed(getPolicy(), name);
    // Danh mục mẫu + khóa đã tin chỉ đổi qua catalog.add/remove (có bước đối chiếu dấu vân tay).
    if (name === KV_CATALOGS || name === KV_TRUST) throw new TakiError("PERMISSION_DENIED", "kvReserved");
    await kv.set(name, JSON.parse(json));
  });

  handle(IPC.pickFiles, async () => {
    const r = await dialog.showOpenDialog(win!, {
      properties: ["openFile", "multiSelections"],
      filters: [
        { name: "Tài liệu được hỗ trợ", extensions: ["docx", "xlsx", "pptx", "pdf", "html", "htm", "md", "markdown", "csv", "tsv", ...LEGACY_EXTENSIONS.map((e) => e.slice(1)), ...IMAGE_EXTENSIONS.map((e) => e.slice(1))] },
        { name: "Ảnh (mở thành PDF để OCR)", extensions: IMAGE_EXTENSIONS.map((e) => e.slice(1)) },
        { name: "Tất cả tệp", extensions: ["*"] },
      ],
    });
    if (r.canceled) return [];
    grants.grantAll(r.filePaths);
    return r.filePaths;
  });

  // Kéo thả: preload lấy đường dẫn thật bằng webUtils.getPathForFile(File) rồi báo cho Main (trang không gọi được kênh này).
  // Cấp đồng bộ (không await) để lệnh openPaths gửi ngay sau đó luôn thấy quyền; mở tệp vẫn kiểm tệp thường/đuôi/kích thước.
  ipcMain.on(IPC.grantDropped, (e, paths) => {
    assertSender(e);
    if (!Array.isArray(paths)) return;
    for (const p of paths.slice(0, 200)) if (typeof p === "string" && path.isAbsolute(p)) grants.grant(p);
  });

  handle(IPC.classify, async (paths: unknown) => {
    const list = PathsSchema.parse(paths);
    return Promise.all(
      list.map(async (p) => {
        const name = path.basename(p);
        const lower = p.toLowerCase();
        if (!(await grants.isGranted(p))) return { path: p, name, size: 0, sniff: { format: null, status: "unsupported" as const, reasonKey: "sniff.notGranted", warnings: [] } };
        if (path.isAbsolute(p) && !isLockArtifact(p) && isImageName(p)) return classifyImage(p, name);
        if (!path.isAbsolute(p) || isLockArtifact(p) || (!formatFromName(p) && !LEGACY_EXTENSIONS.some((e) => lower.endsWith(e))))
          return { path: p, name, size: 0, sniff: { format: null, status: "unsupported" as const, reasonKey: "sniff.unknown", warnings: [] } };
        try {
          const st = await fsp.stat(p);
          if (!st.isFile()) throw new Error("notFile");
          if (st.size > MAX_OPEN_BYTES) return { path: p, name, size: st.size, sniff: { format: null, status: "unsupported" as const, reasonKey: "sniff.unknown", warnings: [] } };
          const bytes = new Uint8Array(await fsp.readFile(p));
          const sn = await sniff(bytes, name);
          if (sn.status === "needsConversion") {
            // Kiểm nội dung thật: mật khẩu, BIFF5, RTF, hỏng → báo ngay trong hộp phân loại.
            const ins = await inspectLegacy(bytes, name);
            const loCanDo = !!ins.problem && LO_FALLBACK.has(ins.problem) && !!findLibreOffice();
            // DOC/XLS/PPT có mật khẩu RC4: mở được (hỏi mật khẩu khi mở) — hiện "Sẵn sàng · có mật khẩu".
            if (ins.encrypted && ins.rc4) return { path: p, name, size: st.size, sniff: { ...sn, warnings: [...sn.warnings, "encrypted"] } };
            if (ins.problem && !loCanDo) return { path: p, name, size: st.size, sniff: { format: null, status: "unsupported" as const, reasonKey: ins.problem, warnings: [] } };
          }
          return { path: p, name, size: st.size, sniff: sn };
        } catch {
          return { path: p, name, size: 0, sniff: { format: null, status: "unsupported" as const, reasonKey: "sniff.corrupt", warnings: [] } };
        }
      }),
    );
  });

  const launch = () =>
    mcpLaunch({ packaged: app.isPackaged, resourcesPath: process.resourcesPath, appPath: app.getAppPath(), execPath: process.execPath, docsDir: app.getPath("documents") });
  handle(IPC.integrationsStatus, () => integrationStatus());
  handle(IPC.integrationsLaunch, () => launch());
  handle(IPC.integrationsRegister, (id: unknown) =>
    wrap(async () => {
      if (id !== "claude" && id !== "codex") throw new TakiError("FEATURE_UNAVAILABLE");
      assertMcpRegisterAllowed(getPolicy());
      const r = await registerIntegration(id, launch());
      if (!r.ok) throw new TakiError("PROCESS_FAILED", r.out === "notInstalled" ? "notInstalled" : r.out);
      return r.out;
    }),
  );

  handle(IPC.collabCheck, async (paths: unknown) => {
    const cfg = collabConfigFrom(getPolicy().policy);
    return Promise.all(
      PathsSchema.parse(paths).map(async (p) => ({
        path: p,
        lock: files.findByPath(p) || !(await grants.isGranted(p)) ? null : await locks.foreign(p).catch(() => null),
        enforce: cfg.enabled && cfg.enforceLocks,
      })),
    );
  });

  handle(IPC.openPaths, async (paths: unknown, rawModes?: unknown) => {
    const list = PathsSchema.parse(paths);
    // Mở nhiều tệp: một tệp lỗi không chặn cả batch (CORE-01).
    const modes = OpenModesSchema.parse(rawModes) ?? {};
    // Nhiều ảnh mở cùng lúc → ghép thành MỘT PDF (theo thứ tự chọn); kết quả gắn vào ảnh đầu tiên.
    const imgs = list.filter((p) => isImageName(p) && !isLockArtifact(p));
    const combined = imgs.length > 1 ? wrap(() => openImages(imgs)) : null;
    return Promise.all(
      list.map((p) => {
        if (combined && imgs.includes(p)) return p === imgs[0] ? combined : Promise.resolve({ ok: true as const, value: null });
        return wrap(() => openOne(p, modes[p]));
      }),
    );
  });

  // Mở tệp DOC/XLS/PPT có mật khẩu: mật khẩu chỉ dùng cho lần chuyển này, không lưu, không ghi nhật ký.
  handle(IPC.legacyOpenWithPassword, (rawPath: unknown, rawPassword: unknown) =>
    wrap(async () => {
      const p = PathsSchema.parse([rawPath])[0];
      const password = LegacyPasswordSchema.parse(rawPassword);
      await grants.assert(p);
      if (!legacyKindFromName(p)) throw new TakiError("FORMAT_UNSUPPORTED", "legacy.unknown");
      return openLegacy(p, password);
    }),
  );

  handle(IPC.legacyReconvert, (docId: unknown) =>
    wrap(async () => {
      const id = DocIdSchema.parse(docId);
      const src = legacySources.get(id);
      if (!src) throw new TakiError("NOT_FOUND", "legacySource");
      const name = path.basename(src);
      const r = await runLibreOffice(await files.readSource(src), name);
      const ref = files.registerUntitled(r.format, replaceExt(name, "." + r.format));
      legacySources.set(ref.id, src);
      const kind = legacyKindFromName(name)!;
      return { ref, bytes: r.bytes, sniff: { format: r.format, status: "editable" as const, warnings: [] }, converted: conversionInfo({ kind, notes: [], fonts: [], legacyVnFonts: [] }, name, "libreoffice") };
    }),
  );
  handle(IPC.reload, (docId: unknown) => wrap(() => files.reload(DocIdSchema.parse(docId))));

  handle(IPC.save, (req: unknown) =>
    wrap(async () => {
      const r = SaveRequestSchema.parse(req) as SaveRequest;
      const before = files.get(r.docId)?.path ?? null;
      const res = await files.save(r);
      if (res && r.mode !== "saveCopy") {
        // COLLAB-01: đổi tệp (Lưu thành) → bỏ khóa cũ, giữ khóa tệp mới; ghi thời điểm lưu cho người khác thấy.
        if (before && before !== res.path) await locks.release(before).catch(() => undefined);
        await locks.markSaved(res.path).catch(() => undefined);
      }
      if (res) {
        await recent.add(res.path);
        if (r.mode !== "saveCopy") await recovery.discard(r.docId).catch(() => undefined);
      }
      return res;
    }),
  );

  handle(IPC.exportDoc, (req: unknown) =>
    wrap(async () => {
      const r = ExportRequestSchema.parse(req) as ExportRequest;
      // Snapshot đã chốt trước khi hỏi đường dẫn — không lấy nhầm trạng thái đổi trong lúc job chạy.
      let data: Uint8Array;
      if (r.format === "pdf" && (r.printHtml || r.pdfOptions?.sections?.length)) data = await htmlToPdf(r.printHtml ?? "", r.pdfOptions);
      else if (r.bytes) data = r.bytes;
      else throw new TakiError("FEATURE_UNAVAILABLE", "noPayload");
      const target = await chooseSave(r.suggestedName, r.format);
      if (!target) return null;
      await files.writeOutput(target, data);
      lastOutputs.add(target);
      return { path: target, name: path.basename(target) };
    }),
  );

  handle(IPC.renderPdf, (req: unknown) =>
    wrap(async () => {
      const r = RenderPdfSchema.parse(req) as { printHtml?: string; pdfOptions?: ExportRequest["pdfOptions"] };
      if (!r.printHtml && !r.pdfOptions?.sections?.length) throw new TakiError("FEATURE_UNAVAILABLE", "noPayload");
      return htmlToPdf(r.printHtml ?? "", r.pdfOptions);
    }),
  );

  handle(IPC.print, (html: unknown) =>
    wrap(async () => {
      if (typeof html !== "string") throw new TakiError("INVALID_FILE");
      // Móc kiểm thử E2E (chỉ bản chưa đóng gói): thay hộp thoại in bằng PDF của đúng trang in.
      if (process.env.TAKI_E2E_PRINT_DIR && !app.isPackaged) {
        const out = path.join(process.env.TAKI_E2E_PRINT_DIR, `in-${Date.now()}.pdf`);
        await fsp.writeFile(out, await renderHtml(html));
        return true;
      }
      const w = printWindow();
      try {
        await loadPrintHtml(w, html);
        return await new Promise<boolean>((resolve) => w.webContents.print({ printBackground: true }, (ok) => resolve(ok)));
      } finally {
        w.destroy();
      }
    }),
  );

  handle(IPC.closeDoc, async (docId: unknown) => {
    const id = DocIdSchema.parse(docId);
    const p = files.get(id)?.path;
    files.close(id);
    lastNotified.delete(id);
    lastCollab.delete(id);
    lastSaveSeen.delete(id);
    legacySources.delete(id);
    if (p && !files.findByPath(p)) await locks.release(p).catch(() => undefined);
  });
  handle(IPC.registerUntitled, (format: unknown, name: unknown) => {
    const f = String(format) as DocFormat;
    if (!["docx", "xlsx", "pptx", "pdf", "html", "md", "csv", "tsv"].includes(f)) throw new TakiError("FORMAT_UNSUPPORTED");
    return files.registerUntitled(f, String(name).slice(0, 200));
  });

  handle(IPC.recentList, () => recent.list());
  handle(IPC.recentPin, (p: unknown, pinned: unknown) => recent.pin(String(p), !!pinned));
  handle(IPC.recentRemove, (p: unknown) => recent.remove(String(p)));
  handle(IPC.recentLocate, (oldPath: unknown) =>
    wrap(async () => {
      // defaultPath chỉ lấy từ mục Gần đây thật (không để renderer khiến Main chạm đường dẫn tùy ý, vd. UNC).
      const known = typeof oldPath === "string" && (await recent.has(oldPath));
      const r = await dialog.showOpenDialog(win!, {
        properties: ["openFile"],
        defaultPath: known ? path.dirname(oldPath as string) : app.getPath("documents"),
        filters: [{ name: "Tài liệu được hỗ trợ", extensions: ["docx", "xlsx", "pptx", "pdf", "html", "htm", "md", "markdown", "csv", "tsv", ...LEGACY_EXTENSIONS.map((e) => e.slice(1))] }],
      });
      if (r.canceled || !r.filePaths[0]) return null;
      const picked = r.filePaths[0];
      grants.grant(picked);
      if (isLockArtifact(picked)) throw new TakiError("FORMAT_UNSUPPORTED", "lockFile");
      // COLLAB-01: cùng đường mở như mọi nơi khác (khóa người khác → hỏi chỉ đọc / bản sao / vẫn sửa).
      const already = files.findByPath(picked);
      const lock = already ? null : await locks.foreign(picked).catch(() => null);
      let mode: "edit" | "readOnly" | "copy" = "edit";
      if (lock) {
        const cfg = collabConfigFrom(getPolicy().policy);
        const enforce = cfg.enabled && cfg.enforceLocks;
        const buttons = ["Mở chỉ đọc", "Mở bản sao", ...(enforce ? [] : ["Vẫn sửa"]), "Hủy"];
        const when = lock.since ? ` từ ${new Date(lock.since).toLocaleTimeString("vi-VN", { hour: "2-digit", minute: "2-digit" })}` : "";
        const ans = await dialog.showMessageBox(win!, {
          type: "warning",
          title: "Tệp đang được sửa",
          message: `“${path.basename(picked)}” đang được ${lock.user} sửa${when}${lock.device ? ` (máy ${lock.device})` : ""}.`,
          detail: enforce ? "Tổ chức yêu cầu chờ người đó đóng tệp trước khi sửa." : "Nếu vẫn sửa, hai người có thể ghi đè thay đổi của nhau.",
          buttons,
          defaultId: 0,
          cancelId: buttons.length - 1,
          noLink: true,
        });
        const label = buttons[ans.response];
        if (label === "Hủy" || label === undefined) return null;
        mode = label === "Mở chỉ đọc" ? "readOnly" : label === "Mở bản sao" ? "copy" : "edit";
      }
      const doc = await openOne(picked, mode);
      if (known) await recent.replacePath(oldPath as string, picked);
      return doc;
    }),
  );

  handle(IPC.settingsGet, () => settings.get());
  handle(IPC.settingsSet, async (patch: unknown) => {
    const parsed = SettingsPatchSchema.parse(patch);
    // Đồng ý gửi đám mây gắn với origin, do Main tính: đổi nhà cung cấp/máy chủ → hủy đồng ý.
    if (parsed.aiConfig) parsed.aiConfig = applyAiConfigPatch((await settings.get()).aiConfig, parsed.aiConfig);
    if (parsed.aiConfig) assertAiConfigAllowed(getPolicy(), parsed.aiConfig);
    const next = await settings.set(parsed);
    applyMenu(next.nativeMenu);
    return next;
  });
  handle(IPC.settingsReset, async () => {
    const s = await settings.reset();
    applyMenu(s.nativeMenu);
    return s;
  });
  handle(IPC.syncStatus, () => sync.status());
  handle(IPC.syncChooseFolder, async () => {
    const r = await dialog.showOpenDialog(win!, { title: "Chọn thư mục đồng bộ", properties: ["openDirectory", "createDirectory"] });
    if (r.canceled || !r.filePaths[0]) return wrap(() => sync.status());
    return wrap(() => syncCall(() => sync.setFolder(r.filePaths[0])));
  });
  handle(IPC.syncDisable, () => wrap(() => syncCall(() => sync.setFolder(null))));
  handle(IPC.syncNow, async () => {
    await sync.syncNow();
    return sync.status();
  });
  handle(IPC.syncConflicts, () => sync.conflicts());
  handle(IPC.syncOpenConflicts, () =>
    wrap(async () => {
      const d = await sync.conflictsDir();
      // Hiện thư mục trong trình quản lý tệp — không "mở" (không bao giờ chạy) đối tượng ở đường dẫn đó.
      if (d) shell.showItemInFolder(d);
      return true;
    }),
  );
  handle(IPC.settingsOutputFolder, async () => {
    const r = await dialog.showOpenDialog(win!, { properties: ["openDirectory", "createDirectory"] });
    return r.canceled ? null : r.filePaths[0] ?? null;
  });

  handle(IPC.recoveryWrite, async (meta: unknown, bytes: unknown) => {
    if (!(bytes instanceof Uint8Array)) throw new TakiError("INVALID_FILE");
    const m = RecoveryMetaSchema.parse(meta);
    // sourcePath của bản phục hồi về sau được tin để mở lại → chỉ nhận đường dẫn đã được cấp.
    if (m.sourcePath) await grants.assert(m.sourcePath);
    await recovery.assertQuota(m.docId, bytes.byteLength);
    await recovery.write(m, bytes);
  });
  handle(IPC.recoveryList, () => recovery.list());
  handle(IPC.recoveryRead, (docId: unknown) => wrap(() => recovery.read(DocIdSchema.parse(docId))));
  handle(IPC.recoveryDiscard, (docId: unknown) => recovery.discard(DocIdSchema.parse(docId)));

  handle(IPC.sessionSave, async (tabs: unknown) => {
    // Phiên được tin khi khởi động lại → chỉ lưu đường dẫn đã được cấp.
    const list = SessionTabsSchema.parse(tabs);
    const ok = await Promise.all(list.map((t) => grants.isGranted(t.path)));
    await session.save(list.filter((_t, i) => ok[i]));
  });
  handle(IPC.sessionLoad, () => session.load());

  handle(IPC.templatesList, () => templates.list());
  handle(IPC.templatesRead, (id: unknown) => wrap(() => templates.read(String(id))));
  handle(IPC.catalogState, () => catalog.state());
  handle(IPC.catalogFetch, (url: unknown) => wrap(() => catalog.fetchCatalog(CatalogUrlSchema.parse(url))));
  handle(IPC.catalogPreview, (url: unknown, id: unknown) => wrap(() => catalog.preview(CatalogUrlSchema.parse(url), CatalogEntryIdSchema.parse(id))));
  handle(IPC.catalogProbe, (url: unknown) => wrap(() => catalog.probe(CatalogUrlSchema.parse(url))));
  handle(IPC.catalogAdd, (url: unknown, key: unknown) => wrap(() => catalog.add(CatalogUrlSchema.parse(url), CatalogKeySchema.parse(key))));
  handle(IPC.catalogRemove, (url: unknown) => wrap(() => catalog.remove(CatalogUrlSchema.parse(url))));
  handle(IPC.catalogInstall, (url: unknown, id: unknown) => wrap(() => catalog.install(CatalogUrlSchema.parse(url), CatalogEntryIdSchema.parse(id))));
  handle(IPC.catalogUninstall, (id: unknown) => wrap(() => catalog.uninstall(InstalledTemplateIdSchema.parse(id))));

  // Dán từ ruy-băng PowerPoint: Main đọc bảng tạm (renderer không có quyền clipboard-read) — chỉ cửa sổ đang có tiêu điểm.
  // Chỉ đọc ngay sau thao tác thật (phím/chuột) — lastInputAt cập nhật từ sự kiện nhập của webContents (xem createWindow).
  const readForPaste = makeClipboardPasteHandler({ appWindow: () => win, focusedWindow: () => BrowserWindow.getFocusedWindow(), clipboard, lastInputAt: () => lastUserInputAt });
  handleWithEvent(IPC.clipboardReadForPaste, (e, ...args) => wrap(async () => readForPaste(e, ...args)));

  handle(IPC.showInFolder, async (p: unknown) => {
    if (typeof p === "string" && path.isAbsolute(p) && (lastOutputs.has(p) || files.findByPath(p) || (await recent.has(p))) && (await grants.isGranted(p))) shell.showItemInFolder(p);
  });
  handle(IPC.openExternalFile, async (p: unknown) => {
    // Chỉ mở tệp do chính ứng dụng vừa xuất trong phiên này, và chỉ đuôi tài liệu (không bao giờ là tệp chạy được).
    if (typeof p !== "string" || !lastOutputs.has(p) || !isLaunchableOutput(p)) throw new TakiError("PATH_NOT_GRANTED", "openExternal");
    const st = await fsp.lstat(p).catch(() => null);
    if (!st?.isFile()) throw new TakiError("PATH_NOT_GRANTED", "openExternal");
    await shell.openPath(p);
  });

  ipcMain.on(IPC.dirtyCount, (e, n) => {
    assertSender(e);
    dirtyCount = Number(n) || 0;
    win?.setDocumentEdited?.(dirtyCount > 0);
  });
  ipcMain.on(IPC.setTitle, (e, title) => {
    assertSender(e);
    win?.setTitle(String(title).slice(0, 300));
  });
  ipcMain.on(IPC.confirmQuit, (e) => {
    assertSender(e);
    quitConfirmed = true;
    app.quit();
  });
}

const lastOutputs = new Set<string>();

function cmd(command: MenuCommand) {
  return () => send({ type: "menu", command });
}

function applyMenu(visible: boolean) {
  const mac = process.platform === "darwin";
  const template: MenuItemConstructorOptions[] = [
    ...(mac ? [{ role: "appMenu" as const, label: "TAKI Office Việt" }] : []),
    {
      label: "Tệp",
      submenu: [
        { label: "Văn bản mới", accelerator: "CmdOrCtrl+N", click: cmd("new-docx") },
        { label: "Bảng tính mới", click: cmd("new-xlsx") },
        { label: "Trình chiếu mới", click: cmd("new-pptx") },
        { label: "Trang HTML mới", click: cmd("new-html") },
        { label: "Markdown mới", click: cmd("new-md") },
        { type: "separator" },
        { label: "Mở…", accelerator: "CmdOrCtrl+O", click: cmd("open") },
        { label: "Lưu", accelerator: "CmdOrCtrl+S", click: cmd("save") },
        { label: "Lưu thành…", accelerator: "CmdOrCtrl+Shift+S", click: cmd("save-as") },
        { label: "Lưu bản sao…", click: cmd("save-copy") },
        { label: "Xuất PDF…", accelerator: "CmdOrCtrl+Shift+E", click: cmd("export-pdf") },
        { label: "Lịch sử phiên bản…", click: cmd("history") },
        { label: "In…", accelerator: "CmdOrCtrl+P", click: cmd("print") },
        { type: "separator" },
        { label: "Đóng tab", accelerator: "CmdOrCtrl+W", click: cmd("close-tab") },
        mac ? { role: "close" as const, label: "Đóng cửa sổ" } : { role: "quit" as const, label: "Thoát" },
      ],
    },
    {
      label: "Sửa",
      submenu: [
        { label: "Hoàn tác", accelerator: "CmdOrCtrl+Z", click: cmd("undo") },
        { label: "Làm lại", accelerator: mac ? "Cmd+Shift+Z" : "Ctrl+Y", click: cmd("redo") },
        { type: "separator" },
        { role: "cut", label: "Cắt" },
        { role: "copy", label: "Sao chép" },
        { role: "paste", label: "Dán" },
        { role: "selectAll", label: "Chọn tất cả" },
        { type: "separator" },
        { label: "Tìm…", accelerator: "CmdOrCtrl+F", click: cmd("find") },
        { label: "Thay…", accelerator: "CmdOrCtrl+H", click: cmd("replace") },
      ],
    },
    {
      label: "Xem",
      submenu: [
        { label: "Bảng lệnh…", accelerator: "CmdOrCtrl+Shift+P", click: cmd("palette") },
        { label: "Trang chủ", click: cmd("home") },
        { label: "Tab tiếp", accelerator: "Ctrl+Tab", click: cmd("next-tab") },
        { label: "Tab trước", accelerator: "Ctrl+Shift+Tab", click: cmd("prev-tab") },
        { type: "separator" },
        { label: "Phóng to", accelerator: "CmdOrCtrl+=", click: cmd("zoom-in") },
        { label: "Thu nhỏ", accelerator: "CmdOrCtrl+-", click: cmd("zoom-out") },
        { label: "Cỡ thực", accelerator: "CmdOrCtrl+0", click: cmd("zoom-reset") },
        { type: "separator" },
        { role: "togglefullscreen", label: "Toàn màn hình" },
        ...(isDev ? [{ role: "toggleDevTools" as const }] : []),
      ],
    },
    {
      label: "Trợ giúp",
      submenu: [{ label: "Cài đặt và giới thiệu", accelerator: "CmdOrCtrl+,", click: cmd("settings") }],
    },
  ];
  const menu = Menu.buildFromTemplate(template);
  Menu.setApplicationMenu(menu);
  if (!mac) win?.setMenuBarVisibility(visible);
}

/**
 * Một lần sau khi chuyển giao diện từ file:// sang app://: chép các khóa localStorage của ứng dụng (từ điển chính tả
 * riêng "taki.dict", tên tác giả nhận xét "taki.author"…) từ origin file:// cũ sang origin app://taki mới.
 * Không có thì người dùng nâng cấp sẽ mất từ điển riêng.
 */
async function migrateLocalStorage(w: BrowserWindow) {
  if (isDev) return;
  const marker = path.join(userData, "ls-app-scheme-migrated");
  if (existsSync(marker)) return;
  // Dùng chính cửa sổ chính (chưa nạp giao diện) — không tạo cửa sổ phụ.
  const blank = path.join(userData, "ls-migrate.html");
  try {
    await fsp.writeFile(blank, "<!doctype html><title>TAKI Office Việt</title>");
    await w.loadFile(blank);
    const json = (await w.webContents.executeJavaScript(
      `JSON.stringify(Object.fromEntries(Object.keys(localStorage).filter((k) => k.startsWith("taki.")).map((k) => [k, localStorage.getItem(k)])))`,
    )) as string;
    const entries = JSON.parse(json) as Record<string, string>;
    if (Object.keys(entries).length) {
      await w.loadURL(`${APP_ORIGIN}/__migrate`).catch(() => undefined);
      await w.webContents.executeJavaScript(
        `(() => { const e = ${JSON.stringify(entries)}; for (const k of Object.keys(e)) if (localStorage.getItem(k) === null) localStorage.setItem(k, e[k]); return true; })()`,
      );
    }
  } catch (e) {
    console.warn("[migrate localStorage]", e);
  } finally {
    await fsp.rm(blank, { force: true }).catch(() => undefined);
    await fsp.writeFile(marker, String(Date.now())).catch(() => undefined);
  }
}

/** Chỉ nhận tham số là tệp tồn tại có đuôi được nhận diện (bỏ qua thư mục ứng dụng, cờ Chromium…). */
function pathsFromArgv(argv: string[]): string[] {
  return argv
    .slice(1)
    .filter((a) => !a.startsWith("-"))
    .map((a) => path.resolve(a))
    .filter((p) => {
      try {
        if (!statSync(p).isFile()) return false;
      } catch {
        return false;
      }
      const lower = p.toLowerCase();
      return !!formatFromName(p) || LEGACY_EXTENSIONS.some((e) => lower.endsWith(e)) || isImageName(p);
    });
}

async function createWindow() {
  quitConfirmed = false;
  dirtyCount = 0;
  const s = await settings.get();
  win = new BrowserWindow({
    width: 1360,
    height: 880,
    minWidth: 760,
    minHeight: 520,
    title: "TAKI Office Việt",
    backgroundColor: "#f7f7f5",
    show: false,
    webPreferences: {
      preload: path.join(__dirname, "preload.cjs"),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
      webSecurity: true,
      spellcheck: false,
    },
  });
  applyMenu(s.nativeMenu);
  win.once("ready-to-show", () => win?.show());
  // Không cho điều hướng / mở cửa sổ mới từ nội dung tài liệu.
  win.webContents.on("will-navigate", (e) => e.preventDefault());
  // Thao tác người dùng thật gần nhất (cho kênh đọc bảng tạm): phím qua before-input-event, nhấn chuột/chạm qua input-event.
  win.webContents.on("before-input-event", (_e, input) => {
    if (input.type === "keyDown") lastUserInputAt = Date.now();
  });
  win.webContents.on("input-event", (_e, ie) => {
    if (USER_GESTURE_INPUTS.has(ie.type)) lastUserInputAt = Date.now();
  });
  win.webContents.setWindowOpenHandler(() => ({ action: "deny" }));
  win.webContents.session.setPermissionRequestHandler((_wc, _perm, cb) => cb(false));
  // Kiểm quyền đồng bộ (navigator.permissions, clipboard-read…) cũng mặc định từ chối; chỉ cho phép ghi clipboard và cảm biến font cơ bản.
  win.webContents.session.setPermissionCheckHandler((_wc, perm) => perm === "clipboard-sanitized-write");
  win.on("close", (e) => {
    if (dirtyCount > 0 && !quitConfirmed) {
      e.preventDefault();
      send({ type: "before-quit" });
    }
  });
  win.on("closed", () => {
    win = null;
    // COLLAB-01: không còn cửa sổ (macOS) → không còn sửa tài liệu nào; trả khóa cho người khác.
    locks.releaseAllSync();
  });
  win.webContents.on("did-finish-load", () => {
    // Chỉ khi giao diện thật đã nạp (không phải trang tạm dùng để chép localStorage).
    if (!isDev && !win?.webContents.getURL().startsWith(`${APP_ORIGIN}/index.html`)) return;
    // Không đẩy hàng đợi ở đây: giao diện React có thể chưa đăng ký nhận sự kiện → tệp bị bỏ mất.
    // Giao diện tự gọi takePendingPaths sau khi đăng ký.
  });
  // Chỉ khung chính chuyển trang mới làm giao diện mất bộ đăng ký sự kiện ("did-start-loading" phát cả với khung con,
  // ví dụ khung xem trước Markdown/HTML → hàng đợi mở tệp bị treo).
  win.webContents.on("did-navigate", () => {
    rendererReady = false;
  });
  if (isDev) await win.loadURL(devEnv("TAKI_DEV_URL")!);
  else {
    // Chép localStorage từ origin file:// cũ TRƯỚC khi giao diện app:// đọc nó (chỉ lần đầu sau nâng cấp).
    await migrateLocalStorage(win);
    await win.loadURL(`${APP_ORIGIN}/index.html`);
  }
}

// Một phiên bản: tệp mở từ OS chuyển vào cửa sổ hiện có.
if (!devEnv("TAKI_MULTI_INSTANCE") && !app.requestSingleInstanceLock()) {
  app.quit();
} else {
  app.on("second-instance", (_e, argv) => {
    const p = pathsFromArgv(argv);
    grants.grantAll(p);
    deliverOpenPaths(p);
    if (win) {
      if (win.isMinimized()) win.restore();
      win.focus();
    }
  });
  app.on("open-file", (e, p) => {
    e.preventDefault();
    grants.grant(p);
    deliverOpenPaths([p]);
  });
  const argvPaths = pathsFromArgv(process.argv);
  grants.grantAll(argvPaths);
  pendingPaths.push(...argvPaths);
  app.whenReady().then(async () => {
    // Chính sách tổ chức (P2 · ORG-01) — đọc một lần lúc khởi động, trước khi đăng ký IPC.
    const policy = await loadPolicy({ packaged: app.isPackaged, override: process.env.TAKI_POLICY_FILE });
    setPolicy(policy);
    applyOrgPolicyAtStartup(policy);
    if (policy.errors.length) console.warn("[policy]", policy.source, policy.errors);
    registerIpc();
    protocol.handle(APP_SCHEME, appProtocolHandler(path.join(__dirname, "renderer")));
    await createWindow();
    sync.start();
    // Theo dõi sửa ngoài (CORE-07) bằng polling fingerprint — ổn định trên mọi filesystem/USB.
    setInterval(async () => {
      for (const ref of files.list()) {
        if (!ref.path) continue;
        const r = await files.checkExternal(ref.id);
        const key = r.deleted ? -1 : r.fingerprint?.mtimeMs ?? -2;
        if (!r.changed) lastNotified.delete(ref.id);
        else if (lastNotified.get(ref.id) !== key) {
          lastNotified.set(ref.id, key);
          // COLLAB-01: tên người vừa lưu, lấy từ khóa TAKI của họ (nếu lần lưu gần với thời điểm tệp đổi).
          const fl = r.deleted ? null : await locks.foreign(ref.path).catch(() => null);
          // Không chỉ so đồng hồ (lệch giữa các máy): lastSave đổi so với lần quan sát trước cũng đủ biết họ vừa lưu.
          const seenSave = lastSaveSeen.get(ref.id);
          const savedNow = !!fl?.lastSave && ((!!r.fingerprint && Math.abs(fl.lastSave - r.fingerprint.mtimeMs) < 120_000) || (seenSave !== undefined && fl.lastSave !== seenSave));
          const by = fl?.kind === "taki" && savedNow ? fl.user : undefined;
          if (fl?.lastSave) lastSaveSeen.set(ref.id, fl.lastSave);
          send({ type: "file-changed", docId: ref.id, fingerprint: r.fingerprint, deleted: r.deleted, by });
        }
      }
    }, 2000);
    // COLLAB-01: heartbeat khóa đang giữ + báo ai khác đang sửa các tài liệu đang mở.
    setInterval(async () => {
      await locks.heartbeat().catch(() => undefined);
    }, HEARTBEAT_MS);
    setInterval(async () => {
      for (const ref of files.list()) {
        if (!ref.path) continue;
        const lock = await locks.foreign(ref.path).catch(() => null);
        if (lock?.lastSave && !lastSaveSeen.has(ref.id)) lastSaveSeen.set(ref.id, lock.lastSave);
        const key = lock ? `${lock.kind}|${lock.user}|${lock.device ?? ""}` : "";
        if ((lastCollab.get(ref.id) ?? "") !== key) {
          lastCollab.set(ref.id, key);
          send({ type: "collab", docId: ref.id, lock });
        }
      }
    }, 10_000);
    app.on("will-quit", () => locks.releaseAllSync());
    app.on("activate", () => {
      if (!win) void createWindow();
    });
  });
  app.on("window-all-closed", () => {
    if (process.platform !== "darwin") app.quit();
  });
}
const lastNotified = new Map<string, number>();
/** COLLAB-01: trạng thái khóa đã báo cho renderer theo tài liệu (bỏ khi đóng tài liệu). */
const lastCollab = new Map<string, string>();
/** COLLAB-01: lastSave của khóa người khác đã thấy (nhận ra lần lưu mới mà không phụ thuộc đồng hồ). */
const lastSaveSeen = new Map<string, number>();
export { lastOutputs };
