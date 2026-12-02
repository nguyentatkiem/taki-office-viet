import { app, BrowserWindow, dialog, ipcMain, Menu, safeStorage, session as electronSession, shell, type IpcMainInvokeEvent, type MenuItemConstructorOptions } from "electron";
import { existsSync, promises as fsp, statSync } from "node:fs";
import path from "node:path";
import { EXTENSIONS, formatFromName, fromSystemError, LEGACY_EXTENSIONS, replaceExt, TakiError, type DocFormat, type ExportFormat } from "@taki/core";
import { IPC, type ExportRequest, type MenuCommand, type Result, type SaveRequest, type ShellEvent } from "../shared/api";
import { AiKeyBaseUrlSchema, AiKeySchema, AiProviderCfgSchema, AiProviderIdSchema, AiRequestSchema, AiRunIdSchema, DocIdSchema, ExportRequestSchema, KV_MAX_BYTES, KvNamespaceSchema, PathsSchema, RecoveryMetaSchema, SaveRequestSchema, SessionTabsSchema, SettingsPatchSchema } from "../shared/schemas";
import { sniff } from "@taki/zip-gate";
import { FileService, MAX_OPEN_BYTES } from "./file-service";
import { integrationStatus, mcpLaunch, registerIntegration } from "./integrations";
import { AiManager, applyAiConfigPatch } from "./ai";
import { getPolicy, loadPolicy, setPolicy } from "./policy";
import { HistoryStore, KvStore, RecentStore, RecoveryStore, SessionStore, SettingsStore, TemplateStore } from "./stores";

const isDev = !!process.env.TAKI_DEV_URL;
if (process.env.TAKI_USER_DATA) app.setPath("userData", process.env.TAKI_USER_DATA);

const userData = app.getPath("userData");
const recent = new RecentStore(userData);
const settings = new SettingsStore(userData);
const session = new SessionStore(userData);
const recovery = new RecoveryStore(path.join(userData, "recovery"));
const templatesDir = app.isPackaged ? path.join(process.resourcesPath, "templates") : path.join(app.getAppPath(), "taki/templates");
const templates = new TemplateStore(templatesDir);
const kv = new KvStore(path.join(userData, "kv"));
const history = new HistoryStore(path.join(userData, "history"));
const ai = new AiManager(path.join(userData, "ai-keys.bin"), safeStorage, async () => (await settings.get()).aiConfig);

let win: BrowserWindow | null = null;
let dirtyCount = 0;
let quitConfirmed = false;
const pendingPaths: string[] = [];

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

async function wrap<T>(fn: () => Promise<T>): Promise<Result<T>> {
  try {
    return { ok: true, value: await fn() };
  } catch (e) {
    const err = e instanceof TakiError ? e : fromSystemError(e);
    if (!(e instanceof TakiError)) console.error("[taki]", err.code, (e as Error)?.message);
    return { ok: false, error: err.toPayload() };
  }
}

async function openOne(p: string) {
  const doc = await files.open(p);
  await recent.add(p);
  return doc;
}

let printSeq = 0;
/** Cửa sổ ẩn dựng trang in: phiên riêng (không chia sẻ với cửa sổ chính), không JS, chặn mọi yêu cầu mạng. */
function printWindow(): BrowserWindow {
  const ses = electronSession.fromPartition(`taki-print-${++printSeq}`, { cache: false });
  ses.webRequest.onBeforeRequest((d, cb) => cb({ cancel: !/^(data|blob|about|devtools|chrome):/i.test(d.url) }));
  ses.setPermissionRequestHandler((_wc, _p, cb) => cb(false));
  return new BrowserWindow({ show: false, webPreferences: { javascript: false, sandbox: true, session: ses } });
}

async function htmlToPdf(html: string, opts: ExportRequest["pdfOptions"] = {}): Promise<Uint8Array> {
  const w = printWindow();
  try {
    await w.loadURL("data:text/html;charset=utf-8;base64," + Buffer.from(html, "utf8").toString("base64"));
    const pdf = await w.webContents.printToPDF({
      printBackground: true,
      landscape: opts?.landscape ?? false,
      pageSize: (typeof opts?.pageSize === "object" ? { width: opts.pageSize.width, height: opts.pageSize.height } : opts?.pageSize) ?? "A4",
      margins: { marginType: "none" },
      preferCSSPageSize: true,
    });
    return new Uint8Array(pdf);
  } finally {
    w.destroy();
  }
}

function registerIpc() {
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
    if (json.length > KV_MAX_BYTES) throw new TakiError("STORAGE_FULL", "kvTooLarge");
    await kv.set(KvNamespaceSchema.parse(ns), JSON.parse(json));
  });

  handle(IPC.pickFiles, async () => {
    const r = await dialog.showOpenDialog(win!, {
      properties: ["openFile", "multiSelections"],
      filters: [
        { name: "Tài liệu được hỗ trợ", extensions: ["docx", "xlsx", "pptx", "pdf", "html", "htm", "md", "markdown", "csv", "tsv"] },
        { name: "Tất cả tệp", extensions: ["*"] },
      ],
    });
    return r.canceled ? [] : r.filePaths;
  });

  handle(IPC.classify, async (paths: unknown) => {
    const list = PathsSchema.parse(paths);
    return Promise.all(
      list.map(async (p) => {
        const name = path.basename(p);
        const lower = p.toLowerCase();
        if (!path.isAbsolute(p) || (!formatFromName(p) && !LEGACY_EXTENSIONS.some((e) => lower.endsWith(e))))
          return { path: p, name, size: 0, sniff: { format: null, status: "unsupported" as const, reasonKey: "sniff.unknown", warnings: [] } };
        try {
          const st = await fsp.stat(p);
          if (!st.isFile()) throw new Error("notFile");
          if (st.size > MAX_OPEN_BYTES) return { path: p, name, size: st.size, sniff: { format: null, status: "unsupported" as const, reasonKey: "sniff.unknown", warnings: [] } };
          const bytes = new Uint8Array(await fsp.readFile(p));
          return { path: p, name, size: st.size, sniff: await sniff(bytes, name) };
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
      const r = await registerIntegration(id, launch());
      if (!r.ok) throw new TakiError("PROCESS_FAILED", r.out === "notInstalled" ? "notInstalled" : r.out);
      return r.out;
    }),
  );

  handle(IPC.openPaths, async (paths: unknown) => {
    const list = PathsSchema.parse(paths);
    // Mở nhiều tệp: một tệp lỗi không chặn cả batch (CORE-01).
    return Promise.all(list.map((p) => wrap(() => openOne(p))));
  });

  handle(IPC.reload, (docId: unknown) => wrap(() => files.reload(DocIdSchema.parse(docId))));

  handle(IPC.save, (req: unknown) =>
    wrap(async () => {
      const r = SaveRequestSchema.parse(req) as SaveRequest;
      const res = await files.save(r);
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
      if (r.format === "pdf" && r.printHtml) data = await htmlToPdf(r.printHtml, r.pdfOptions);
      else if (r.bytes) data = r.bytes;
      else throw new TakiError("FEATURE_UNAVAILABLE", "noPayload");
      const target = await chooseSave(r.suggestedName, r.format);
      if (!target) return null;
      await files.writeOutput(target, data);
      lastOutputs.add(target);
      return { path: target, name: path.basename(target) };
    }),
  );

  handle(IPC.print, (html: unknown) =>
    wrap(async () => {
      if (typeof html !== "string") throw new TakiError("INVALID_FILE");
      const w = printWindow();
      try {
        await w.loadURL("data:text/html;charset=utf-8;base64," + Buffer.from(html, "utf8").toString("base64"));
        return await new Promise<boolean>((resolve) => w.webContents.print({ printBackground: true }, (ok) => resolve(ok)));
      } finally {
        w.destroy();
      }
    }),
  );

  handle(IPC.closeDoc, (docId: unknown) => files.close(DocIdSchema.parse(docId)));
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
      const r = await dialog.showOpenDialog(win!, {
        properties: ["openFile"],
        defaultPath: path.dirname(String(oldPath)),
        filters: [{ name: "Tài liệu được hỗ trợ", extensions: ["docx", "xlsx", "pptx", "pdf", "html", "htm", "md", "markdown", "csv", "tsv"] }],
      });
      if (r.canceled || !r.filePaths[0]) return null;
      const doc = await files.open(r.filePaths[0]);
      await recent.replacePath(String(oldPath), r.filePaths[0]);
      await recent.add(r.filePaths[0]);
      return doc;
    }),
  );

  handle(IPC.settingsGet, () => settings.get());
  handle(IPC.settingsSet, async (patch: unknown) => {
    const parsed = SettingsPatchSchema.parse(patch);
    // Đồng ý gửi đám mây gắn với origin, do Main tính: đổi nhà cung cấp/máy chủ → hủy đồng ý.
    if (parsed.aiConfig) parsed.aiConfig = applyAiConfigPatch((await settings.get()).aiConfig, parsed.aiConfig);
    const next = await settings.set(parsed);
    applyMenu(next.nativeMenu);
    return next;
  });
  handle(IPC.settingsReset, async () => {
    const s = await settings.reset();
    applyMenu(s.nativeMenu);
    return s;
  });
  handle(IPC.settingsOutputFolder, async () => {
    const r = await dialog.showOpenDialog(win!, { properties: ["openDirectory", "createDirectory"] });
    return r.canceled ? null : r.filePaths[0] ?? null;
  });

  handle(IPC.recoveryWrite, async (meta: unknown, bytes: unknown) => {
    if (!(bytes instanceof Uint8Array)) throw new TakiError("INVALID_FILE");
    await recovery.write(RecoveryMetaSchema.parse(meta), bytes);
  });
  handle(IPC.recoveryList, () => recovery.list());
  handle(IPC.recoveryRead, (docId: unknown) => wrap(() => recovery.read(DocIdSchema.parse(docId))));
  handle(IPC.recoveryDiscard, (docId: unknown) => recovery.discard(DocIdSchema.parse(docId)));

  handle(IPC.sessionSave, (tabs: unknown) => session.save(SessionTabsSchema.parse(tabs)));
  handle(IPC.sessionLoad, () => session.load());

  handle(IPC.templatesList, () => templates.list());
  handle(IPC.templatesRead, (id: unknown) => wrap(() => templates.read(String(id))));

  handle(IPC.showInFolder, async (p: unknown) => {
    if (typeof p === "string" && path.isAbsolute(p) && (lastOutputs.has(p) || files.findByPath(p) || (await recent.has(p)))) shell.showItemInFolder(p);
  });
  handle(IPC.openExternalFile, async (p: unknown) => {
    // Chỉ mở tệp do ứng dụng vừa xuất/lưu hoặc trong danh sách gần đây.
    if (typeof p === "string" && path.isAbsolute(p) && ((await recent.has(p)) || lastOutputs.has(p))) await shell.openPath(p);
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
      return !!formatFromName(p) || LEGACY_EXTENSIONS.some((e) => lower.endsWith(e));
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
  win.webContents.setWindowOpenHandler(() => ({ action: "deny" }));
  win.webContents.session.setPermissionRequestHandler((_wc, _perm, cb) => cb(false));
  win.on("close", (e) => {
    if (dirtyCount > 0 && !quitConfirmed) {
      e.preventDefault();
      send({ type: "before-quit" });
    }
  });
  win.on("closed", () => (win = null));
  win.webContents.on("did-finish-load", () => {
    if (pendingPaths.length) send({ type: "open-paths", paths: pendingPaths.splice(0) });
  });
  if (isDev) await win.loadURL(process.env.TAKI_DEV_URL!);
  else await win.loadFile(path.join(__dirname, "renderer/index.html"));
}

// Một phiên bản: tệp mở từ OS chuyển vào cửa sổ hiện có.
if (!process.env.TAKI_MULTI_INSTANCE && !app.requestSingleInstanceLock()) {
  app.quit();
} else {
  app.on("second-instance", (_e, argv) => {
    const p = pathsFromArgv(argv);
    if (p.length) send({ type: "open-paths", paths: p });
    if (win) {
      if (win.isMinimized()) win.restore();
      win.focus();
    }
  });
  app.on("open-file", (e, p) => {
    e.preventDefault();
    if (win && !win.webContents.isLoading()) send({ type: "open-paths", paths: [p] });
    else pendingPaths.push(p);
  });
  pendingPaths.push(...pathsFromArgv(process.argv));
  app.whenReady().then(async () => {
    // Chính sách tổ chức (P2 · ORG-01) — đọc một lần lúc khởi động, trước khi đăng ký IPC.
    const policy = await loadPolicy({ packaged: app.isPackaged, override: process.env.TAKI_POLICY_FILE });
    setPolicy(policy);
    if (policy.errors.length) console.warn("[policy]", policy.source, policy.errors);
    registerIpc();
    await createWindow();
    // Theo dõi sửa ngoài (CORE-07) bằng polling fingerprint — ổn định trên mọi filesystem/USB.
    setInterval(async () => {
      for (const ref of files.list()) {
        if (!ref.path) continue;
        const r = await files.checkExternal(ref.id);
        const key = r.deleted ? -1 : r.fingerprint?.mtimeMs ?? -2;
        if (!r.changed) lastNotified.delete(ref.id);
        else if (lastNotified.get(ref.id) !== key) {
          lastNotified.set(ref.id, key);
          send({ type: "file-changed", docId: ref.id, fingerprint: r.fingerprint, deleted: r.deleted });
        }
      }
    }, 2000);
    app.on("activate", () => {
      if (!win) void createWindow();
    });
  });
  app.on("window-all-closed", () => {
    if (process.platform !== "darwin") app.quit();
  });
}
const lastNotified = new Map<string, number>();
export { lastOutputs };
