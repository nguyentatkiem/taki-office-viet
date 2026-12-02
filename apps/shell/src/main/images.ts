import { BrowserWindow, session as electronSession, type Session } from "electron";
import { existsSync } from "node:fs";
import path from "node:path";
import { Worker } from "node:worker_threads";
import { stripExt, TakiError } from "@taki/core";
import { MAX_IMAGES, type ImageInfo } from "@taki/pdf-ops";
import type { ConversionInfo } from "../shared/api";
import { ImageJob, type ImageJobReply, type ImageJobRequest } from "./image-job";

/**
 * Ảnh → PDF mới chưa đặt tên (PDF-05). Đọc/kiểm/đặt ảnh chạy trong worker_threads (image-worker.cjs, giới hạn heap,
 * quá hạn thì dừng cứng) — Main không bao giờ giải mã ảnh. Ảnh pdf-lib không đặt thẳng được (WebP, GIF, BMP, PNG động,
 * JPEG số học/12-bit…) được giải mã khung đầu bằng Chromium trong cửa sổ ẩn sandbox, một phiên riêng chặn mọi mạng.
 * Tệp ảnh gốc chỉ được đọc.
 */

const OP_TIMEOUT_MS = 90_000;
const WORKER_HEAP_MB = 2048;
/** Ảnh giải mã bằng Chromium tối đa ~40 triệu điểm ảnh (lớn hơn thì thu nhỏ, DPI điều chỉnh theo để giữ khổ trang). */
const DECODE_MAX_PIXELS = 40_000_000;
/** Ảnh đầu vào đưa sang cửa sổ giải mã (data: URL) và PNG đầu ra tối đa. */
const MAX_DECODE_INPUT = 40 * 1024 * 1024;
const MAX_DECODE_OUTPUT = 300 * 1024 * 1024;
const DECODE_TIMEOUT_MS = 45_000;
const CHUNK = 3 * 1024 * 1024;

// ---------------- Worker ----------------

interface JobRunner {
  call(req: ImageJobRequest, transfer?: ArrayBuffer[]): Promise<ImageJobReply>;
  close(): void;
}

function workerFile(): string | null {
  const f = path.join(__dirname, "image-worker.cjs");
  return existsSync(f) ? f : null;
}

function startRunner(): JobRunner {
  const wf = workerFile();
  // Dev/test chưa bundle: chạy cùng tiến trình (vẫn đọc từng tệp một, có ngân sách).
  if (!wf) {
    const job = new ImageJob();
    return { call: (req) => job.handle(req), close: () => undefined };
  }
  const w = new Worker(wf, { resourceLimits: { maxOldGenerationSizeMb: WORKER_HEAP_MB, maxYoungGenerationSizeMb: 64 }, stdout: false, stderr: false });
  let seq = 0;
  let dead: TakiError | null = null;
  const pending = new Map<number, { resolve: (r: ImageJobReply) => void; reject: (e: TakiError) => void; timer: NodeJS.Timeout }>();
  const failAll = (e: TakiError) => {
    dead ??= e;
    for (const p of pending.values()) {
      clearTimeout(p.timer);
      p.reject(e);
    }
    pending.clear();
  };
  w.on("message", (m: { id: number; reply: ImageJobReply }) => {
    const p = pending.get(m.id);
    if (!p) return;
    pending.delete(m.id);
    clearTimeout(p.timer);
    p.resolve(m.reply);
  });
  w.on("error", (e: Error & { code?: string }) => failAll(new TakiError("FORMAT_UNSUPPORTED", e?.code === "ERR_WORKER_OUT_OF_MEMORY" ? "image.tooLarge" : "image.corrupt")));
  w.on("exit", () => failAll(new TakiError("PROCESS_FAILED", "image.worker")));
  return {
    call(req, transfer = []) {
      if (dead) return Promise.reject(dead);
      const id = ++seq;
      return new Promise((resolve, reject) => {
        const timer = setTimeout(() => {
          // Một ảnh quá lâu (ảnh hỏng cố ý): dừng cứng worker, mọi lệnh còn lại báo lỗi.
          failAll(new TakiError("PROCESS_FAILED", "image.timeout"));
          void w.terminate();
        }, OP_TIMEOUT_MS);
        pending.set(id, { resolve, reject, timer });
        w.postMessage({ id, req }, transfer);
      });
    },
    close() {
      void w.terminate();
    },
  };
}

// ---------------- Giải mã bằng Chromium ----------------

let decodeSession: Session | null = null;
/** Một phiên dùng chung, khóa chặt: không cache, chặn mọi yêu cầu không phải data:/blob:/about:, từ chối mọi quyền. */
function lockedSession(): Session {
  if (decodeSession) return decodeSession;
  const ses = electronSession.fromPartition("taki-image-decode", { cache: false });
  ses.webRequest.onBeforeRequest((d, cb) => cb({ cancel: !/^(data|blob|about|devtools|chrome):/i.test(d.url) }));
  ses.setPermissionRequestHandler((_wc, _p, cb) => cb(false));
  ses.setPermissionCheckHandler(() => false);
  decodeSession = ses;
  return ses;
}

/**
 * Giải mã khung đầu của ảnh thành PNG (hướng EXIF đã áp). Ảnh > 40 triệu điểm ảnh được thu nhỏ khi giải mã;
 * trả `scale` để giữ khổ trang theo DPI. PNG trả về theo từng khúc nhị phân (không dựng chuỗi base64 khổng lồ).
 */
export async function decodeToPng(bytes: Uint8Array, mime: string, dims: { width: number; height: number }): Promise<{ png: Uint8Array; scale: number }> {
  if (bytes.byteLength > MAX_DECODE_INPUT) throw new TakiError("FORMAT_UNSUPPORTED", "image.tooLarge");
  const scale = Math.min(1, Math.sqrt(DECODE_MAX_PIXELS / Math.max(1, dims.width * dims.height)));
  const rw = Math.max(1, Math.floor(dims.width * scale));
  const rh = Math.max(1, Math.floor(dims.height * scale));
  const w = new BrowserWindow({ show: false, webPreferences: { sandbox: true, session: lockedSession(), javascript: true, nodeIntegration: false, contextIsolation: true, webgl: false } });
  let timer: NodeJS.Timeout | undefined;
  const timeout = new Promise<never>((_, rej) => {
    timer = setTimeout(() => rej(new TakiError("PROCESS_FAILED", "image.timeout")), DECODE_TIMEOUT_MS);
  });
  try {
    await Promise.race([w.loadURL("about:blank"), timeout]);
    const src = `data:${mime};base64,${Buffer.from(bytes).toString("base64")}`;
    const resize = scale < 1 ? `, { resizeWidth: ${rw}, resizeHeight: ${rh}, resizeQuality: "high" }` : "";
    const script = `(async () => {
      const blob = await (await fetch(${JSON.stringify(src)})).blob();
      const bm = await createImageBitmap(blob${resize});
      if (bm.width * bm.height > ${DECODE_MAX_PIXELS * 1.01}) throw new Error("tooLarge");
      const c = new OffscreenCanvas(bm.width, bm.height);
      const g = c.getContext("2d");
      g.fillStyle = "#fff"; g.fillRect(0, 0, bm.width, bm.height);
      g.drawImage(bm, 0, 0);
      bm.close();
      self.__tkOut = new Uint8Array(await (await c.convertToBlob({ type: "image/png" })).arrayBuffer());
      return self.__tkOut.length;
    })()`;
    const len = (await Promise.race([w.webContents.executeJavaScript(script, true), timeout])) as number;
    if (!(len > 0)) throw new TakiError("INVALID_FILE", "image.decode");
    if (len > MAX_DECODE_OUTPUT) throw new TakiError("FORMAT_UNSUPPORTED", "image.tooLarge");
    const parts: Buffer[] = [];
    for (let off = 0; off < len; off += CHUNK) {
      const b64 = (await Promise.race([
        w.webContents.executeJavaScript(`(() => { const a = self.__tkOut.subarray(${off}, ${off + CHUNK}); let s = ""; for (let i = 0; i < a.length; i += 32768) s += String.fromCharCode.apply(null, a.subarray(i, i + 32768)); return btoa(s); })()`, true),
        timeout,
      ])) as string;
      parts.push(Buffer.from(b64, "base64"));
    }
    return { png: new Uint8Array(Buffer.concat(parts)), scale: scale < 1 ? rw / dims.width : 1 };
  } catch (e) {
    if (e instanceof TakiError) throw e;
    const big = /tooLarge|allocation|memory/i.test(String((e as Error)?.message));
    throw new TakiError(big ? "FORMAT_UNSUPPORTED" : "INVALID_FILE", big ? "image.tooLarge" : "image.decode", { cause: e });
  } finally {
    if (timer) clearTimeout(timer);
    w.destroy();
  }
}

// ---------------- Mở ảnh ----------------

/** Chi tiết lỗi kỹ thuật → khóa i18n hiển thị được ở renderer. */
function mapImageError(e: unknown): TakiError {
  const t = e instanceof TakiError ? e : new TakiError("INVALID_FILE", "sniff.imageCorrupt", { cause: e });
  const d = t.detail ?? "";
  if (d.startsWith("sniff.")) return t;
  if (d === "image.tiff") return new TakiError("FORMAT_UNSUPPORTED", "sniff.imageTiff");
  if (d === "image.tooLarge" || d === "image.batchTooLarge") return new TakiError("FORMAT_UNSUPPORTED", "sniff.imageTooLarge");
  if (d === "image.tooMany") return new TakiError("FORMAT_UNSUPPORTED", "sniff.imageTooMany");
  if (t.code === "PATH_NOT_GRANTED" || t.code === "NOT_FOUND" || t.code === "PERMISSION_DENIED") return t;
  return new TakiError(t.code === "FORMAT_UNSUPPORTED" ? "FORMAT_UNSUPPORTED" : "INVALID_FILE", "sniff.imageCorrupt", { cause: t });
}

const noteFor = (detail: string | undefined) =>
  detail === "sniff.imageTiff" ? "ảnh TIFF chưa hỗ trợ" : detail === "sniff.imageTooLarge" ? "ảnh quá lớn (hoặc vượt tổng dung lượng một lần mở)" : "không đọc được ảnh";

export interface OpenedImages {
  bytes: Uint8Array;
  displayName: string;
  converted: ConversionInfo;
}

/**
 * Ghép các ảnh (theo thứ tự đã chọn) thành một PDF, từng tệp một. Ảnh lỗi bị bỏ qua và ghi chú;
 * không ảnh nào đặt được → lỗi. `checkPath` kiểm quyền/đường dẫn trước khi worker đọc tệp.
 */
export async function imagesToPdfDocument(paths: string[], checkPath: (p: string) => Promise<void>): Promise<OpenedImages> {
  if (paths.length > MAX_IMAGES) throw mapImageError(new TakiError("FORMAT_UNSUPPORTED", "image.tooMany"));
  const first = path.basename(paths[0]);
  const title = paths.length === 1 ? stripExt(first) : `${stripExt(first)} (+${paths.length - 1} ảnh)`;
  const run = startRunner();
  const notes: string[] = [];
  let added = 0;
  let firstErr: TakiError | null = null;
  const expect = (r: ImageJobReply) => {
    if (!r.ok) throw new TakiError(r.code, r.detail);
    return r;
  };
  try {
    expect(await run.call({ op: "begin", title }));
    for (const p of paths) {
      const name = path.basename(p);
      try {
        await checkPath(p);
        const r = expect(await run.call({ op: "add", path: p }));
        if (r.kind === "needsDecode") {
          const info: ImageInfo = r.info;
          const { png, scale } = await decodeToPng(r.bytes, r.mime, info);
          // Giữ khổ trang theo DPI gốc (nếu có) khi ảnh được thu nhỏ lúc giải mã.
          const dpiX = info.dpiX !== undefined ? info.dpiX * scale : undefined;
          const dpiY = info.dpiY !== undefined ? info.dpiY * scale : undefined;
          expect(await run.call({ op: "addDecoded", png, dpiX, dpiY }, [png.buffer as ArrayBuffer]));
        }
        added++;
      } catch (e) {
        const err = mapImageError(e);
        firstErr ??= err;
        notes.push(`“${name}”: ${noteFor(err.detail)} — đã bỏ qua.`);
        // Worker đã chết (quá hạn/hết bộ nhớ): không thể tiếp tục lần mở này.
        if (e instanceof TakiError && (e.detail === "image.timeout" || e.detail === "image.worker")) throw err;
      }
    }
    if (!added) throw firstErr ?? new TakiError("INVALID_FILE", "sniff.imageCorrupt");
    const done = expect(await run.call({ op: "finish" }));
    if (done.kind !== "done") throw new TakiError("PROCESS_FAILED", "image.worker");
    const sourceName = paths.length === 1 ? first : `${first} và ${paths.length - 1} ảnh khác`;
    return {
      bytes: new Uint8Array(done.bytes),
      displayName: `${title}.pdf`,
      converted: {
        from: "image",
        sourceName,
        engine: "builtin",
        fidelity: `${added} ảnh thành ${added} trang PDF, đúng hướng chụp (EXIF) và kích thước theo DPI của ảnh. Ảnh chưa có lớp chữ — dùng OCR để nhận dạng và lưu PDF tìm kiếm được.`,
        notes,
        fonts: [],
        legacyVnFonts: [],
        libreOffice: false,
      },
    };
  } catch (e) {
    throw mapImageError(e);
  } finally {
    run.close();
  }
}

export { readImageHead } from "./image-head";
