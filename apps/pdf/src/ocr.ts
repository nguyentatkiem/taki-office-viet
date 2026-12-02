import workerUrl from "tesseract.js/dist/worker.min.js?url";
import coreSimdUrl from "tesseract.js-core/tesseract-core-simd-lstm.wasm.js?url";
import coreUrl from "tesseract.js-core/tesseract-core-lstm.wasm.js?url";
import vieUrl from "@tesseract.js-data/vie/4.0.0_best_int/vie.traineddata.gz?url";
import engUrl from "@tesseract.js-data/eng/4.0.0_best_int/eng.traineddata.gz?url";
import ocrFontUrl from "../../../packages/pdf-ops/assets/JetBrainsMono-Regular.ttf?url";
import { TakiError } from "@taki/core";
import { estimateSkew, normalizeOcr, orientationScore, pickOrientation, rotatedSize, type OcrPage, type Orientation, type SkewEstimate } from "@taki/pdf-ops";
import DeskewWorker from "./deskew.worker?worker";

/**
 * OCR offline (PDF-05) bằng tesseract.js: worker, lõi wasm và dữ liệu ngôn ngữ đều là tài sản đóng gói cục bộ — không CDN.
 * Dữ liệu ngôn ngữ được đọc ở luồng chính rồi trao cho worker qua blob: URL (worker bọc lại `fetch`).
 */
const LANG_URL: Record<string, string> = { vie: vieUrl, eng: engUrl };
const FAKE_LANG_BASE = "https://taki-ocr.invalid/taki-ocr-lang";

const abs = (u: string) => new URL(u, location.href).href;

function simdSupported(): boolean {
  try {
    // module tối thiểu dùng lệnh SIMD (v128.const)
    return WebAssembly.validate(new Uint8Array([0, 97, 115, 109, 1, 0, 0, 0, 1, 5, 1, 96, 0, 1, 123, 3, 2, 1, 0, 10, 22, 1, 20, 0, 253, 12, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 11]));
  } catch {
    return false;
  }
}

const langBlobCache = new Map<string, string>();
async function langBlob(code: string): Promise<string> {
  const hit = langBlobCache.get(code);
  if (hit) return hit;
  const u = LANG_URL[code];
  if (!u) throw new TakiError("OCR_UNAVAILABLE", `lang:${code}`);
  const r = await fetch(abs(u));
  if (!r.ok) throw new TakiError("OCR_UNAVAILABLE", `lang:${code}`);
  const url = URL.createObjectURL(await r.blob());
  langBlobCache.set(code, url);
  return url;
}

export interface OcrProgress {
  status: string;
  /** 0–1 trong bước hiện tại (do tesseract báo). */
  progress: number;
}

type TessWorker = Awaited<ReturnType<typeof import("tesseract.js")["createWorker"]>>;

/** Phiên OCR: một worker cho một bộ ngôn ngữ; `cancel()` dừng ngay (terminate), không để lại kết quả dở. */
export class OcrSession {
  private worker: TessWorker | null = null;
  private wrapperUrl: string | null = null;
  private cancelled = false;
  constructor(private langs: string, private onProgress?: (p: OcrProgress) => void) {}

  async start(): Promise<void> {
    if (this.cancelled) throw new TakiError("CANCELED");
    const codes = this.langs.split("+");
    const blobs: Record<string, string> = {};
    for (const c of codes) blobs[c] = await langBlob(c);
    if (this.cancelled) throw new TakiError("CANCELED");
    const script = `self.__TK_LANG=${JSON.stringify(blobs)};var __tkf=self.fetch.bind(self);self.fetch=function(u,o){var m=/\\/taki-ocr-lang\\/(\\w+)\\.traineddata(\\.gz)?$/.exec(String(u));if(m&&self.__TK_LANG[m[1]])return __tkf(self.__TK_LANG[m[1]]);return __tkf(u,o)};importScripts(${JSON.stringify(abs(workerUrl))});`;
    this.wrapperUrl = URL.createObjectURL(new Blob([script], { type: "text/javascript" }));
    try {
      const { createWorker } = await import("tesseract.js");
      const worker = await createWorker(codes, 1 /* LSTM_ONLY */, {
        workerPath: this.wrapperUrl,
        workerBlobURL: false,
        corePath: abs(simdSupported() ? coreSimdUrl : coreUrl),
        langPath: FAKE_LANG_BASE,
        gzip: true,
        cacheMethod: "none",
        logger: (m: { status: string; progress: number }) => this.onProgress?.({ status: m.status, progress: m.progress }),
        errorHandler: () => undefined,
      });
      if (this.cancelled) {
        // Hủy trong lúc khởi tạo: worker vừa tạo phải được dừng ngay, không giữ lại.
        void Promise.resolve(worker.terminate()).catch(() => undefined);
        throw new TakiError("CANCELED");
      }
      this.worker = worker;
    } catch (e) {
      this.dispose();
      if (this.cancelled || (e as { code?: string })?.code === "CANCELED") throw new TakiError("CANCELED");
      throw new TakiError("OCR_UNAVAILABLE", String((e as Error)?.message ?? e).slice(0, 200), { cause: e });
    }
  }

  async recognize(page: number, image: HTMLCanvasElement): Promise<OcrPage> {
    if (this.cancelled) throw new TakiError("CANCELED");
    if (!this.worker) throw new TakiError("OCR_UNAVAILABLE", "notStarted");
    try {
      const { data } = await this.worker.recognize(image, {}, { blocks: true, text: true });
      if (this.cancelled) throw new TakiError("CANCELED");
      return normalizeOcr(page, data as never);
    } catch (e) {
      if (this.cancelled) throw new TakiError("CANCELED");
      throw new TakiError("PROCESS_FAILED", String((e as Error)?.message ?? e).slice(0, 200), { cause: e });
    }
  }

  cancel() {
    this.cancelled = true;
    this.dispose();
  }

  get isCancelled() {
    return this.cancelled;
  }

  dispose() {
    if (this.wrapperUrl) URL.revokeObjectURL(this.wrapperUrl);
    this.wrapperUrl = null;
    const w = this.worker;
    this.worker = null;
    if (w) void Promise.resolve(w.terminate()).catch(() => undefined);
  }
}

/** Phông (TTF, có đủ chữ tiếng Việt) cho lớp chữ vô hình của PDF tìm kiếm được — tài sản đóng gói cục bộ. */
let fontCache: Promise<Uint8Array> | null = null;
export function ocrLayerFont(): Promise<Uint8Array> {
  fontCache ??= fetch(abs(ocrFontUrl))
    .then(async (r) => {
      if (!r.ok) throw new TakiError("OCR_UNAVAILABLE", "font");
      return new Uint8Array(await r.arrayBuffer());
    })
    .catch((e) => {
      fontCache = null;
      throw e;
    });
  return fontCache;
}

/** Xoay ảnh theo chiều kim đồng hồ `deg` (và thu nhỏ `scale`) — dùng để dò hướng chữ và nhận dạng trang scan nằm ngang/ngược. */
export function rotateCanvas(src: HTMLCanvasElement, deg: Orientation, scale = 1): HTMLCanvasElement {
  const w = src.width * scale;
  const h = src.height * scale;
  const swap = deg === 90 || deg === 270;
  const c = document.createElement("canvas");
  c.width = Math.max(1, Math.round(swap ? h : w));
  c.height = Math.max(1, Math.round(swap ? w : h));
  const g = c.getContext("2d")!;
  g.fillStyle = "#fff";
  g.fillRect(0, 0, c.width, c.height);
  g.translate(c.width / 2, c.height / 2);
  g.rotate((deg * Math.PI) / 180);
  g.drawImage(src, -w / 2, -h / 2, w, h);
  return c;
}

/** Tỉ lệ ảnh thu nhỏ khi dò hướng (200 dpi × 0,6 ≈ 120 dpi — đủ đọc chữ thường, nhanh gấp ~3 lần). */
export const ORIENT_PROBE_SCALE = 0.6;

/**
 * Dò hướng chữ của trang (không có dữ liệu OSD trong bản build): điểm 0° lấy từ kết quả nhận dạng đầy đủ đã có
 * (không nhận dạng lại), rồi thử ảnh thu nhỏ ở 90/270/180°. Dừng sớm khi một hướng đã rõ ràng vượt trội.
 */
export async function detectOrientation(session: OcrSession, page: number, canvas: HTMLCanvasElement, upright: OcrPage): Promise<{ deg: Orientation; scores: Partial<Record<Orientation, number>> }> {
  const scores: Partial<Record<Orientation, number>> = { 0: orientationScore(upright) };
  for (const d of [90, 270, 180] as const) {
    const r = await session.recognize(page, rotateCanvas(canvas, d, ORIENT_PROBE_SCALE));
    scores[d] = orientationScore(r);
    const others = Object.entries(scores).filter(([k]) => Number(k) !== d).map(([, v]) => v ?? 0);
    if (scores[d]! >= 80 && scores[d]! >= 4 * Math.max(...others, 1)) break;
  }
  return { deg: pickOrientation(scores), scores };
}

/** Cạnh dài tối đa của ảnh dùng để ước lượng góc nghiêng (đủ thấy dòng chữ, nhanh). */
const SKEW_PROBE = 1400;
let skewWorker: Worker | null = null;
let skewSeq = 0;

/** Ảnh xám thu nhỏ của canvas (Uint8Array độ sáng 0–255). */
function grayProbe(src: HTMLCanvasElement): { gray: Uint8Array; w: number; h: number } {
  const k = Math.min(1, SKEW_PROBE / Math.max(src.width, src.height));
  const w = Math.max(1, Math.round(src.width * k));
  const h = Math.max(1, Math.round(src.height * k));
  const c = document.createElement("canvas");
  c.width = w;
  c.height = h;
  const g = c.getContext("2d", { willReadFrequently: true })!;
  g.drawImage(src, 0, 0, w, h);
  const d = g.getImageData(0, 0, w, h).data;
  const gray = new Uint8Array(w * h);
  for (let i = 0; i < gray.length; i++) gray[i] = (d[4 * i] * 299 + d[4 * i + 1] * 587 + d[4 * i + 2] * 114) / 1000;
  return { gray, w, h };
}

/**
 * Ước lượng góc nghiêng của trang (chạy trong Web Worker; nếu worker không dùng được thì tính tại chỗ trên ảnh nhỏ).
 * Không ném lỗi: thất bại → góc 0, độ tin cậy 0 (không xoay).
 */
export async function estimateSkewOf(src: HTMLCanvasElement): Promise<SkewEstimate> {
  const { gray, w, h } = grayProbe(src);
  try {
    skewWorker ??= new DeskewWorker();
    const id = ++skewSeq;
    const w0 = skewWorker;
    return await new Promise<SkewEstimate>((resolve, reject) => {
      const done = () => {
        clearTimeout(timer);
        w0.removeEventListener("message", onMsg);
        w0.removeEventListener("error", onErr);
        w0.removeEventListener("messageerror", onErr);
      };
      const timer = setTimeout(() => {
        done();
        reject(new Error("timeout"));
      }, 15_000);
      const onMsg = (e: MessageEvent<{ id: number; ok: boolean; result?: SkewEstimate; error?: string }>) => {
        if (e.data?.id !== id) return;
        done();
        if (e.data.ok && e.data.result) resolve(e.data.result);
        else reject(new Error(e.data.error ?? "deskew"));
      };
      // Worker lỗi khi nạp/chạy hoặc thông điệp không giải tuần tự được: thôi chờ, chạy tại chỗ.
      const onErr = (e: Event) => {
        e.preventDefault?.();
        done();
        reject(new Error("deskew worker"));
      };
      w0.addEventListener("message", onMsg);
      w0.addEventListener("error", onErr);
      w0.addEventListener("messageerror", onErr);
      w0.postMessage({ id, gray, w, h }, [gray.buffer]);
    });
  } catch {
    skewWorker?.terminate();
    skewWorker = null;
    try {
      return estimateSkew(grayProbe(src).gray, w, h);
    } catch {
      return { angle: 0, confidence: 0, samples: 0 };
    }
  }
}

/**
 * Xoay ảnh một góc bất kỳ (chiều kim đồng hồ, độ) quanh tâm. `expand`: mở rộng khung để không cắt góc (dùng cho OCR);
 * không mở rộng: giữ nguyên kích thước (dùng để thay ảnh trang trong bản sao làm thẳng).
 */
export function rotateArbitrary(src: HTMLCanvasElement, angle: number, expand = true): HTMLCanvasElement {
  const { w, h } = expand ? rotatedSize(angle, src.width, src.height) : { w: src.width, h: src.height };
  const c = document.createElement("canvas");
  c.width = w;
  c.height = h;
  const g = c.getContext("2d")!;
  g.fillStyle = "#fff";
  g.fillRect(0, 0, w, h);
  g.imageSmoothingQuality = "high";
  g.translate(w / 2, h / 2);
  g.rotate((angle * Math.PI) / 180);
  g.drawImage(src, -src.width / 2, -src.height / 2);
  return c;
}
