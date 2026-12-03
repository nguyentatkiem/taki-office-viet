/**
 * Đọc bảng tạm hệ thống cho nút Dán trên ruy-băng PowerPoint (renderer bị từ chối quyền clipboard-read).
 * Kênh hẹp: chỉ các định dạng đường dán của Slides nhận (định dạng Taki, ảnh PNG, HTML, văn bản), có giới hạn kích thước,
 * chỉ trả lời khung chính của cửa sổ đang có tiêu điểm. Nội dung KHÔNG được tin: renderer đưa qua cùng bộ kiểm lược đồ chặt
 * (`decodeSystemClip`, `imageFromHtml`) như sự kiện paste (Ctrl+V).
 *
 * Định dạng Taki trên Linux/X11 (đã kiểm Electron 33 dưới xvfb): `DataTransfer.setData("application/x-taki-slides+json")`
 * được Chromium gói vào định dạng chung "chromium/x-web-custom-data" (base::Pickle UTF-16) — `availableFormats()` vẫn liệt kê
 * MIME riêng nhưng `readBuffer(MIME)` trả rỗng. Vì vậy thử `readBuffer(MIME)` trước, rỗng thì đọc gói custom data của nền tảng
 * (tên định dạng Windows/macOS theo mã nguồn Chromium, chưa kiểm trên máy thật). Không đọc được → coi như không có dữ liệu Taki
 * (rơi xuống ảnh/HTML/văn bản như ứng dụng khác).
 */
import { TakiError } from "@taki/core";
import type { ClipboardPaste } from "../shared/api";
import { CLIPBOARD_CAPS, ClipboardPasteSchema, ClipboardReadArgsSchema } from "../shared/schemas";

export const TAKI_CLIP_MIME = "application/x-taki-slides+json";

/** Tên định dạng "web custom data" của Chromium theo nền tảng. */
export const WEB_CUSTOM_DATA_FORMAT: Record<string, string> = {
  linux: "chromium/x-web-custom-data",
  win32: "Chromium Web Custom MIME Data Format",
  darwin: "org.chromium.web-custom-data",
};

export interface NativeImageLike {
  isEmpty(): boolean;
  getSize(): { width: number; height: number };
  toPNG(): Uint8Array;
}
/** Giới hạn ảnh thô trước khi mã hóa PNG (tránh mã hóa ảnh khổng lồ rồi mới từ chối). */
export const IMAGE_MAX_SIDE = 16384;
export const IMAGE_MAX_RAW_BYTES = 64 * 1024 * 1024;
/** Thao tác thật của người dùng (phím/chuột) phải xảy ra trong khoảng này trước khi đọc bảng tạm. */
export const GESTURE_WINDOW_MS = 2000;
/** Phần `electron.clipboard` được dùng (tiêm vào để kiểm thử). */
export interface ClipboardLike {
  availableFormats(): string[];
  readBuffer(format: string): Uint8Array;
  readHTML(): string;
  readText(): string;
  readImage(): NativeImageLike;
}

/** Tối đa số mục trong gói custom data (trang thật chỉ ghi vài mục). */
const MAX_CUSTOM_ENTRIES = 64;

/**
 * Đọc một mục từ gói "web custom data" của Chromium (base::Pickle: uint32 độ dài payload, uint32 số mục,
 * rồi từng cặp chuỗi UTF-16: int32 số ký tự + dữ liệu đệm tới bội 4). Mọi độ dài được đối chiếu phần còn lại.
 * Trả `null` khi không có/hỏng, `"tooLarge"` khi giá trị vượt `maxChars`.
 */
export function readWebCustomData(buf: Uint8Array, wanted: string, maxChars: number): string | null | "tooLarge" {
  if (!buf || buf.byteLength < 8) return null;
  const view = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
  const payload = view.getUint32(0, true);
  if (payload > buf.byteLength - 4) return null;
  const end = 4 + payload;
  let at = 4;
  const count = view.getUint32(at, true);
  at += 4;
  if (count > MAX_CUSTOM_ENTRIES) return null;
  const dec = new TextDecoder("utf-16le", { fatal: false });
  /** Đọc một chuỗi; `limit` ký tự: vượt → độ dài trả về nhưng không giải mã. */
  const str = (limit: number): { len: number; s?: string } | null => {
    if (at + 4 > end) return null;
    const len = view.getInt32(at, true);
    at += 4;
    if (len < 0 || len > (end - at) / 2) return null;
    const bytes = len * 2;
    const s = len <= limit ? dec.decode(buf.subarray(at, at + bytes)) : undefined;
    at += bytes + ((4 - (bytes % 4)) % 4);
    if (at > end) return null;
    return { len, s };
  };
  for (let i = 0; i < count; i++) {
    const type = str(256);
    if (!type) return null;
    const isWanted = type.s === wanted;
    const value = str(isWanted ? maxChars : 0);
    if (!value) return null;
    if (isWanted) return value.s === undefined ? "tooLarge" : value.s;
  }
  return null;
}

const bytesOf = (b: Uint8Array | undefined | null): Uint8Array => (b && b.byteLength ? new Uint8Array(b.buffer, b.byteOffset, b.byteLength) : new Uint8Array(0));

/** Định dạng Taki: MIME thô (nếu nền tảng giữ) → gói custom data của Chromium. */
function readTaki(cb: ClipboardLike, platform: string): string | null | "tooLarge" {
  const direct = bytesOf(cb.readBuffer(TAKI_CLIP_MIME));
  if (direct.byteLength) {
    // UTF-8 tối đa 4 byte/ký tự; quá lớn chắc chắn vượt giới hạn ký tự.
    if (direct.byteLength > CLIPBOARD_CAPS.taki * 4) return "tooLarge";
    const s = new TextDecoder("utf-8", { fatal: false }).decode(direct);
    return s.length > CLIPBOARD_CAPS.taki ? "tooLarge" : s;
  }
  const fmt = WEB_CUSTOM_DATA_FORMAT[platform];
  if (!fmt) return null;
  const pickle = bytesOf(cb.readBuffer(fmt));
  if (!pickle.byteLength) return null;
  // Gói chứa chuỗi UTF-16 (2 byte/ký tự) + phần đầu nhỏ.
  if (pickle.byteLength > CLIPBOARD_CAPS.taki * 2 + 64 * 1024) return "tooLarge";
  return readWebCustomData(pickle, TAKI_CLIP_MIME, CLIPBOARD_CAPS.taki);
}

/**
 * Đọc bảng tạm theo thứ tự của đường dán Slides: dữ liệu Taki (đủ thì không đọc gì thêm) → ảnh PNG → HTML + văn bản.
 * Không ném lỗi với nội dung lạ: phần không đọc được bị bỏ.
 */
export function readClipboardForPaste(cb: ClipboardLike, platform: string = process.platform): ClipboardPaste {
  const out: ClipboardPaste = {};
  const tooLarge = new Set<NonNullable<ClipboardPaste["tooLarge"]>[number]>();
  let formats: string[] = [];
  try {
    formats = cb.availableFormats() ?? [];
  } catch {
    formats = [];
  }
  /** Ngân sách tổng (ký tự + byte ảnh) còn lại cho các phần sau. */
  let budget = CLIPBOARD_CAPS.total;
  let structured = false;
  if (formats.includes(TAKI_CLIP_MIME) || formats.includes(WEB_CUSTOM_DATA_FORMAT[platform] ?? "\0")) {
    const t = readTaki(cb, platform);
    if (t === "tooLarge") tooLarge.add("taki");
    else if (t) {
      out.taki = t;
      budget -= t.length;
      structured = true;
    }
  }
  if (!structured) {
    const png = readPng(cb, formats);
    if (png === "tooLarge") tooLarge.add("image");
    else if (png && png.byteLength <= budget) {
      out.image = png;
      budget -= png.byteLength;
      structured = true;
    } else if (png) tooLarge.add("image");
  }
  // HTML chỉ cần khi không có Taki/ảnh (đường dán dùng HTML để lấy ảnh nhúng).
  if (!structured && formats.includes("text/html")) {
    const html = cb.readHTML() ?? "";
    if (html.length > CLIPBOARD_CAPS.html || html.length > budget) tooLarge.add("html");
    else if (html) {
      out.html = html;
      budget -= html.length;
    }
  }
  // Văn bản luôn được gửi (trong ngân sách còn lại): khi đang sửa chữ, Dán chèn văn bản dù bảng tạm có cả Taki/ảnh.
  const text = cb.readText() ?? "";
  if (text.length > budget) tooLarge.add("text");
  else if (text) out.text = text;
  if (tooLarge.size) out.tooLarge = [...tooLarge];
  return out;
}

/**
 * PNG từ bảng tạm: ưu tiên byte "image/png" sẵn có (không mã hóa lại); nếu không, kiểm kích thước ảnh thô
 * (cạnh ≤ 16384, w×h×4 ≤ 64 MB) TRƯỚC khi gọi `toPNG()`.
 */
function readPng(cb: ClipboardLike, formats: string[]): Uint8Array | null | "tooLarge" {
  if (formats.includes("image/png")) {
    const raw = bytesOf(cb.readBuffer("image/png"));
    if (raw.byteLength > CLIPBOARD_CAPS.image) return "tooLarge";
    // Bản sao riêng (không chia sẻ bộ đệm của Buffer pool).
    if (raw.byteLength) return new Uint8Array(raw);
  }
  const img = cb.readImage();
  if (!img || img.isEmpty()) return null;
  const { width, height } = img.getSize();
  if (!(width > 0 && height > 0)) return null;
  if (width > IMAGE_MAX_SIDE || height > IMAGE_MAX_SIDE || width * height * 4 > IMAGE_MAX_RAW_BYTES) return "tooLarge";
  const png = bytesOf(img.toPNG());
  if (png.byteLength > CLIPBOARD_CAPS.image) return "tooLarge";
  return png.byteLength ? new Uint8Array(png) : null;
}

/** Cửa sổ/khung tối thiểu để kiểm người gọi (tiêm vào để kiểm thử). */
export interface WindowLike {
  webContents: { mainFrame: unknown };
}
export interface SenderEvent {
  sender: unknown;
  senderFrame: unknown;
}

/**
 * Bộ xử lý kênh `clipboard.readForPaste`: không nhận tham số; chỉ khung chính của cửa sổ ứng dụng đang có tiêu điểm
 * (cửa sổ nền/khung con/trang khác bị từ chối — tránh đọc trộm bảng tạm khi người dùng không thao tác ở đây).
 */
export function makeClipboardPasteHandler(deps: {
  appWindow: () => WindowLike | null;
  focusedWindow: () => WindowLike | null;
  clipboard: ClipboardLike;
  platform?: string;
  /** Thời điểm (ms) của thao tác phím/chuột thật gần nhất trong cửa sổ, do Main theo dõi (`before-input-event`/`input-event`). */
  lastInputAt?: () => number;
  now?: () => number;
}) {
  return (e: SenderEvent, ...args: unknown[]): ClipboardPaste => {
    const win = deps.appWindow();
    const focused = deps.focusedWindow();
    if (!win || focused !== win || e.sender !== win.webContents || !e.senderFrame || e.senderFrame !== win.webContents.mainFrame) throw new TakiError("PERMISSION_DENIED", "sender");
    if (deps.lastInputAt) {
      const age = (deps.now ?? Date.now)() - deps.lastInputAt();
      // Chỉ đọc ngay sau một thao tác thật (nhấn nút Dán/phím tắt) — script trong trang không tự đọc bảng tạm được.
      if (!(age >= 0 && age <= GESTURE_WINDOW_MS)) throw new TakiError("PERMISSION_DENIED", "gesture");
    }
    if (!ClipboardReadArgsSchema.safeParse(args).success) throw new TakiError("PERMISSION_DENIED", "args");
    const r = readClipboardForPaste(deps.clipboard, deps.platform ?? process.platform);
    const v = ClipboardPasteSchema.safeParse(r);
    // Không bao giờ xảy ra nếu các giới hạn trên đúng; phòng thủ: không gửi gì vượt lược đồ.
    if (!v.success) return { tooLarge: ["taki", "image", "html", "text"] };
    return r;
  };
}
