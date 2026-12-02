import { PDFDocument, concatTransformationMatrix, drawObject, popGraphicsState, pushGraphicsState } from "pdf-lib";
import { TakiError } from "@taki/core";

/**
 * Ảnh → PDF (một ảnh một trang) để OCR/che dữ liệu/chú thích như PDF thường (PDF-05).
 * Chỉ đọc phần đầu tệp để biết kích thước/DPI/hướng EXIF TRƯỚC khi giải mã — chặn "bom giải nén" theo số điểm ảnh.
 */

export type ImageKind = "png" | "jpeg" | "webp" | "tiff" | "gif" | "bmp";

export interface ImageInfo {
  kind: ImageKind;
  width: number;
  height: number;
  /** Mật độ điểm ảnh khai báo trong tệp (điểm/inch), nếu có và hợp lý. */
  dpiX?: number;
  dpiY?: number;
  /** Hướng EXIF 1–8 (JPEG); 1 = không xoay. */
  orientation: number;
  /** PNG động (APNG) — pdf-lib giải mã mọi khung hình → không đặt thẳng, giải mã khung đầu bằng trình duyệt. */
  animated?: boolean;
  /** JPEG mà pdf.js/pdf-lib không hiển thị an toàn (số học, lossless, 12-bit…) → giải mã bằng trình duyệt. */
  needsDecode?: boolean;
}

/** Giới hạn: 100 triệu điểm ảnh/ảnh (≈ ảnh 10.000 × 10.000), tối đa 200 ảnh một lần mở. */
export const MAX_IMAGE_PIXELS = 100_000_000;
export const MAX_IMAGES = 200;
/** Tổng điểm ảnh và tổng dung lượng đọc của MỘT lần mở (nhiều ảnh). */
export const MAX_BATCH_PIXELS = 600_000_000;
export const MAX_BATCH_BYTES = 1024 * 1024 * 1024;
/** Cạnh trang tối đa (PDF giới hạn 14.400 point). */
export const MAX_PAGE_PT = 14_400;
const A4: [number, number] = [595.28, 841.89];

const u16be = (b: Uint8Array, o: number) => (b[o] << 8) | b[o + 1];
const u32be = (b: Uint8Array, o: number) => ((b[o] << 24) >>> 0) + (b[o + 1] << 16) + (b[o + 2] << 8) + b[o + 3];
const u16le = (b: Uint8Array, o: number) => b[o] | (b[o + 1] << 8);
const u24le = (b: Uint8Array, o: number) => b[o] | (b[o + 1] << 8) | (b[o + 2] << 16);
const ascii = (b: Uint8Array, o: number, n: number) => String.fromCharCode(...b.subarray(o, o + n));

/** Nhận diện ảnh theo byte đầu (không theo đuôi tệp). */
export function sniffImage(b: Uint8Array): ImageKind | null {
  if (b.length >= 8 && b[0] === 0x89 && ascii(b, 1, 3) === "PNG" && b[4] === 0x0d && b[5] === 0x0a) return "png";
  if (b.length >= 3 && b[0] === 0xff && b[1] === 0xd8 && b[2] === 0xff) return "jpeg";
  if (b.length >= 12 && ascii(b, 0, 4) === "RIFF" && ascii(b, 8, 4) === "WEBP") return "webp";
  if (b.length >= 4 && ((b[0] === 0x49 && b[1] === 0x49 && b[2] === 42 && b[3] === 0) || (b[0] === 0x4d && b[1] === 0x4d && b[2] === 0 && b[3] === 42))) return "tiff";
  if (b.length >= 6 && ascii(b, 0, 4) === "GIF8") return "gif";
  if (b.length >= 2 && b[0] === 0x42 && b[1] === 0x4d) return "bmp";
  return null;
}

const saneDpi = (d: number | undefined) => (d !== undefined && Number.isFinite(d) && d >= 20 && d <= 4800 ? d : undefined);

/** Đọc kích thước, DPI, hướng EXIF từ phần đầu tệp. Ném INVALID_FILE nếu không đọc được. */
export function imageInfo(b: Uint8Array): ImageInfo {
  const kind = sniffImage(b);
  if (!kind) throw new TakiError("FORMAT_UNSUPPORTED", "image.unknown");
  if (kind === "png") return pngInfo(b);
  if (kind === "jpeg") return jpegInfo(b);
  if (kind === "webp") return webpInfo(b);
  if (kind === "gif") return gifInfo(b);
  if (kind === "bmp") return bmpInfo(b);
  throw new TakiError("FORMAT_UNSUPPORTED", `image.${kind}`);
}

function pngInfo(b: Uint8Array): ImageInfo {
  if (b.length < 33 || ascii(b, 12, 4) !== "IHDR") throw new TakiError("INVALID_FILE", "image.png");
  const info: ImageInfo = { kind: "png", width: u32be(b, 16), height: u32be(b, 20), orientation: 1 };
  // pHYs trước IDAT: số điểm/mét (đơn vị 1).
  let o = 8;
  for (let guard = 0; o + 12 <= b.length && guard < 10_000; guard++) {
    const len = u32be(b, o);
    const type = ascii(b, o + 4, 4);
    if (type === "IEND") break;
    if (type === "acTL") info.animated = true;
    if (type === "fcTL" && len >= 26 && o + 8 + 20 <= b.length) {
      // Khung hình APNG phải nằm trong khung ảnh (IHDR) — nếu không là tệp hỏng/cố ý gây cấp phát lớn.
      const fw = u32be(b, o + 12), fh = u32be(b, o + 16), fx = u32be(b, o + 20), fy = u32be(b, o + 24);
      if (!fw || !fh || fx + fw > info.width || fy + fh > info.height) throw new TakiError("INVALID_FILE", "image.png");
    }
    // Không có acTL trước IDAT thì không phải APNG — dừng sớm (không phải đọc cả tệp).
    if (type === "IDAT" && !info.animated) break;
    if (type === "pHYs" && len >= 9 && o + 17 <= b.length && b[o + 16] === 1) {
      info.dpiX = saneDpi(u32be(b, o + 8) * 0.0254);
      info.dpiY = saneDpi(u32be(b, o + 12) * 0.0254);
    }
    if (len > b.length) break;
    o += 12 + len;
  }
  return info;
}

function jpegInfo(b: Uint8Array): ImageInfo {
  const info: ImageInfo = { kind: "jpeg", width: 0, height: 0, orientation: 1 };
  let o = 2;
  for (let guard = 0; o + 4 <= b.length && guard < 100_000; guard++) {
    if (b[o] !== 0xff) {
      o++;
      continue;
    }
    const m = b[o + 1];
    if (m === 0xff) {
      o++;
      continue;
    }
    if (m === 0xd8 || (m >= 0xd0 && m <= 0xd7) || m === 0x01) {
      o += 2;
      continue;
    }
    if (m === 0xd9 || m === 0xda) break;
    const len = u16be(b, o + 2);
    if (len < 2) break;
    const seg = o + 4;
    if (m === 0xe0 && len >= 14 && ascii(b, seg, 5) === "JFIF\0") {
      const unit = b[seg + 7];
      const dx = u16be(b, seg + 8);
      const dy = u16be(b, seg + 10);
      if (unit === 1 || unit === 2) {
        info.dpiX ??= saneDpi(unit === 1 ? dx : dx * 2.54);
        info.dpiY ??= saneDpi(unit === 1 ? dy : dy * 2.54);
      }
    } else if (m === 0xe1 && len >= 16 && ascii(b, seg, 6) === "Exif\0\0") {
      readExif(b.subarray(seg + 6, Math.min(b.length, o + 2 + len)), info);
    } else if ((m >= 0xc0 && m <= 0xc3) || (m >= 0xc5 && m <= 0xc7) || (m >= 0xc9 && m <= 0xcb) || (m >= 0xcd && m <= 0xcf)) {
      // Nhiều SOF: pdf-lib lấy SOF đầu còn trình đọc PDF có thể lấy SOF sau → kích thước lệch, có thể cấp phát lớn.
      if (info.width || info.height) throw new TakiError("INVALID_FILE", "image.jpeg");
      if (seg + 5 <= b.length) {
        const precision = b[seg];
        info.height = u16be(b, seg + 1);
        info.width = u16be(b, seg + 3);
        // Chỉ baseline/extended/progressive 8-bit (SOF0–2) được đặt thẳng vào PDF.
        if (m > 0xc2 || precision !== 8) info.needsDecode = true;
      }
    }
    o += 2 + len;
  }
  if (!info.width || !info.height) throw new TakiError("INVALID_FILE", "image.jpeg");
  return info;
}

/** EXIF (TIFF): hướng (0x0112), XResolution (0x011A), YResolution (0x011B), đơn vị (0x0128: 2 inch, 3 cm). */
function readExif(t: Uint8Array, info: ImageInfo) {
  if (t.length < 8) return;
  const le = t[0] === 0x49 && t[1] === 0x49;
  if (!le && !(t[0] === 0x4d && t[1] === 0x4d)) return;
  const r16 = (o: number) => (o + 2 <= t.length ? (le ? u16le(t, o) : u16be(t, o)) : 0);
  const r32 = (o: number) => (o + 4 <= t.length ? (le ? (t[o] | (t[o + 1] << 8) | (t[o + 2] << 16)) + t[o + 3] * 0x1000000 : u32be(t, o)) : 0);
  const ifd = r32(4);
  if (ifd < 8 || ifd + 2 > t.length) return;
  const n = Math.min(r16(ifd), 500);
  let xr: number | undefined, yr: number | undefined, unit = 2;
  const rational = (off: number) => {
    const den = r32(off + 4);
    return den ? r32(off) / den : undefined;
  };
  for (let i = 0; i < n; i++) {
    const e = ifd + 2 + i * 12;
    if (e + 12 > t.length) break;
    const tag = r16(e);
    if (tag === 0x0112) {
      const v = r16(e + 8);
      if (v >= 1 && v <= 8) info.orientation = v;
    } else if (tag === 0x011a) xr = rational(r32(e + 8));
    else if (tag === 0x011b) yr = rational(r32(e + 8));
    else if (tag === 0x0128) unit = r16(e + 8);
  }
  if (unit === 2 || unit === 3) {
    const k = unit === 3 ? 2.54 : 1;
    // JFIF đặt trước (nếu có) được ưu tiên; EXIF chỉ bổ sung khi thiếu.
    if (xr !== undefined) info.dpiX ??= saneDpi(xr * k);
    if (yr !== undefined) info.dpiY ??= saneDpi(yr * k);
  }
}

/** GIF: kích thước lớn nhất giữa màn hình logic và mọi khung hình (khung lớn hơn màn hình → trình duyệt cấp phát theo khung). */
function gifInfo(b: Uint8Array): ImageInfo {
  if (b.length < 13) throw new TakiError("INVALID_FILE", "image.gif");
  let w = u16le(b, 6), h = u16le(b, 8);
  let o = 13;
  if (b[10] & 0x80) o += 3 * (1 << ((b[10] & 7) + 1));
  const skipBlocks = () => {
    for (let guard = 0; o < b.length && guard < 1_000_000; guard++) {
      const n = b[o++];
      if (n === 0) return;
      o += n;
    }
  };
  for (let frames = 0; o < b.length && frames < 100_000; ) {
    const t = b[o];
    if (t === 0x3b) break;
    if (t === 0x21) {
      o += 2;
      skipBlocks();
    } else if (t === 0x2c) {
      if (o + 10 > b.length) break;
      const x = u16le(b, o + 1), y = u16le(b, o + 3), fw = u16le(b, o + 5), fh = u16le(b, o + 7);
      w = Math.max(w, x + fw);
      h = Math.max(h, y + fh);
      const flags = b[o + 9];
      o += 10;
      if (flags & 0x80) o += 3 * (1 << ((flags & 7) + 1));
      o += 1; // LZW min code size
      skipBlocks();
      frames++;
    } else break;
  }
  return { kind: "gif", width: w, height: h, orientation: 1 };
}

/** BMP: BITMAPINFOHEADER (40+ byte, 32-bit) hoặc OS/2 BITMAPCOREHEADER (12 byte, 16-bit). */
function bmpInfo(b: Uint8Array): ImageInfo {
  if (b.length < 26) throw new TakiError("INVALID_FILE", "image.bmp");
  const dv = new DataView(b.buffer, b.byteOffset, b.byteLength);
  const hdr = dv.getUint32(14, true);
  if (hdr === 12) return { kind: "bmp", width: dv.getUint16(18, true), height: dv.getUint16(20, true), orientation: 1 };
  return { kind: "bmp", width: Math.abs(dv.getInt32(18, true)), height: Math.abs(dv.getInt32(22, true)), orientation: 1 };
}

/** Ảnh phải giải mã bằng trình duyệt (không đặt thẳng PNG/JPEG vào PDF được). */
export function requiresDecode(info: ImageInfo): boolean {
  return (info.kind !== "png" && info.kind !== "jpeg") || !!info.animated || !!info.needsDecode;
}

function webpInfo(b: Uint8Array): ImageInfo {
  const fourcc = ascii(b, 12, 4);
  let w = 0, h = 0;
  if (fourcc === "VP8 " && b.length >= 30) {
    w = u16le(b, 26) & 0x3fff;
    h = u16le(b, 28) & 0x3fff;
  } else if (fourcc === "VP8L" && b.length >= 25) {
    const bits = b[21] | (b[22] << 8) | (b[23] << 16) | (b[24] << 24);
    w = (bits & 0x3fff) + 1;
    h = ((bits >>> 14) & 0x3fff) + 1;
  } else if (fourcc === "VP8X" && b.length >= 30) {
    w = u24le(b, 24) + 1;
    h = u24le(b, 27) + 1;
  }
  if (!w || !h) throw new TakiError("INVALID_FILE", "image.webp");
  return { kind: "webp", width: w, height: h, orientation: 1 };
}

/** Kiểm giới hạn điểm ảnh trước khi giải mã. */
export function assertImageSize(info: ImageInfo) {
  if (!(info.width > 0 && info.height > 0)) throw new TakiError("INVALID_FILE", "image.size");
  if (info.width * info.height > MAX_IMAGE_PIXELS) throw new TakiError("FORMAT_UNSUPPORTED", "image.tooLarge");
}

/**
 * Ma trận `cm` đặt ảnh XObject (ô vuông đơn vị, v hướng lên) lên trang pw×ph theo hướng EXIF.
 * Tọa độ hiển thị (x phải, y xuống) theo điểm ảnh lưu (s phải, t xuống): x = αs+βt+γ, y = δs+εt+ζ.
 */
export function orientationMatrix(orientation: number, pw: number, ph: number): [number, number, number, number, number, number] {
  const C: Record<number, [number, number, number, number, number, number]> = {
    1: [1, 0, 0, 0, 1, 0],
    2: [-1, 0, 1, 0, 1, 0],
    3: [-1, 0, 1, 0, -1, 1],
    4: [1, 0, 0, 0, -1, 1],
    5: [0, 1, 0, 1, 0, 0],
    6: [0, -1, 1, 1, 0, 0],
    7: [0, -1, 1, -1, 0, 1],
    8: [0, 1, 0, -1, 0, 1],
  };
  const [al, be, ga, de, ep, ze] = C[orientation] ?? C[1];
  return [pw * al, -ph * de, -pw * be, ph * ep, pw * (be + ga), ph * (1 - ep - ze)];
}

/** Kích thước trang (point) của ảnh đã xoay theo EXIF: theo DPI khai báo; không có DPI → 96 dpi, thu vào A4 nếu lớn hơn. */
export function pageSizeFor(info: ImageInfo): { width: number; height: number } {
  const swap = info.orientation >= 5;
  // Ảnh điện thoại/máy ảnh thường ghi 72/96 dpi mặc định → trang hàng mét. Ảnh lớn ghi 72/96 dpi coi như không có DPI.
  const big = Math.max(info.width, info.height) > 1600;
  const real = (d: number | undefined) => (d !== undefined && big && (Math.abs(d - 72) < 0.5 || Math.abs(d - 96) < 0.5) ? undefined : d);
  const dx = real(info.dpiX) ?? real(info.dpiY);
  const dy = real(info.dpiY) ?? real(info.dpiX);
  let w = (info.width * 72) / (dx ?? 96);
  let h = (info.height * 72) / (dy ?? 96);
  if (swap) [w, h] = [h, w];
  if (!dx) {
    const [aw, ah] = w > h ? [A4[1], A4[0]] : A4;
    const k = Math.min(1, aw / w, ah / h);
    w *= k;
    h *= k;
  }
  const c = Math.min(1, MAX_PAGE_PT / w, MAX_PAGE_PT / h);
  return { width: Math.max(1, w * c), height: Math.max(1, h * c) };
}

export interface ImageInput {
  /** PNG hoặc JPEG đặt thẳng được (ảnh khác phải giải mã sang PNG trước — xem `requiresDecode`). */
  bytes: Uint8Array;
  name?: string;
  /** Ghi đè thông tin đọc từ tệp (ví dụ DPI/hướng của ảnh gốc trước khi giải mã lại). */
  info?: Partial<Pick<ImageInfo, "dpiX" | "dpiY" | "orientation">>;
}

/**
 * Ghép ảnh thành PDF từng ảnh một: mỗi ảnh được đặt (embed) ĐÚNG MỘT lần rồi bỏ tham chiếu đầu vào;
 * có ngân sách tổng điểm ảnh cho cả lần mở.
 */
export class ImageBatch {
  private doc: Promise<PDFDocument>;
  private pixels = 0;
  readonly pages: { width: number; height: number }[] = [];
  constructor(opts: { title?: string } = {}) {
    this.doc = PDFDocument.create().then((d) => {
      if (opts.title) d.setTitle(opts.title);
      d.setProducer("TAKI Office Việt");
      return d;
    });
  }
  /** Kiểm và giữ chỗ ngân sách điểm ảnh cho một ảnh (gọi trước khi đọc/giải mã nặng). */
  reserve(width: number, height: number) {
    if (this.pages.length >= MAX_IMAGES) throw new TakiError("FORMAT_UNSUPPORTED", "image.tooMany");
    const px = width * height;
    if (this.pixels + px > MAX_BATCH_PIXELS) throw new TakiError("FORMAT_UNSUPPORTED", "image.batchTooLarge");
    this.pixels += px;
  }
  async add(im: ImageInput): Promise<{ width: number; height: number }> {
    const base = imageInfo(im.bytes);
    assertImageSize(base);
    if (requiresDecode(base)) throw new TakiError("FORMAT_UNSUPPORTED", `image.${base.animated ? "animated" : base.kind}`);
    const info: ImageInfo = { ...base, ...Object.fromEntries(Object.entries(im.info ?? {}).filter(([, v]) => v !== undefined)) };
    const doc = await this.doc;
    let embedded;
    try {
      embedded = base.kind === "png" ? await doc.embedPng(im.bytes) : await doc.embedJpg(im.bytes);
    } catch (e) {
      throw new TakiError("INVALID_FILE", `image.${base.kind}`, { cause: e });
    }
    const size = pageSizeFor(info);
    const page = doc.addPage([size.width, size.height]);
    const name = page.node.newXObject("Im", embedded.ref);
    const m = orientationMatrix(info.orientation, size.width, size.height);
    page.pushOperators(pushGraphicsState(), concatTransformationMatrix(...m), drawObject(name), popGraphicsState());
    this.pages.push(size);
    return size;
  }
  async finish(): Promise<Uint8Array> {
    if (!this.pages.length) throw new TakiError("INVALID_FILE", "noInput");
    return (await this.doc).save({ useObjectStreams: false });
  }
}

/** Ghép ảnh thành một PDF mới, một ảnh một trang, đúng hướng và kích thước. */
export async function imagesToPdf(images: ImageInput[], opts: { title?: string } = {}): Promise<{ bytes: Uint8Array; pages: { width: number; height: number }[] }> {
  if (!images.length) throw new TakiError("INVALID_FILE", "noInput");
  if (images.length > MAX_IMAGES) throw new TakiError("FORMAT_UNSUPPORTED", "image.tooMany");
  const batch = new ImageBatch(opts);
  for (const im of images) {
    const info = imageInfo(im.bytes);
    batch.reserve(info.width, info.height);
    await batch.add(im);
  }
  return { bytes: await batch.finish(), pages: batch.pages };
}
