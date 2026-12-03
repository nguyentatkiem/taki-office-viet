import { PDFDocument, PDFHexString, PDFName, PDFRef, concatTransformationMatrix, drawObject, popGraphicsState, pushGraphicsState } from "pdf-lib";
import { TakiError } from "@taki/core";
import pako from "pako";
import { embedTiffPage, tiffPages } from "./tiff";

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
  /** TIFF: số trang (trang đầu cho kích thước). */
  pages?: number;
}

/** Giới hạn: 100 triệu điểm ảnh/ảnh (≈ ảnh 10.000 × 10.000), tối đa 200 ảnh một lần mở. */
export const MAX_IMAGE_PIXELS = 100_000_000;
export const MAX_IMAGES = 200;
/** Tổng điểm ảnh và tổng dung lượng đọc của MỘT lần mở (nhiều ảnh). */
export const MAX_BATCH_PIXELS = 600_000_000;
export const MAX_BATCH_BYTES = 1024 * 1024 * 1024;
/**
 * Điểm ảnh phải giải mã trong bộ nhớ (PNG có kênh alpha/tRNS/xen kẽ — pdf-lib giữ RGBA đến khi lưu, ~4–5 byte/điểm).
 * PNG không cần giải mã và JPEG được đặt nguyên dòng nén, không tính vào đây.
 */
export const MAX_DECODED_BATCH_PIXELS = 200_000_000;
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
  // TIFF (42) và BigTIFF (43 — nhận ra để báo “kiểu TIFF chưa hỗ trợ” thay vì “ảnh hỏng”).
  if (b.length >= 4 && ((b[0] === 0x49 && b[1] === 0x49 && (b[2] === 42 || b[2] === 43) && b[3] === 0) || (b[0] === 0x4d && b[1] === 0x4d && b[2] === 0 && (b[3] === 42 || b[3] === 43)))) return "tiff";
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
  if (kind === "tiff") {
    // Phần đầu tệp có thể chưa chứa mọi IFD: đọc được trang nào thì dùng trang đó (kiểm đầy đủ khi mở).
    const pages = tiffPages(b, { truncatedOk: true });
    const p = pages[0];
    // Kiểm mọi trang đã thấy theo giới hạn điểm ảnh.
    for (const q of pages) assertImageSize({ kind: "tiff", width: q.width, height: q.height, orientation: 1 });
    return { kind: "tiff", width: p.width, height: p.height, dpiX: p.dpiX, dpiY: p.dpiY, orientation: p.orientation, pages: pages.length };
  }
  throw new TakiError("FORMAT_UNSUPPORTED", `image.${kind}`);
}

/** Màu PNG hợp lệ: kiểu màu → các độ sâu bit cho phép và số kênh. */
const PNG_COLOR: Record<number, { depths: number[]; channels: number }> = {
  0: { depths: [1, 2, 4, 8, 16], channels: 1 },
  2: { depths: [8, 16], channels: 3 },
  3: { depths: [1, 2, 4, 8], channels: 1 },
  4: { depths: [8, 16], channels: 2 },
  6: { depths: [8, 16], channels: 4 },
};

/** Cấu trúc PNG đã kiểm (dùng lại khi xác thực dữ liệu nén và khi đặt thẳng vào PDF). */
export interface PngStructure {
  width: number;
  height: number;
  bitDepth: number;
  colorType: number;
  interlace: number;
  /** Vị trí [đầu, cuối) của dữ liệu từng IDAT. */
  idat: [number, number][];
  /** Bảng màu (PLTE) và trong suốt (tRNS) nếu có. */
  plte?: [number, number];
  trns?: [number, number];
  animated: boolean;
  dpiX?: number;
  dpiY?: number;
}

/**
 * Đi qua MỌI khối PNG (không dừng ở IDAT): bộ giải mã PNG của pdf-lib (UPNG) đọc acTL/IHDR ở bất kỳ đâu trong tệp,
 * nên kiểm tra phải thấy đúng những gì bộ giải mã sẽ thấy. Ném INVALID_FILE với cấu trúc sai.
 */
export function pngStructure(b: Uint8Array): PngStructure {
  const bad = () => new TakiError("INVALID_FILE", "image.png");
  if (b.length < 33 || ascii(b, 12, 4) !== "IHDR" || u32be(b, 8) !== 13) throw bad();
  const s: PngStructure = { width: u32be(b, 16), height: u32be(b, 20), bitDepth: b[24], colorType: b[25], interlace: b[28], idat: [], animated: false };
  const color = PNG_COLOR[s.colorType];
  if (!color || !color.depths.includes(s.bitDepth) || b[26] !== 0 || b[27] !== 0 || s.interlace > 1) throw bad();
  let o = 8;
  let ihdr = 0;
  for (let guard = 0; o + 8 <= b.length && guard < 2_000_000; guard++) {
    const len = u32be(b, o);
    const type = ascii(b, o + 4, 4);
    if (len > 0x7fffffff) throw bad();
    const data = o + 8;
    const avail = Math.min(len, b.length - data);
    if (type === "IHDR" && ++ihdr > 1) throw bad(); // hai IHDR: bộ giải mã lấy cái sau → vượt giới hạn điểm ảnh
    if (type === "acTL" || type === "fcTL" || type === "fdAT") s.animated = true;
    if (type === "fcTL" && avail >= 20) {
      // Khung hình APNG phải nằm trong khung ảnh (IHDR) — nếu không là tệp hỏng/cố ý gây cấp phát lớn.
      const fw = u32be(b, data + 4), fh = u32be(b, data + 8), fx = u32be(b, data + 12), fy = u32be(b, data + 16);
      if (!fw || !fh || fx + fw > s.width || fy + fh > s.height) throw bad();
    }
    if (type === "IDAT") s.idat.push([data, data + avail]);
    if (type === "PLTE") s.plte = [data, data + avail];
    if (type === "tRNS") s.trns = [data, data + avail];
    if (type === "pHYs" && avail >= 9 && b[data + 8] === 1) {
      s.dpiX = saneDpi(u32be(b, data) * 0.0254);
      s.dpiY = saneDpi(u32be(b, data + 4) * 0.0254);
    }
    if (type === "IEND") break;
    if (avail < len) break; // tệp cụt
    o = data + len + 4;
  }
  return s;
}

function pngInfo(b: Uint8Array): ImageInfo {
  const s = pngStructure(b);
  const info: ImageInfo = { kind: "png", width: s.width, height: s.height, orientation: 1 };
  if (s.animated) info.animated = true;
  if (s.dpiX !== undefined) info.dpiX = s.dpiX;
  if (s.dpiY !== undefined) info.dpiY = s.dpiY;
  return info;
}

/** Số byte thô (sau giải nén, trước khử bộ lọc) của dữ liệu ảnh PNG. */
export function pngRawSize(s: Pick<PngStructure, "width" | "height" | "bitDepth" | "colorType" | "interlace">): number {
  const bpp = PNG_COLOR[s.colorType].channels * s.bitDepth;
  const rowBytes = (w: number) => (w > 0 ? Math.ceil((w * bpp) / 8) + 1 : 0);
  if (!s.interlace) return rowBytes(s.width) * s.height;
  // Adam7: 7 lượt.
  const passes: [number, number, number, number][] = [
    [0, 0, 8, 8], [4, 0, 8, 8], [0, 4, 4, 8], [2, 0, 4, 4], [0, 2, 2, 4], [1, 0, 2, 2], [0, 1, 1, 2],
  ];
  let total = 0;
  for (const [x0, y0, dx, dy] of passes) {
    const w = Math.max(0, Math.ceil((s.width - x0) / dx));
    const h = Math.max(0, Math.ceil((s.height - y0) / dy));
    if (w && h) total += rowBytes(w) * h;
  }
  return total;
}

/**
 * Xác thực dòng zlib của IDAT bằng zlib của Node (dừng khi vượt kích thước dự kiến) TRƯỚC khi đưa cho pdf-lib:
 * bộ giải nén của UPNG có thể lặp vô hạn với dữ liệu hỏng. Dòng nén lỗi hoặc thừa dữ liệu → INVALID_FILE.
 */
export async function verifyPngData(b: Uint8Array, s: PngStructure = pngStructure(b)): Promise<void> {
  if (!s.idat.length) throw new TakiError("INVALID_FILE", "image.png");
  const expected = pngRawSize(s);
  // Trình duyệt/Web Worker (trình PDF chạy trong renderer): không có zlib của Node → pako, nạp từng lát nhỏ để dừng sớm.
  const zlib = (await import("node:zlib").catch(() => null)) as typeof import("node:zlib") | null;
  if (typeof zlib?.createInflateRaw !== "function" || typeof Buffer === "undefined") return verifyPngDataPako(b, s, expected);
  await new Promise<void>((resolve, reject) => {
    // Đầu zlib (CMF/FLG) kiểm tay; phần nén giải bằng inflateRaw — bỏ qua mã kiểm Adler-32 ở cuối như trình duyệt/pdf.js.
    const first = s.idat.find(([a, z]) => z > a);
    const h0 = first ? b[first[0]] : 0;
    const h1 = first && first[1] - first[0] > 1 ? b[first[0] + 1] : s.idat[1] ? b[s.idat[1][0]] : 0;
    if ((h0 & 0x0f) !== 8 || (h0 >> 4) > 7 || ((h0 << 8) | h1) % 31 !== 0 || h1 & 0x20) {
      reject(new TakiError("INVALID_FILE", "image.png"));
      return;
    }
    let skip = 2;
    const inf = zlib.createInflateRaw();
    let out = 0;
    let done = false;
    const fail = (e?: unknown) => {
      if (done) return;
      done = true;
      inf.destroy();
      reject(new TakiError("INVALID_FILE", "image.png", e ? { cause: e } : undefined));
    };
    inf.on("data", (chunk: Buffer) => {
      out += chunk.length;
      if (out > expected + 1024) fail();
    });
    inf.on("error", fail);
    inf.on("end", () => {
      if (done) return;
      done = true;
      // Thiếu dữ liệu (ảnh cụt) vẫn hợp lệ với trình xem: phần thiếu để trống. Chỉ lỗi zlib hoặc thừa mới từ chối.
      resolve();
    });
    for (const [a, z] of s.idat) {
      if (done) return;
      const cut = Math.min(skip, z - a);
      skip -= cut;
      if (z - a - cut > 0) inf.write(Buffer.from(b.buffer, b.byteOffset + a + cut, z - a - cut));
    }
    inf.end();
  });
}

/** Kiểm dữ liệu nén PNG bằng pako (môi trường không có zlib của Node). */
export function verifyPngDataPako(b: Uint8Array, s: PngStructure, expected: number): void {
  const bad = (cause?: unknown) => new TakiError("INVALID_FILE", "image.png", cause ? { cause } : undefined);
  const first = s.idat.find(([x, y]) => y > x);
  const h0 = first ? b[first[0]] : 0;
  const h1 = first && first[1] - first[0] > 1 ? b[first[0] + 1] : s.idat[1] ? b[s.idat[1][0]] : 0;
  if ((h0 & 0x0f) !== 8 || (h0 >> 4) > 7 || ((h0 << 8) | h1) % 31 !== 0 || h1 & 0x20) throw bad();
  const inf = new pako.Inflate({ raw: true, chunkSize: 64 * 1024 });
  let out = 0;
  inf.onData = (c: Uint8Array) => {
    out += c.length;
  };
  let skip = 2;
  const SLICE = 1024; // ≤ ~1 MB đầu ra mỗi lần nạp (tỉ lệ nén tối đa của deflate ~1032:1)
  for (const [x, y] of s.idat) {
    for (let at = x; at < y; at += SLICE) {
      let lo = at;
      const hi = Math.min(y, at + SLICE);
      const cut = Math.min(skip, hi - lo);
      skip -= cut;
      lo += cut;
      if (hi <= lo) continue;
      inf.push(b.subarray(lo, hi), false);
      if (inf.err) throw bad(inf.msg);
      if (out > expected + 1024) throw bad();
      if ((inf as unknown as { ended?: boolean }).ended) return;
    }
  }
}

/** Các marker mà pdf-lib (JpegEmbedder) coi là SOF — phải khớp đúng danh sách này. */
const PDFLIB_SOF = new Set([0xc0, 0xc1, 0xc2, 0xc3, 0xc5, 0xc6, 0xc7, 0xc8, 0xc9, 0xca, 0xcb, 0xcc, 0xcd, 0xce, 0xcf]);

/**
 * Đọc JPEG chặt như bộ đặt ảnh của pdf-lib: sau SOI, mọi marker phải là 0xFF + mã, có độ dài ngay sau.
 * Byte đệm 0xFF, marker đứng một mình (RST/TEM) hay mã lạ trước SOS → từ chối (nếu không, trình kiểm và pdf-lib
 * đọc lệch nhau: một SOF giấu trong đoạn APP sẽ thành kích thước thật của ảnh trong PDF).
 */
function jpegInfo(b: Uint8Array): ImageInfo {
  const bad = () => new TakiError("INVALID_FILE", "image.jpeg");
  const info: ImageInfo = { kind: "jpeg", width: 0, height: 0, orientation: 1 };
  let o = 2;
  for (let guard = 0; guard < 100_000; guard++) {
    if (o + 4 > b.length) break;
    if (b[o] !== 0xff) throw bad();
    const m = b[o + 1];
    if (m === 0xda || m === 0xd9) break;
    if (m === 0xff || m === 0x00 || m === 0x01 || (m >= 0xd0 && m <= 0xd8)) throw bad();
    const len = u16be(b, o + 2);
    if (len < 2 || o + 2 + len > b.length) {
      if (info.width) break; // cụt sau SOF: kích thước đã biết
      throw bad();
    }
    const seg = o + 4;
    if (PDFLIB_SOF.has(m)) {
      // Nhiều SOF: pdf-lib lấy SOF đầu còn trình đọc PDF có thể lấy SOF sau → kích thước lệch.
      if (info.width || info.height) throw bad();
      if (m === 0xc8 || m === 0xcc || len < 8) throw bad(); // JPG/DAC: không phải SOF thật
      const precision = b[seg];
      info.height = u16be(b, seg + 1);
      info.width = u16be(b, seg + 3);
      // Chỉ baseline/extended/progressive 8-bit (SOF0–2) được đặt thẳng vào PDF.
      if (m > 0xc2 || precision !== 8) info.needsDecode = true;
    } else if (m === 0xe0 && len >= 14 && ascii(b, seg, 5) === "JFIF\0") {
      const unit = b[seg + 7];
      const dx = u16be(b, seg + 8);
      const dy = u16be(b, seg + 10);
      if (unit === 1 || unit === 2) {
        info.dpiX ??= saneDpi(unit === 1 ? dx : dx * 2.54);
        info.dpiY ??= saneDpi(unit === 1 ? dy : dy * 2.54);
      }
    } else if (m === 0xe1 && len >= 16 && ascii(b, seg, 6) === "Exif\0\0") {
      readExif(b.subarray(seg + 6, o + 2 + len), info);
    }
    o += 2 + len;
  }
  if (!info.width || !info.height) throw bad();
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
  if (info.kind === "tiff") return false; // giải mã trong worker bằng bộ đọc TIFF riêng (addTiff)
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

export interface EmbeddedImage {
  ref: PDFRef;
  width: number;
  height: number;
  /** Số điểm ảnh pdf-lib phải giải mã và giữ trong bộ nhớ (0 khi đặt nguyên dòng nén). */
  decodedPixels: number;
}

/** PNG đặt nguyên IDAT được (không alpha, không xen kẽ, không tRNS): PDF hiểu bộ lọc PNG qua Predictor 15. */
function pngPassthrough(s: PngStructure): boolean {
  return !s.animated && s.interlace === 0 && !s.trns && (s.colorType === 0 || s.colorType === 2 || (s.colorType === 3 && !!s.plte));
}

/**
 * Đặt MỘT ảnh PNG/JPEG vào tài liệu PDF an toàn — dùng cho ảnh → PDF và chữ ký ảnh:
 * kiểm cấu trúc chặt, giới hạn điểm ảnh, xác thực dữ liệu nén PNG bằng zlib của Node (UPNG có thể lặp vô hạn),
 * và đối chiếu kích thước pdf-lib đặt vào PDF với kích thước đã kiểm (không cho tệp "giấu" kích thước khác).
 */
export async function embedImageSafely(doc: PDFDocument, input: Uint8Array, opts: { decodedBudget?: number } = {}): Promise<EmbeddedImage> {
  // Bản sao riêng: pdf-lib đọc `bytes.buffer` từ đầu, bỏ qua byteOffset của mảng con.
  const bytes = input.slice();
  const info = imageInfo(bytes);
  assertImageSize(info);
  if (requiresDecode(info)) throw new TakiError("FORMAT_UNSUPPORTED", `image.${info.animated ? "animated" : info.kind}`);
  let ref: PDFRef;
  let width: number;
  let height: number;
  let decodedPixels = 0;
  try {
    if (info.kind === "png") {
      const s = pngStructure(bytes);
      await verifyPngData(bytes, s);
      if (pngPassthrough(s)) {
        // Ghép các IDAT thành một dòng FlateDecode + Predictor 15 (đúng định dạng PNG) — không giải mã.
        const total = s.idat.reduce((n, [a, z]) => n + (z - a), 0);
        const data = new Uint8Array(total);
        let at = 0;
        for (const [a, z] of s.idat) {
          data.set(bytes.subarray(a, z), at);
          at += z - a;
        }
        const channels = PNG_COLOR[s.colorType].channels;
        let colorSpace: unknown = PDFName.of(s.colorType === 2 ? "DeviceRGB" : "DeviceGray");
        if (s.colorType === 3 && s.plte) {
          const pal = bytes.subarray(s.plte[0], s.plte[1]);
          const entries = Math.floor(pal.length / 3);
          if (entries < 1 || entries > 256) throw new TakiError("INVALID_FILE", "image.png");
          const hex = Array.from(pal.subarray(0, entries * 3), (x) => x.toString(16).padStart(2, "0")).join("");
          colorSpace = doc.context.obj([PDFName.of("Indexed"), PDFName.of("DeviceRGB"), entries - 1, PDFHexString.of(hex)]);
        }
        const stream = doc.context.stream(data, {
          Type: "XObject",
          Subtype: "Image",
          Width: s.width,
          Height: s.height,
          BitsPerComponent: s.bitDepth,
          ColorSpace: colorSpace as never,
          Filter: "FlateDecode",
          DecodeParms: { Predictor: 15, Colors: channels, BitsPerComponent: s.bitDepth, Columns: s.width },
        });
        ref = doc.context.register(stream);
        width = s.width;
        height = s.height;
      } else {
        decodedPixels = s.width * s.height;
        if (opts.decodedBudget !== undefined && decodedPixels > opts.decodedBudget) throw new TakiError("FORMAT_UNSUPPORTED", "image.batchTooLarge");
        const img = await doc.embedPng(bytes);
        ref = img.ref;
        width = img.width;
        height = img.height;
      }
    } else {
      const img = await doc.embedJpg(bytes);
      ref = img.ref;
      width = img.width;
      height = img.height;
    }
  } catch (e) {
    if (e instanceof TakiError) throw e;
    throw new TakiError("INVALID_FILE", `image.${info.kind}`, { cause: e });
  }
  // pdf-lib phải thấy đúng kích thước đã kiểm — lệch nghĩa là tệp đánh lừa bước kiểm (hai IHDR, SOF giấu…).
  if (width !== info.width || height !== info.height) throw new TakiError("INVALID_FILE", `image.${info.kind}`);
  return { ref, width, height, decodedPixels };
}

/**
 * Ghép ảnh thành PDF từng ảnh một: mỗi ảnh được đặt (embed) ĐÚNG MỘT lần rồi bỏ tham chiếu đầu vào;
 * có ngân sách tổng điểm ảnh cho cả lần mở và ngân sách riêng cho điểm ảnh phải giải mã trong bộ nhớ.
 */
export class ImageBatch {
  private doc: Promise<PDFDocument>;
  private pixels = 0;
  private decoded = 0;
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
    const info: ImageInfo = { ...base, ...Object.fromEntries(Object.entries(im.info ?? {}).filter(([, v]) => v !== undefined)) };
    const doc = await this.doc;
    const emb = await embedImageSafely(doc, im.bytes, { decodedBudget: MAX_DECODED_BATCH_PIXELS - this.decoded });
    this.decoded += emb.decodedPixels;
    const size = pageSizeFor(info);
    const page = doc.addPage([size.width, size.height]);
    const name = page.node.newXObject("Im", emb.ref);
    const m = orientationMatrix(info.orientation, size.width, size.height);
    page.pushOperators(pushGraphicsState(), concatTransformationMatrix(...m), drawObject(name), popGraphicsState());
    this.pages.push(size);
    return size;
  }
  /**
   * TIFF (một hoặc nhiều trang) → mỗi trang một trang PDF. Mỗi trang được giải mã trong bộ nhớ (tính vào ngân sách
   * điểm ảnh giải mã) rồi đặt ngay vào PDF dạng nén Flate; dữ liệu giải mã không giữ lại.
   */
  async addTiff(bytes: Uint8Array): Promise<{ width: number; height: number }[]> {
    const pages = tiffPages(bytes);
    const doc = await this.doc;
    const out: { width: number; height: number }[] = [];
    for (const p of pages) {
      assertImageSize({ kind: "tiff", width: p.width, height: p.height, orientation: 1 });
      this.reserve(p.width, p.height);
      const px = p.width * p.height;
      if (this.decoded + px > MAX_DECODED_BATCH_PIXELS) throw new TakiError("FORMAT_UNSUPPORTED", "image.batchTooLarge");
      this.decoded += px;
      const emb = embedTiffPage(doc, bytes, p);
      const info: ImageInfo = { kind: "tiff", width: emb.width, height: emb.height, dpiX: p.dpiX, dpiY: p.dpiY, orientation: p.orientation };
      const size = pageSizeFor(info);
      const page = doc.addPage([size.width, size.height]);
      const name = page.node.newXObject("Im", emb.ref);
      page.pushOperators(pushGraphicsState(), concatTransformationMatrix(...orientationMatrix(info.orientation, size.width, size.height)), drawObject(name), popGraphicsState());
      this.pages.push(size);
      out.push(size);
    }
    return out;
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
    if (sniffImage(im.bytes) === "tiff") {
      await batch.addTiff(im.bytes);
      continue;
    }
    const info = imageInfo(im.bytes);
    batch.reserve(info.width, info.height);
    await batch.add(im);
  }
  return { bytes: await batch.finish(), pages: batch.pages };
}
