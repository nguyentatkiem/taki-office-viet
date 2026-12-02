import UTIF from "utif2";
import pako from "pako";
import { PDFDocument, PDFName, type PDFRef } from "pdf-lib";
import { TakiError } from "@taki/core";

/**
 * Ảnh TIFF → trang PDF (PDF-05): bản scan/fax nhiều trang. Cấu trúc IFD được đọc bằng bộ phân tích RIÊNG có giới hạn:
 * không theo vòng IFD; từ chối tag trùng; chỉ dựng mảng cho tag dải/ô (273/279/324/325) và bảng màu, các tag khác chỉ
 * đọc giá trị đầu; ngân sách số phần tử cho cả tệp; kiểm số dải/ô, kích thước ô, độ dài dữ liệu so với kích thước giải
 * nén kỳ vọng, vùng dữ liệu nằm trong tệp và không chồng nhau. Mọi thao tác ở đây chỉ tỉ lệ với phần đầu IFD đã đọc.
 *
 * Giải nén LZW / Deflate / PackBits do mã RIÊNG thực hiện với giới hạn đầu ra = kích thước dải/ô kỳ vọng (chặn bom
 * giải nén); utif2 chỉ nhận dữ liệu đã giải nén (hoặc CCITT G3/G4 — đầu ra bị giới hạn bởi bộ đệm đích) để áp
 * predictor, thứ tự bit và đổi sang RGBA. Không gọi UTIF.decode (lặp vô hạn với IFD vòng).
 *
 * Hỗ trợ: không nén, PackBits, LZW, Deflate, CCITT 1D/G3/G4 (fax); 1/2/4/8/16 bit, xám, RGB, bảng màu, CMYK.
 * Chưa hỗ trợ: BigTIFF, JPEG trong TIFF, PlanarConfiguration 2.
 */

export const MAX_TIFF_PAGES = 200;
const MAX_ENTRIES = 1024;
/** Tổng số phần tử mảng (offset/độ dài dải, bảng màu) được đọc cho cả tệp. */
const MAX_VALUES = 2_000_000;
/** Tag được đọc (bỏ qua mọi tag khác — kể cả SubIFD, XMP, ICC). */
const WANTED = new Set([254, 256, 257, 258, 259, 262, 266, 273, 274, 277, 278, 279, 282, 283, 284, 292, 293, 296, 317, 320, 322, 323, 324, 325, 338, 339]);
const ARRAY_TAGS = new Set([273, 279, 324, 325]);
const COMPRESSION_OK = new Set([1, 2, 3, 4, 5, 8, 32773, 32946]);
const PHOTOMETRIC_OK = new Set([0, 1, 2, 3, 5]);
const TYPE_SIZE: Record<number, number> = { 1: 1, 2: 1, 3: 2, 4: 4, 5: 8, 6: 1, 7: 1, 8: 2, 9: 4, 10: 8, 11: 4, 12: 8, 16: 8 };

export interface TiffPageInfo {
  width: number;
  height: number;
  dpiX?: number;
  dpiY?: number;
  orientation: number;
  /** IFD dạng utif2 (`t256`: [w], …) chỉ gồm tag đã kiểm. */
  ifd: Record<string, unknown>;
  compression: number;
  /** Từng dải/ô: vị trí, độ dài nén, kích thước giải nén kỳ vọng. */
  chunks: { off: number; len: number; expected: number }[];
  tiled: boolean;
}

function reader(b: Uint8Array) {
  if (b.length < 8) throw new TakiError("INVALID_FILE", "image.tiff");
  const le = b[0] === 0x49 && b[1] === 0x49;
  const dv = new DataView(b.buffer, b.byteOffset, b.byteLength);
  if (dv.getUint16(2, le) !== 42) throw new TakiError("FORMAT_UNSUPPORTED", "image.tiff"); // BigTIFF (43) chưa hỗ trợ
  return { le, dv, u16: (o: number) => dv.getUint16(o, le), u32: (o: number) => dv.getUint32(o, le) };
}

/** Độ dài nén tối đa chấp nhận cho một dải/ô theo kích thước giải nén kỳ vọng. */
function maxCompressed(expected: number, comp: number): number {
  if (comp === 2 || comp === 3 || comp === 4) return expected * 4 + 4096; // fax: ảnh nhiễu có thể phình
  return expected * 2 + 1024;
}

/** Đọc cấu trúc mọi trang TIFF (không giải mã điểm ảnh). `truncatedOk`: phần đầu tệp — IFD ngoài phạm vi thì dừng. */
export function tiffPages(b: Uint8Array, opts: { truncatedOk?: boolean } = {}): TiffPageInfo[] {
  const { u16, u32, dv, le } = reader(b);
  const bad = (code: "INVALID_FILE" | "FORMAT_UNSUPPORTED" = "INVALID_FILE", d = "image.tiff") => new TakiError(code, d);
  const range = () => (opts.truncatedOk ? bad("INVALID_FILE", "image.tiffRange") : bad());
  const pages: TiffPageInfo[] = [];
  const seen = new Set<number>();
  let budget = MAX_VALUES;
  let off = u32(4);
  while (off !== 0) {
    if (seen.has(off)) throw bad("INVALID_FILE", "image.tiffLoop");
    seen.add(off);
    if (pages.length >= MAX_TIFF_PAGES) throw bad("FORMAT_UNSUPPORTED", "image.tooMany");
    if (off + 2 > b.length) {
      if (opts.truncatedOk && pages.length) break;
      throw range();
    }
    const n = u16(off);
    if (n > MAX_ENTRIES) throw bad();
    if (off + 2 + n * 12 + 4 > b.length) throw range();
    const ifd: Record<string, unknown> = {};
    const tags = new Set<number>();
    for (let i = 0; i < n; i++) {
      const e = off + 2 + i * 12;
      const tag = u16(e);
      if (tags.has(tag)) throw bad(); // tag trùng: tệp hỏng/độc hại
      tags.add(tag);
      if (!WANTED.has(tag)) continue;
      const type = u16(e + 2);
      const count = u32(e + 4);
      const sz = TYPE_SIZE[type];
      if (!sz || count === 0) continue;
      const isArray = ARRAY_TAGS.has(tag) || tag === 320;
      // Tag thường chỉ đọc giá trị đầu (258: tối đa 8 giá trị — số mẫu ≤ 5).
      const want = isArray ? count : tag === 258 ? Math.min(count, 8) : 1;
      if (tag === 258 && count > 8) throw bad("FORMAT_UNSUPPORTED", "image.tiff");
      if (isArray) {
        if (count > (tag === 320 ? 3 * 65536 : 1_000_000) || count > budget) throw bad();
        budget -= count;
      }
      const bytes = count * sz;
      const at = bytes <= 4 ? e + 8 : u32(e + 8);
      if (at + want * sz > b.length || (isArray && at + bytes > b.length)) throw range();
      const read = (k: number): number => {
        const p = at + k * sz;
        switch (type) {
          case 3: return dv.getUint16(p, le);
          case 8: return dv.getInt16(p, le);
          case 4: return dv.getUint32(p, le);
          case 9: return dv.getInt32(p, le);
          case 5: case 10: {
            const num = type === 5 ? dv.getUint32(p, le) : dv.getInt32(p, le);
            const den = type === 5 ? dv.getUint32(p + 4, le) : dv.getInt32(p + 4, le);
            return den ? num / den : 0;
          }
          case 11: return dv.getFloat32(p, le);
          case 12: return dv.getFloat64(p, le);
          case 16: return Number(dv.getBigUint64(p, le));
          default: return b[p];
        }
      };
      const vals = new Array<number>(want);
      for (let k = 0; k < want; k++) vals[k] = read(k);
      ifd[`t${tag}`] = vals;
    }
    const next = u32(off + 2 + n * 12);
    const num = (t: number, d?: number) => {
      const v = ifd[`t${t}`] as number[] | undefined;
      return v && v.length ? v[0] : d;
    };
    // Ảnh thu nhỏ (reduced-resolution, bit 0 của NewSubfileType) không phải một trang.
    if (!(num(254, 0)! & 1)) pages.push(checkPage(b, ifd, num, opts.truncatedOk ?? false));
    off = next;
  }
  if (!pages.length) throw bad();
  return pages;
}

function checkPage(b: Uint8Array, ifd: Record<string, unknown>, num: (t: number, d?: number) => number | undefined, truncatedOk: boolean): TiffPageInfo {
  const bad = (code: "INVALID_FILE" | "FORMAT_UNSUPPORTED" = "INVALID_FILE", d = "image.tiff") => new TakiError(code, d);
  const width = num(256) ?? 0;
  const height = num(257) ?? 0;
  if (!(width >= 1 && height >= 1 && Number.isInteger(width) && Number.isInteger(height))) throw bad();
  const comp = num(259, 1)!;
  if (!COMPRESSION_OK.has(comp)) throw bad("FORMAT_UNSUPPORTED", "image.tiffCompression");
  const spp = num(277, 1)!;
  if (!(spp >= 1 && spp <= 5)) throw bad("FORMAT_UNSUPPORTED");
  const bpsList = (ifd.t258 as number[] | undefined) ?? [1];
  if (bpsList.some((x) => x !== bpsList[0]) || ![1, 2, 4, 8, 16].includes(bpsList[0])) throw bad("FORMAT_UNSUPPORTED", "image.tiffBits");
  const bps = bpsList[0];
  if (num(284, 1) !== 1) throw bad("FORMAT_UNSUPPORTED"); // PlanarConfiguration 2
  const photometric = num(262, spp >= 3 ? 2 : 1)!;
  if (!PHOTOMETRIC_OK.has(photometric)) throw bad("FORMAT_UNSUPPORTED");
  ifd.t262 = [photometric];
  if (photometric === 3) {
    const map = ifd.t320 as number[] | undefined;
    if (bps > 8 || !map || map.length < 3 * (1 << bps)) throw bad();
  }
  if (photometric === 5 && (spp < 4 || bps !== 8)) throw bad("FORMAT_UNSUPPORTED");
  if ((comp === 2 || comp === 3 || comp === 4) && (bps !== 1 || spp !== 1)) throw bad();
  const bipp = bps * spp;
  const tiled = ifd.t322 !== undefined || ifd.t323 !== undefined;
  let offsets: number[] | undefined;
  let counts: number[] | undefined;
  const expected: number[] = [];
  if (tiled) {
    const tw = num(322) ?? 0;
    const th = num(323) ?? 0;
    if (!(tw >= 16 && tw <= 4096 && th >= 16 && th <= 4096 && tw % 16 === 0 && th % 16 === 0)) throw bad();
    offsets = ifd.t324 as number[] | undefined;
    counts = ifd.t325 as number[] | undefined;
    const nt = Math.ceil(width / tw) * Math.ceil(height / th);
    if (!offsets || !counts || offsets.length < nt || counts.length < nt) throw bad();
    offsets = offsets.slice(0, nt);
    counts = counts.slice(0, nt);
    const e = Math.ceil((tw * bipp) / 8) * th;
    for (let k = 0; k < nt; k++) expected.push(e);
    delete ifd.t273;
    delete ifd.t279;
  } else {
    offsets = ifd.t273 as number[] | undefined;
    counts = ifd.t279 as number[] | undefined;
    const rps = Math.max(1, Math.min(num(278, height)!, height));
    const ns = Math.ceil(height / rps);
    if (!offsets || !counts || offsets.length < ns || counts.length < ns) throw bad();
    offsets = offsets.slice(0, ns);
    counts = counts.slice(0, ns);
    const row = Math.ceil((width * bipp) / 8);
    for (let k = 0; k < ns; k++) expected.push(Math.min(rps, height - k * rps) * row);
    delete ifd.t324;
    delete ifd.t325;
  }
  const chunks = offsets.map((o, k) => ({ off: o, len: counts![k], expected: expected[k] }));
  for (const c of chunks) {
    if (c.len > maxCompressed(c.expected, comp)) throw bad();
    if (!truncatedOk && c.off + c.len > b.length) throw bad();
  }
  // Vùng dữ liệu không được trùng/chồng nhau (chặn khuếch đại: nhiều dải trỏ cùng một khối nén).
  const sorted = chunks.filter((c) => c.len > 0).sort((x, y) => x.off - y.off);
  for (let k = 1; k < sorted.length; k++) if (sorted[k - 1].off + sorted[k - 1].len > sorted[k].off) throw bad();
  const unit = num(296, 2)!;
  const toDpi = (v: number | undefined) => (v && Number.isFinite(v) && v > 0 ? (unit === 3 ? v * 2.54 : unit === 2 ? v : undefined) : undefined);
  const orientation = Math.min(8, Math.max(1, Math.floor(num(274, 1)!) || 1));
  return { width, height, dpiX: toDpi(num(282)), dpiY: toDpi(num(283)), orientation, ifd, compression: comp, chunks, tiled };
}

// ---------- Giải nén có giới hạn đầu ra ----------

const STOP = new Error("cap");

/** Deflate (zlib trong TIFF; bỏ 2 byte đầu như libtiff/utif2 → raw inflate), đầu ra ≤ cap. */
export function inflateCapped(src: Uint8Array, cap: number): Uint8Array {
  const out = new Uint8Array(cap);
  let n = 0;
  const inf = new pako.Inflate({ raw: true, chunkSize: 64 * 1024 });
  inf.onData = (c: Uint8Array) => {
    const take = Math.min(c.length, cap - n);
    out.set(c.subarray(0, take), n);
    n += take;
    if (n >= cap) throw STOP;
  };
  inf.onEnd = () => undefined;
  try {
    inf.push(src.subarray(Math.min(2, src.length)), true);
  } catch (e) {
    if (e !== STOP) throw new TakiError("INVALID_FILE", "image.tiff", { cause: e });
  }
  if (inf.err && n === 0) throw new TakiError("INVALID_FILE", "image.tiff");
  return out;
}

/** LZW của TIFF (MSB trước, "early change"), đầu ra ≤ cap. */
export function lzwCapped(src: Uint8Array, cap: number): Uint8Array {
  const out = new Uint8Array(cap);
  const prefix = new Int32Array(4096);
  const suffix = new Uint8Array(4096);
  const first = new Uint8Array(4096);
  const len = new Uint16Array(4096);
  for (let i = 0; i < 256; i++) {
    prefix[i] = -1;
    suffix[i] = i;
    first[i] = i;
    len[i] = 1;
  }
  let o = 0;
  let bit = 0;
  const total = src.length * 8;
  let width = 9;
  let next = 258;
  let prev = -1;
  const emit = (code: number) => {
    const l = len[code];
    let p = o + l - 1;
    for (let c = code; c >= 0 && p >= o; c = prefix[c], p--) if (p < cap) out[p] = suffix[c];
    o += l;
  };
  while (o < cap && bit + width <= total) {
    let code = 0;
    for (let k = 0; k < width; k++, bit++) code = (code << 1) | ((src[bit >> 3] >> (7 - (bit & 7))) & 1);
    if (code === 256) {
      width = 9;
      next = 258;
      prev = -1;
      continue;
    }
    if (code === 257) break;
    if (prev < 0) {
      if (code > 255) break;
      emit(code);
      prev = code;
      continue;
    }
    let added = -1;
    if (code < next) {
      emit(code);
      if (next < 4096) added = next;
      if (added >= 0) {
        prefix[added] = prev;
        suffix[added] = first[code];
        first[added] = first[prev];
        len[added] = Math.min(65535, len[prev] + 1);
      }
    } else if (code === next && next < 4096) {
      prefix[next] = prev;
      suffix[next] = first[prev];
      first[next] = first[prev];
      len[next] = Math.min(65535, len[prev] + 1);
      added = next;
      emit(code);
    } else break; // mã hỏng
    if (added >= 0) next++;
    if (next + 1 >= 1 << width && width < 12) width++;
    prev = code;
  }
  return out;
}

/** PackBits, đầu ra ≤ cap. */
export function packBitsCapped(src: Uint8Array, cap: number): Uint8Array {
  const out = new Uint8Array(cap);
  let o = 0;
  let i = 0;
  while (i < src.length && o < cap) {
    const h = (src[i++] << 24) >> 24;
    if (h >= 0) {
      const n = Math.min(h + 1, src.length - i, cap - o);
      out.set(src.subarray(i, i + n), o);
      o += n;
      i += h + 1;
    } else if (h !== -128) {
      const n = Math.min(1 - h, cap - o);
      if (i >= src.length) break;
      out.fill(src[i++], o, o + n);
      o += n;
    }
  }
  return out;
}

/** Dữ liệu điểm ảnh đã giải nén (cùng bố cục dải/ô) để utif2 chỉ còn áp predictor/bit/màu. */
function decompressed(file: Uint8Array, page: TiffPageInfo): { buf: Uint8Array; ifd: Record<string, unknown> } {
  const comp = page.compression;
  const ifd = { ...page.ifd };
  if (comp === 1 || comp === 2 || comp === 3 || comp === 4) {
    // utif2 chép/giải mã fax trực tiếp vào bộ đệm đích có kích thước cố định; độ dài vào đã được giới hạn.
    ifd[page.tiled ? "t324" : "t273"] = page.chunks.map((c) => c.off);
    ifd[page.tiled ? "t325" : "t279"] = page.chunks.map((c) => c.len);
    return { buf: file, ifd };
  }
  const total = page.chunks.reduce((s, c) => s + c.expected, 0);
  const buf = new Uint8Array(total);
  const offs: number[] = [];
  let at = 0;
  for (const c of page.chunks) {
    const src = file.subarray(c.off, c.off + c.len);
    const dec = comp === 5 ? lzwCapped(src, c.expected) : comp === 32773 ? packBitsCapped(src, c.expected) : inflateCapped(src, c.expected);
    buf.set(dec, at);
    offs.push(at);
    at += c.expected;
  }
  ifd.t259 = [1];
  ifd[page.tiled ? "t324" : "t273"] = offs;
  ifd[page.tiled ? "t325" : "t279"] = page.chunks.map((c) => c.expected);
  return { buf, ifd };
}

function cmykToRgba(d: Uint8Array, area: number, spp: number): Uint8Array {
  if (spp < 4 || d.length < area * spp) throw new Error("cmyk");
  const out = new Uint8Array(area * 4);
  for (let i = 0; i < area; i++) {
    const s = i * spp;
    const k = (255 - d[s + 3]) / 255;
    out[4 * i] = Math.round((255 - d[s]) * k);
    out[4 * i + 1] = Math.round((255 - d[s + 1]) * k);
    out[4 * i + 2] = Math.round((255 - d[s + 2]) * k);
    out[4 * i + 3] = 255;
  }
  return out;
}

/** utif2 ghi log ra console (ô TIFF, nén lạ) — tắt trong lúc gọi. */
function quiet<T>(f: () => T): T {
  const c = console as unknown as Record<string, unknown>;
  const saved = { log: c.log, warn: c.warn, info: c.info };
  c.log = c.warn = c.info = () => undefined;
  try {
    return f();
  } finally {
    Object.assign(c, saved);
  }
}

/**
 * Giải mã MỘT trang (điểm ảnh) và đặt vào PDF thành ảnh XObject nén Flate: 1 bit khi là ảnh đen trắng (fax/scan),
 * xám 8 bit khi không có màu, ngược lại RGB 8 bit. Bộ nhớ: dữ liệu giải mã chỉ sống trong hàm này.
 */
export function embedTiffPage(doc: PDFDocument, file: Uint8Array, page: TiffPageInfo): { ref: PDFRef; width: number; height: number } {
  const w = page.width;
  const h = page.height;
  let rgba: Uint8Array;
  try {
    const { buf, ifd } = decompressed(file, page);
    const img = ifd as Record<string, unknown> & { data?: Uint8Array; width?: number; height?: number };
    // utif2 đọc từ ArrayBuffer từ vị trí 0.
    const ab = buf.byteOffset === 0 && buf.byteLength === buf.buffer.byteLength ? buf.buffer : buf.slice().buffer;
    quiet(() => UTIF.decodeImage(ab as ArrayBuffer, img as never));
    if (!img.data || img.width !== w || img.height !== h) throw new Error("decode");
    const photometric = (page.ifd.t262 as number[])[0];
    rgba = photometric === 5 ? cmykToRgba(img.data, w * h, (page.ifd.t277 as number[] | undefined)?.[0] ?? 4) : quiet(() => UTIF.toRGBA8(img as never));
  } catch (e) {
    throw e instanceof TakiError ? e : new TakiError("INVALID_FILE", "image.tiff", { cause: e });
  }
  if (rgba.length < w * h * 4) throw new TakiError("INVALID_FILE", "image.tiff");
  let gray = true;
  let bilevel = true;
  for (let i = 0; i < w * h * 4 && (gray || bilevel); i += 4) {
    const r = rgba[i], g = rgba[i + 1], bl = rgba[i + 2];
    if (r !== g || g !== bl) gray = false;
    if (r !== 0 && r !== 255) bilevel = false;
  }
  bilevel = bilevel && gray;
  let data: Uint8Array;
  let bpc = 8;
  let cs = "DeviceRGB";
  if (bilevel) {
    bpc = 1;
    cs = "DeviceGray";
    const row = Math.ceil(w / 8);
    data = new Uint8Array(row * h);
    for (let y = 0; y < h; y++)
      for (let x = 0; x < w; x++) if (rgba[(y * w + x) * 4]) data[y * row + (x >> 3)] |= 0x80 >> (x & 7);
  } else if (gray) {
    cs = "DeviceGray";
    data = new Uint8Array(w * h);
    for (let i = 0; i < w * h; i++) data[i] = rgba[4 * i];
  } else {
    data = new Uint8Array(w * h * 3);
    for (let i = 0; i < w * h; i++) {
      data[3 * i] = rgba[4 * i];
      data[3 * i + 1] = rgba[4 * i + 1];
      data[3 * i + 2] = rgba[4 * i + 2];
    }
  }
  const stream = doc.context.flateStream(data, { Type: "XObject", Subtype: "Image", Width: w, Height: h, BitsPerComponent: bpc, ColorSpace: PDFName.of(cs) });
  return { ref: doc.context.register(stream), width: w, height: h };
}
