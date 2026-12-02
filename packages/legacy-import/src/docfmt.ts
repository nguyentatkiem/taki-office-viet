/**
 * Định dạng trong Word 97–2003 ([MS-DOC]): SPRM (CHPX/PAPX), kiểu (STSH), danh sách (PlfLst/PlfLfo), ảnh nội dòng (PICF
 * trong luồng Data). Mọi phép đọc có kiểm biên; lỗi cấu trúc → bỏ qua phần định dạng đó (chữ vẫn được chuyển).
 */

export interface CharProps {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  /** Cỡ chữ theo nửa điểm. */
  hps?: number;
  ftc?: number;
  color?: string;
  hidden?: boolean;
  /** Vị trí ảnh trong luồng Data (sprmCPicLocation). */
  picLocation?: number;
  special?: boolean;
}

export interface ParaProps {
  istd: number;
  align?: "left" | "center" | "right" | "justify";
  left?: number;
  right?: number;
  firstLine?: number;
  before?: number;
  after?: number;
  line?: { value: number; rule: "auto" | "exact" | "atLeast" };
  ilfo?: number;
  ilvl?: number;
  outline?: number;
  inTable?: boolean;
  ttp?: boolean;
  /** Ranh giới cột (twip) từ sprmTDefTable — chỉ ở đoạn kết thúc hàng. */
  colEdges?: number[];
}

/** Bảng màu ico ([MS-DOC] Ico). */
const ICO = ["", "000000", "0000FF", "00FFFF", "00FF00", "FF00FF", "FF0000", "FFFF00", "FFFFFF", "000080", "008080", "008000", "800080", "800000", "808000", "808080", "C0C0C0"];

/** Độ dài toán hạng theo spra (bit 13–15 của sprm). */
function operandLen(b: Uint8Array, op: number, q: number, end: number): number {
  const spra = op >> 13;
  const fixed = [1, 1, 2, 4, 2, 2, -1, 3][spra];
  if (fixed >= 0) return fixed;
  if (q >= end) return -1;
  // sprmTDefTable / sprmTDefTable10: cb là 2 byte (cb + 1 = tổng độ dài toán hạng).
  if (op === 0xd608 || op === 0xd606) {
    if (q + 2 > end) return -1;
    return (b[q] | (b[q + 1] << 8)) + 1;
  }
  // sprmPChgTabs: cb = 255 là dạng đặc biệt (hiếm) — dừng đọc.
  if (op === 0xc615 && b[q] === 255) return -1;
  return b[q] + 1;
}

/** Duyệt grpprl trong [start, end): gọi cb(op, vị trí toán hạng). Dừng khi gặp toán hạng vượt biên. */
export function eachSprm(b: Uint8Array, start: number, end: number, cb: (op: number, q: number, len: number) => void): void {
  let q = start;
  end = Math.min(end, b.length);
  for (let guard = 0; q + 2 <= end && guard < 4096; guard++) {
    const op = b[q] | (b[q + 1] << 8);
    q += 2;
    const len = operandLen(b, op, q, end);
    if (len < 0 || q + len > end) return;
    cb(op, q, len);
    q += len;
  }
}

const u16 = (b: Uint8Array, q: number) => b[q] | (b[q + 1] << 8);
const i16 = (b: Uint8Array, q: number) => (u16(b, q) << 16) >> 16;
const u32 = (b: Uint8Array, q: number) => (b[q] | (b[q + 1] << 8) | (b[q + 2] << 16) | (b[q + 3] << 24)) >>> 0;

/** Toggle sprm: 0 tắt, 1 bật, 0x80 = như kiểu, 0x81 = ngược kiểu. */
const toggle = (v: number, styleVal: boolean | undefined) => (v === 0 ? false : v === 1 ? true : v === 0x80 ? !!styleVal : v === 0x81 ? !styleVal : undefined);

export function applyChp(b: Uint8Array, start: number, end: number, base: CharProps, charStyle?: (istd: number) => CharProps | undefined): CharProps {
  let p: CharProps = { ...base };
  const style = base;
  eachSprm(b, start, end, (op, q) => {
    switch (op) {
      case 0x4a30: {
        // sprmCIstd: áp kiểu ký tự trước các sprm khác.
        const cs = charStyle?.(u16(b, q));
        if (cs) p = { ...p, ...cs };
        break;
      }
      case 0x0835:
        p.bold = toggle(b[q], style.bold) ?? p.bold;
        break;
      case 0x0836:
        p.italic = toggle(b[q], style.italic) ?? p.italic;
        break;
      case 0x0837:
      case 0x2a53:
        p.strike = toggle(b[q], style.strike) ?? p.strike;
        break;
      case 0x083c:
        p.hidden = toggle(b[q], style.hidden) ?? p.hidden;
        break;
      case 0x2a3e:
        p.underline = b[q] !== 0;
        break;
      case 0x4a43:
        p.hps = u16(b, q);
        break;
      case 0x4a4f:
        p.ftc = u16(b, q);
        break;
      case 0x2a42:
        p.color = ICO[b[q]] || undefined;
        break;
      case 0x6870: {
        // COLORREF: r, g, b, fAuto.
        if (b[q + 3] === 0xff) p.color = undefined;
        else p.color = [b[q], b[q + 1], b[q + 2]].map((x) => x.toString(16).padStart(2, "0")).join("").toUpperCase();
        break;
      }
      case 0x6a03:
        p.picLocation = u32(b, q);
        break;
      case 0x0855:
        p.special = b[q] !== 0;
        break;
    }
  });
  return p;
}

export function applyPap(b: Uint8Array, start: number, end: number, base: ParaProps): ParaProps {
  const p: ParaProps = { ...base };
  eachSprm(b, start, end, (op, q) => {
    switch (op) {
      case 0x2403:
      case 0x2461:
        p.align = (["left", "center", "right", "justify", "justify"] as const)[b[q]] ?? p.align;
        break;
      case 0x840f:
      case 0x845e:
        p.left = i16(b, q);
        break;
      case 0x840e:
      case 0x845d:
        p.right = i16(b, q);
        break;
      case 0x8411:
      case 0x8460:
        p.firstLine = i16(b, q);
        break;
      case 0xa413:
        p.before = u16(b, q);
        break;
      case 0xa414:
        p.after = u16(b, q);
        break;
      case 0x6412: {
        const dya = i16(b, q);
        const mult = i16(b, q + 2);
        p.line = mult ? { value: dya, rule: "auto" } : dya < 0 ? { value: -dya, rule: "exact" } : { value: dya, rule: "atLeast" };
        break;
      }
      case 0x260a:
        p.ilvl = b[q];
        break;
      case 0x460b:
        p.ilfo = i16(b, q);
        break;
      case 0x2640:
        p.outline = b[q];
        break;
      case 0x2416:
        p.inTable = b[q] !== 0;
        break;
      case 0x2417:
      case 0x244b:
        if (b[q]) p.ttp = true;
        break;
      case 0xd608: {
        // TDefTableOperand: cb(2) itcMac(1) rgdxaCenter(itcMac+1 × int16) …
        const itc = b[q + 2];
        if (itc > 0 && itc <= 63 && q + 3 + (itc + 1) * 2 <= b.length) {
          const edges: number[] = [];
          for (let i = 0; i <= itc; i++) edges.push(i16(b, q + 3 + i * 2));
          p.colEdges = edges;
        }
        break;
      }
    }
  });
  return p;
}

// ---------------- Kiểu (STSH) ----------------

export interface StyleSheet {
  /** sti 1..9 = Heading 1..9. */
  heading(istd: number): number | undefined;
  para(istd: number): ParaProps;
  char(istd: number): CharProps;
  defaultFtc?: number;
}

interface RawStd {
  sti: number;
  stk: number;
  base: number;
  papx?: [number, number];
  chpx?: [number, number];
}

export function readStyles(table: Uint8Array, fc: number, lcb: number): StyleSheet {
  const raw: (RawStd | null)[] = [];
  let defaultFtc: number | undefined;
  try {
    if (lcb > 4 && fc + lcb <= table.length) {
      const end = fc + lcb;
      const cbStshi = u16(table, fc);
      const shi = fc + 2;
      const cstd = Math.min(u16(table, shi), 4096);
      const cbBase = u16(table, shi + 2);
      if (cbStshi >= 18) defaultFtc = u16(table, shi + 12);
      let p = fc + 2 + cbStshi;
      for (let i = 0; i < cstd && p + 2 <= end; i++) {
        const cb = u16(table, p);
        const s = p + 2;
        p = s + cb;
        if (!cb || p > end || cb < 10) {
          raw.push(null);
          continue;
        }
        const sti = u16(table, s) & 0x0fff;
        const w1 = u16(table, s + 2);
        const stk = w1 & 0x0f;
        const istdBase = w1 >> 4;
        const cupx = u16(table, s + 4) & 0x0f;
        const r: RawStd = { sti, stk, base: istdBase };
        // Tên (Xstz) sau phần cơ sở; rồi các UPX căn chẵn.
        let q = s + cbBase;
        if (q + 2 > p) {
          raw.push(r);
          continue;
        }
        const cch = u16(table, q);
        q += 2 + cch * 2 + 2;
        const upx: [number, number][] = [];
        for (let k = 0; k < cupx && q < p; k++) {
          if ((q - s) & 1) q++;
          if (q + 2 > p) break;
          const cbUpx = u16(table, q);
          q += 2;
          if (q + cbUpx > p) break;
          upx.push([q, q + cbUpx]);
          q += cbUpx;
        }
        if (stk === 1) {
          if (upx[0] && upx[0][1] - upx[0][0] >= 2) r.papx = [upx[0][0] + 2, upx[0][1]];
          if (upx[1]) r.chpx = upx[1];
        } else if (stk === 2 && upx[0]) r.chpx = upx[0];
        raw.push(r);
      }
    }
  } catch {
    /* bảng kiểu hỏng: bỏ */
  }
  const paraCache = new Map<number, ParaProps>();
  const charCache = new Map<number, CharProps>();
  const para = (istd: number, depth = 0): ParaProps => {
    const c = paraCache.get(istd);
    if (c) return c;
    const r = raw[istd];
    let p: ParaProps = { istd };
    if (r && depth < 12) {
      if (r.base !== 0x0fff && r.base !== istd) p = { ...para(r.base, depth + 1), istd };
      if (r.papx) p = applyPap(table, r.papx[0], r.papx[1], p);
    }
    paraCache.set(istd, p);
    return p;
  };
  const char = (istd: number, depth = 0): CharProps => {
    const c = charCache.get(istd);
    if (c) return c;
    const r = raw[istd];
    let p: CharProps = {};
    if (r && depth < 12) {
      if (r.base !== 0x0fff && r.base !== istd) p = char(r.base, depth + 1);
      if (r.chpx) p = applyChp(table, r.chpx[0], r.chpx[1], p);
    }
    charCache.set(istd, p);
    return p;
  };
  return {
    heading: (istd) => {
      const sti = raw[istd]?.sti;
      return sti !== undefined && sti >= 1 && sti <= 9 ? sti : undefined;
    },
    para,
    char,
    defaultFtc,
  };
}

// ---------------- Danh sách ----------------

/** ilfo (1-based) + ilvl → có số thứ tự (true) hay gạch đầu dòng (false); undefined nếu không đọc được. */
export function readLists(table: Uint8Array, lst: { fc: number; lcb: number }, lfo: { fc: number; lcb: number }): (ilfo: number, ilvl: number) => boolean | undefined {
  const byLsid = new Map<number, number[]>();
  const lfoLsid: number[] = [];
  try {
    if (lst.lcb >= 2 && lst.fc + lst.lcb <= table.length) {
      const end = lst.fc + lst.lcb;
      const n = Math.min(u16(table, lst.fc), 1024);
      const lstfs: { lsid: number; simple: boolean }[] = [];
      let p = lst.fc + 2;
      for (let i = 0; i < n && p + 28 <= end; i++, p += 28) lstfs.push({ lsid: u32(table, p), simple: (table[p + 26] & 1) !== 0 });
      // Các LVL nối tiếp sau mảng LSTF.
      for (const l of lstfs) {
        const nfcs: number[] = [];
        const levels = l.simple ? 1 : 9;
        for (let k = 0; k < levels && p + 28 <= end; k++) {
          const nfc = table[p + 4];
          const cbChpx = table[p + 24];
          const cbPapx = table[p + 25];
          p += 28 + cbPapx + cbChpx;
          if (p + 2 > end) break;
          const cch = u16(table, p);
          p += 2 + cch * 2;
          nfcs.push(nfc);
        }
        byLsid.set(l.lsid, nfcs);
      }
    }
    if (lfo.lcb >= 4 && lfo.fc + lfo.lcb <= table.length) {
      const n = Math.min(u32(table, lfo.fc), 4096);
      for (let i = 0, p = lfo.fc + 4; i < n && p + 16 <= lfo.fc + lfo.lcb; i++, p += 16) lfoLsid.push(u32(table, p));
    }
  } catch {
    /* bỏ */
  }
  return (ilfo, ilvl) => {
    const lsid = lfoLsid[ilfo - 1];
    if (lsid === undefined) return undefined;
    const nfcs = byLsid.get(lsid);
    if (!nfcs || !nfcs.length) return undefined;
    const nfc = nfcs[Math.min(ilvl, nfcs.length - 1)];
    // 23 = gạch đầu dòng, 255 = không đánh số.
    return nfc !== 23 && nfc !== 255;
  };
}

// ---------------- Ảnh nội dòng (PICF trong luồng Data) ----------------

export interface InlineImage {
  data: Uint8Array;
  ext: "png" | "jpg" | "bmp";
  widthPx: number;
  heightPx: number;
}

const BLIP_PNG = 0xf01e;
const BLIP_JPEG = 0xf01d;
const BLIP_JPEG_CMYK = 0xf02a;
const BLIP_DIB = 0xf01f;

/** Đọc ảnh tại vị trí fc trong luồng Data. null nếu không phải ảnh PNG/JPEG/DIB đọc được. */
export function readInlineImage(data: Uint8Array, fc: number, maxBytes: number): InlineImage | null {
  if (fc + 0x44 > data.length) return null;
  const lcb = u32(data, fc);
  const cbHeader = u16(data, fc + 4);
  if (cbHeader !== 0x44 || lcb < cbHeader || fc + lcb > data.length) return null;
  const mm = u16(data, fc + 6);
  const dxaGoal = i16(data, fc + 28);
  const dyaGoal = i16(data, fc + 30);
  const mx = u16(data, fc + 32) || 1000;
  const my = u16(data, fc + 34) || 1000;
  let p = fc + cbHeader;
  const end = fc + lcb;
  if (mm === 0x66) p += 1 + data[p];
  const size = { widthPx: Math.max(1, Math.round((dxaGoal * mx) / 1000 / 15)), heightPx: Math.max(1, Math.round((dyaGoal * my) / 1000 / 15)) };
  // Duyệt bản ghi OfficeArt: SpContainer (bỏ qua), FBSE → BLIP nhúng, hoặc BLIP trực tiếp.
  for (let guard = 0; p + 8 <= end && guard < 64; guard++) {
    const verInst = u16(data, p);
    const type = u16(data, p + 2);
    const len = u32(data, p + 4);
    const body = p + 8;
    if (body + len > end) return null;
    if (type === 0xf007) {
      // FBSE: 36 byte + tên, rồi BLIP.
      const cbName = data[body + 33];
      const blip = body + 36 + cbName;
      if (blip + 8 <= body + len) {
        const img = blipImage(data, blip, body + len, maxBytes);
        if (img) return { ...img, ...size };
      }
    } else if (type >= 0xf018 && type <= 0xf117) {
      const img = blipImage(data, p, end, maxBytes);
      if (img) return { ...img, ...size };
    }
    p = body + len;
    void verInst;
  }
  return null;
}

export type BlipImage = { data: Uint8Array; ext: "png" | "jpg" | "bmp" };

/** Bản ghi BLIP OfficeArt tại p → ảnh PNG/JPEG/BMP (DIB), hoặc null (EMF/WMF/PICT/TIFF hay hỏng). */
export function blipImage(data: Uint8Array, p: number, end: number, maxBytes: number): BlipImage | null {
  if (p + 8 > end) return null;
  const inst = u16(data, p) >> 4;
  const type = u16(data, p + 2);
  const len = u32(data, p + 4);
  const body = p + 8;
  if (body + len > end || len > maxBytes) return null;
  // Số UID: 2 nếu bit thấp của instance là 1 (PNG 0x6E1, JPEG 0x46B/0x6E3, DIB 0x7A9).
  const uids = inst & 1 ? 2 : 1;
  const start = body + 16 * uids + 1;
  if (start >= body + len) return null;
  const bytes = data.slice(start, body + len);
  if (type === BLIP_PNG && bytes[0] === 0x89 && bytes[1] === 0x50) return { data: bytes, ext: "png" };
  if ((type === BLIP_JPEG || type === BLIP_JPEG_CMYK) && bytes[0] === 0xff && bytes[1] === 0xd8) return { data: bytes, ext: "jpg" };
  if (type === BLIP_DIB && bytes.length > 40) {
    // DIB không có BITMAPFILEHEADER: thêm 14 byte để thành BMP.
    const hdrSize = u32(bytes, 0);
    let off: number;
    if (hdrSize === 12) {
      // BITMAPCOREHEADER: bảng màu 3 byte/màu.
      const bitCount = u16(bytes, 10);
      off = 14 + 12 + (bitCount <= 8 ? (1 << bitCount) * 3 : 0);
    } else {
      if (hdrSize < 40 || hdrSize > 124) return null;
      const bitCount = u16(bytes, 14);
      const compression = u32(bytes, 16);
      const clrUsed = u32(bytes, 32);
      if (clrUsed > 65536) return null;
      // BI_BITFIELDS (3) / BI_ALPHABITFIELDS (6) với tiêu đề 40 byte: 3 hoặc 4 mặt nạ màu nằm ngay sau tiêu đề.
      const masks = hdrSize === 40 && compression === 3 ? 12 : hdrSize === 40 && compression === 6 ? 16 : 0;
      // Bảng màu: ≤ 8 bit dùng clrUsed (0 = đủ 2^bit); > 8 bit vẫn có thể có bảng clrUsed màu.
      const palette = (bitCount <= 8 ? clrUsed || 1 << bitCount : clrUsed) * 4;
      off = 14 + hdrSize + masks + palette;
    }
    if (off >= 14 + bytes.length) return null;
    const bmp = new Uint8Array(14 + bytes.length);
    bmp[0] = 0x42;
    bmp[1] = 0x4d;
    new DataView(bmp.buffer).setUint32(2, bmp.length, true);
    new DataView(bmp.buffer).setUint32(10, off, true);
    bmp.set(bytes, 14);
    return { data: bmp, ext: "bmp" };
  }
  return null;
}
