/**
 * Định dạng trong Word 97–2003 ([MS-DOC]): SPRM (CHPX/PAPX), kiểu (STSH), danh sách (PlfLst/PlfLfo), ảnh nội dòng (PICF
 * trong luồng Data). Mọi phép đọc có kiểm biên; lỗi cấu trúc → bỏ qua phần định dạng đó (chữ vẫn được chuyển).
 */
import { inflateSync } from "node:zlib";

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
  pageBreakBefore?: boolean;
  /** Ranh giới cột (twip) từ sprmTDefTable — chỉ ở đoạn kết thúc hàng. */
  colEdges?: number[];
  /** Màu nền từng ô (RRGGBB) từ sprmTDefTableShd/Shd80 — chỉ ở đoạn kết thúc hàng. */
  cellShades?: (string | undefined)[];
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
      case 0x2407:
        p.pageBreakBefore = b[q] !== 0;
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
      case 0xd609: {
        // sprmTDefTableShd80: mảng SHD80 (2 byte: icoFore 5 bit, icoBack 5 bit, ipat 6 bit) cho ô 0…
        const n = Math.min(b[q] >> 1, 63);
        if (p.cellShades) break; // đã có bản 2000+ (màu đầy đủ)
        const out: (string | undefined)[] = [];
        for (let i = 0; i < n; i++) {
          const v = u16(b, q + 1 + i * 2);
          out.push(shadeColor(ICO[v & 0x1f] || undefined, ICO[(v >> 5) & 0x1f] || undefined, v >> 10));
        }
        p.cellShades = out;
        break;
      }
      case 0xd612:
      case 0xd616:
      case 0xd60c: {
        // sprmTDefTableShd / Shd2nd / Shd3rd: mảng SHD (cvFore 4, cvBack 4, ipat 2) cho ô 0–21 / 22–43 / 44–62.
        const first = op === 0xd612 ? 0 : op === 0xd616 ? 22 : 44;
        const n = Math.min(Math.floor(b[q] / 10), 22);
        const out = op === 0xd612 ? [] : [...(p.cellShades ?? [])];
        for (let i = 0; i < n; i++) {
          const k = q + 1 + i * 10;
          out[first + i] = shadeColor(colorRef(b, k), colorRef(b, k + 4), u16(b, k + 8));
        }
        p.cellShades = out;
        break;
      }
    }
  });
  return p;
}

/** COLORREF (r, g, b, fAuto) → RRGGBB; tự động (fAuto = 0xFF) → undefined. */
function colorRef(b: Uint8Array, q: number): string | undefined {
  if (b[q + 3] === 0xff) return undefined;
  return [b[q], b[q + 1], b[q + 2]].map((x) => x.toString(16).padStart(2, "0")).join("").toUpperCase();
}

/**
 * Tỉ lệ màu trước theo Ipat ([MS-DOC] 2.9.120): 2–13 sắc độ 5…90%, 35–62 các mức lẻ (bảng tra, không tuyến tính),
 * mẫu sọc/kẻ 14–19 (đậm) ≈ 33%, 20–25 (nhạt) ≈ 20% — xấp xỉ độ phủ khi nhìn từ xa.
 */
export function shadePct(ipat: number): number {
  if (ipat >= 2 && ipat <= 13) return [5, 10, 20, 25, 30, 40, 50, 60, 70, 75, 80, 90][ipat - 2];
  if (ipat >= 14 && ipat <= 19) return 33;
  if (ipat >= 20 && ipat <= 25) return 20;
  if (ipat >= 35 && ipat <= 62) return [2.5, 7.5, 12.5, 15, 17.5, 22.5, 27.5, 32.5, 35, 37.5, 42.5, 45, 47.5, 52.5, 55, 57.5, 62.5, 65, 67.5, 72.5, 77.5, 82.5, 85, 87.5, 92.5, 95, 97.5, 97][ipat - 35];
  return 0;
}

/** Màu nền hiển thị của SHD: ipat 0 = nền, 1 = màu trước (đặc), mẫu chấm/sọc → trộn theo tỉ lệ (xấp xỉ). */
function shadeColor(fore: string | undefined, back: string | undefined, ipat: number): string | undefined {
  if (ipat === 0xffff || ipat === 0) return back;
  if (ipat === 1) return fore ?? "000000";
  const pct = shadePct(ipat);
  if (!pct) return back;
  const f = fore ?? "000000";
  const bk = back ?? "FFFFFF";
  const mix = (i: number) => Math.round((parseInt(f.slice(i, i + 2), 16) * pct + parseInt(bk.slice(i, i + 2), 16) * (100 - pct)) / 100);
  return [0, 2, 4].map((i) => mix(i).toString(16).padStart(2, "0")).join("").toUpperCase();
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
export type ListFormat = "bullet" | "decimal" | "lowerLetter" | "upperLetter" | "lowerRoman" | "upperRoman";
/** nfc ([MS-DOC] MSONFC) → kiểu đánh số OOXML; kiểu lạ coi như số thập phân. */
const NFC: Record<number, ListFormat> = { 0: "decimal", 1: "upperRoman", 2: "lowerRoman", 3: "upperLetter", 4: "lowerLetter", 23: "bullet" };

export function readLists(table: Uint8Array, lst: { fc: number; lcb: number }, lfo: { fc: number; lcb: number }): (ilfo: number, ilvl: number) => ListFormat | null | undefined {
  const byLsid = new Map<number, number[]>();
  const lfoLsid: number[] = [];
  try {
    if (lst.lcb >= 2 && lst.fc + lst.lcb <= table.length) {
      const end = lst.fc + lst.lcb;
      const n = Math.min(u16(table, lst.fc), 1024);
      const lstfs: { lsid: number; simple: boolean }[] = [];
      let p = lst.fc + 2;
      for (let i = 0; i < n && p + 28 <= end; i++, p += 28) lstfs.push({ lsid: u32(table, p), simple: (table[p + 26] & 1) !== 0 });
      // Các LVL nối tiếp sau mảng LSTF — nằm SAU vùng lcbPlfLst (Word/LibreOffice không tính vào lcb), đọc tới hết luồng bảng.
      const lvlEnd = table.length;
      for (const l of lstfs) {
        const nfcs: number[] = [];
        const levels = l.simple ? 1 : 9;
        for (let k = 0; k < levels && p + 28 <= lvlEnd; k++) {
          const nfc = table[p + 4];
          const cbChpx = table[p + 24];
          const cbPapx = table[p + 25];
          p += 28 + cbPapx + cbChpx;
          if (p + 2 > lvlEnd) break;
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
    // 23 = gạch đầu dòng, 255 = không đánh số (null: đoạn không thuộc danh sách hiển thị, ví dụ đánh số đề mục "không").
    if (nfc === 255) return null;
    return NFC[nfc] ?? "decimal";
  };
}

// ---------------- Ảnh nội dòng (PICF trong luồng Data) ----------------

export interface InlineImage {
  data: Uint8Array;
  ext: BlipImage["ext"];
  widthPx: number;
  heightPx: number;
}

const BLIP_PNG = 0xf01e;
const BLIP_JPEG = 0xf01d;
const BLIP_JPEG_CMYK = 0xf02a;
const BLIP_DIB = 0xf01f;

/** Đọc ảnh tại vị trí fc trong luồng Data. null nếu không phải ảnh PNG/JPEG/DIB đọc được. */
export function readInlineImage(data: Uint8Array, fc: number, maxBytes: number, byPib?: (pib: number) => BlipImage | null, pibOfSpid?: (spid: number) => number | undefined, z?: InflateBudget): InlineImage | null {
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
    if (type === 0xf004 && byPib) {
      // OfficeArtInlineSpContainer: thuộc tính pib (0x104) trong FOPT/FOPT bậc ba → ảnh trong kho BStore (DggInfo).
      let q = body;
      for (let g = 0; q + 8 <= body + len && g < 32; g++) {
        const t = u16(data, q + 2);
        const l = u32(data, q + 4);
        if (q + 8 + l > body + len) break;
        if (t === 0xf00a && l >= 8 && pibOfSpid) {
          // Không có pib trong PICF (LibreOffice): hình cùng spid trong bản vẽ của tài liệu mang pib.
          const pib = pibOfSpid(u32(data, q + 8));
          const img = pib ? byPib(pib) : null;
          if (img) return { ...img, ...size };
        }
        if (t === 0xf00b || t === 0xf122) {
          const n = Math.min(u16(data, q) >> 4, Math.floor(l / 6));
          for (let i = 0; i < n; i++) {
            const k = q + 8 + i * 6;
            if ((u16(data, k) & 0x3fff) === 0x104) {
              const img = byPib(u32(data, k + 2));
              if (img) return { ...img, ...size };
            }
          }
        }
        q += 8 + l;
      }
    } else if (type === 0xf007) {
      // FBSE: 36 byte + tên, rồi BLIP.
      const cbName = data[body + 33];
      const blip = body + 36 + cbName;
      if (blip + 8 <= body + len) {
        const img = blipImage(data, blip, body + len, maxBytes, z);
        if (img) return { ...img, ...size };
      }
    } else if (type >= 0xf018 && type <= 0xf117) {
      const img = blipImage(data, p, end, maxBytes, z);
      if (img) return { ...img, ...size };
    }
    p = body + len;
    void verInst;
  }
  return null;
}

/**
 * Kho ảnh của tài liệu Word: OfficeArtContent (fcDggInfo trong luồng bảng) → BStoreContainer → FBSE; BLIP nhúng trong FBSE
 * hoặc nằm trong luồng WordDocument tại foDelay. Có ghi nhớ và ngân sách tổng.
 */
export function docBlipStore(table: Uint8Array, dgg: { fc: number; lcb: number }, wd: Uint8Array, budget: { left: number }, maxImage: number, z?: InflateBudget): { byPib: (pib: number) => BlipImage | null; pibOfSpid: (spid: number) => number | undefined } {
  const fbse: [number, number][] = [];
  const spidPib = new Map<number, number>();
  try {
    const end = Math.min(table.length, dgg.fc + dgg.lcb);
    if (dgg.lcb >= 8 && dgg.fc + 8 <= end && u16(table, dgg.fc + 2) === 0xf000) {
      const dEnd = Math.min(end, dgg.fc + 8 + u32(table, dgg.fc + 4));
      // Sau OfficeArtDggContainer: các OfficeArtWordDrawing (1 byte dgglbl + DgContainer) → spid → pib.
      let w = dEnd;
      let budgetRec = 100_000;
      const walk = (p: number, e: number, depth: number) => {
        let spid = -1;
        let pib = -1;
        while (p + 8 <= e && budgetRec-- > 0) {
          const vi = u16(table, p);
          const t = u16(table, p + 2);
          const l = u32(table, p + 4);
          if (p + 8 + l > e) return;
          if ((vi & 0xf) === 0xf && depth < 16) walk(p + 8, p + 8 + l, depth + 1);
          else if (t === 0xf00a && l >= 8) spid = u32(table, p + 8);
          else if (t === 0xf00b || t === 0xf122) {
            const n = Math.min(vi >> 4, Math.floor(l / 6));
            for (let i = 0; i < n; i++) if ((u16(table, p + 8 + i * 6) & 0x3fff) === 0x104) pib = u32(table, p + 8 + i * 6 + 2);
          }
          p += 8 + l;
        }
        if (spid >= 0 && pib > 0 && spidPib.size < 100_000) spidPib.set(spid, pib);
      };
      for (let g = 0; w + 9 <= end && g < 2; g++) {
        if (u16(table, w + 3) !== 0xf002) break;
        const l = u32(table, w + 5);
        walk(w + 9, Math.min(end, w + 9 + l), 0);
        w += 9 + l;
      }
      let p = dgg.fc + 8;
      for (let g = 0; p + 8 <= dEnd && g < 64; g++) {
        const t = u16(table, p + 2);
        const l = u32(table, p + 4);
        if (p + 8 + l > dEnd) break;
        if (t === 0xf001) {
          let q = p + 8;
          while (q + 8 <= p + 8 + l && fbse.length < 10_000) {
            const lt = u32(table, q + 4);
            if (q + 8 + lt > p + 8 + l) break;
            fbse.push(u16(table, q + 2) === 0xf007 ? [q + 8, lt] : [-1, 0]);
            q += 8 + lt;
          }
        }
        p += 8 + l;
      }
    }
  } catch {
    fbse.length = 0;
  }
  const memo = new Map<number, BlipImage | null>();
  // Ghi nhớ theo vị trí BLIP (nhiều FBSE có thể trỏ cùng một BLIP): giải nén và trừ ngân sách một lần.
  const byOff = new Map<string, BlipImage | null>();
  const byPib = (pib: number) => {
    if (memo.has(pib)) return memo.get(pib)!;
    let img: BlipImage | null = null;
    const e = fbse[pib - 1];
    if (e && e[0] >= 0 && e[1] >= 36) {
      const [b, len] = e;
      const cbName = table[b + 33];
      const embedded = b + 36 + cbName;
      const key = embedded + 8 <= b + len ? `t${embedded}` : `w${u32(table, b + 28)}`;
      if (byOff.has(key)) img = byOff.get(key)!;
      else {
        if (embedded + 8 <= b + len) img = blipImage(table, embedded, b + len, maxImage, z);
        else {
          const fo = u32(table, b + 28);
          if (fo + 8 <= wd.length) img = blipImage(wd, fo, Math.min(wd.length, fo + 8 + u32(wd, fo + 4)), maxImage, z);
        }
        if (img && img.data.length > budget.left) img = null;
        if (img) budget.left -= img.data.length;
        byOff.set(key, img);
      }
    }
    memo.set(pib, img);
    return img;
  };
  return { byPib, pibOfSpid: (spid) => spidPib.get(spid) };
}

export type BlipImage = { data: Uint8Array; ext: "png" | "jpg" | "bmp" | "emf" | "wmf" };

/** Ngân sách giải nén (byte) cho cả tệp: mỗi lần inflate trừ phần đã giải (cả khi thất bại) — chặn N mục trỏ cùng một BLIP nén. */
export type InflateBudget = { left: number };
export const INFLATE_BUDGET = 256 * 1024 * 1024;

const BLIP_EMF = 0xf01a;
const BLIP_WMF = 0xf01b;

/**
 * BLIP siêu tệp (EMF/WMF): sau UID là OfficeArtMetafileHeader 34 byte (cbSize, rcBounds, ptSize, cbSave, compression, filter);
 * compression 0 = DEFLATE (zlib), 0xFE = không nén. Giải nén có trần dung lượng. WMF được thêm tiêu đề "placeable".
 */
function metafileImage(data: Uint8Array, start: number, end: number, type: number, maxBytes: number, z?: InflateBudget): BlipImage | null {
  if (start + 34 > end) return null;
  const cbSize = u32(data, start);
  const cbSave = u32(data, start + 28);
  const compression = data[start + 32];
  const body = data.subarray(start + 34, Math.min(end, start + 34 + cbSave));
  if (!body.length || cbSize > maxBytes || cbSize < 18) return null;
  let raw: Uint8Array;
  if (compression === 0) {
    const cap = Math.min(maxBytes, cbSize + 1024, z ? z.left : Infinity);
    if (cap < cbSize) return null;
    try {
      raw = new Uint8Array(inflateSync(body, { maxOutputLength: cap }));
    } catch {
      if (z) z.left -= cap;
      return null;
    }
    if (z) z.left -= raw.length;
  } else if (compression === 0xfe) raw = data.slice(start + 34, Math.min(end, start + 34 + cbSave));
  else return null;
  if (type === BLIP_EMF) {
    // EMR_HEADER: kiểu 1, chữ ký " EMF" tại byte 40.
    if (raw.length < 88 || u32(raw, 0) !== 1 || u32(raw, 40) !== 0x464d4520) return null;
    return { data: raw, ext: "emf" };
  }
  // WMF: tiêu đề META_HEADER (kiểu 1 hoặc 2, cỡ tiêu đề 9 từ). Thêm tiêu đề placeable 22 byte nếu thiếu.
  if (raw.length >= 22 && u32(raw, 0) === 0x9ac6cdd7) return { data: raw, ext: "wmf" };
  if (raw.length < 18 || (u16(raw, 0) !== 1 && u16(raw, 0) !== 2) || u16(raw, 2) !== 9) return null;
  const l = i16(data, start + 4);
  const t = i16(data, start + 8);
  const r = i16(data, start + 12);
  const bt = i16(data, start + 16);
  const ptW = u32(data, start + 20); // EMU
  const w = r - l;
  let inch = w > 0 && ptW > 0 ? Math.round((w * 914400) / ptW) : 1440;
  if (!(inch > 0 && inch < 65536)) inch = 1440;
  const ph = new Uint8Array(22 + raw.length);
  const dv = new DataView(ph.buffer);
  dv.setUint32(0, 0x9ac6cdd7, true);
  dv.setInt16(6, l, true);
  dv.setInt16(8, t, true);
  dv.setInt16(10, r > l ? r : l + 1000, true);
  dv.setInt16(12, bt > t ? bt : t + 1000, true);
  dv.setUint16(14, inch, true);
  let sum = 0;
  for (let i = 0; i < 10; i++) sum ^= dv.getUint16(i * 2, true);
  dv.setUint16(20, sum, true);
  ph.set(raw, 22);
  return { data: ph, ext: "wmf" };
}

/** Bản ghi BLIP OfficeArt tại p → ảnh PNG/JPEG/BMP (DIB)/EMF/WMF, hoặc null (PICT/TIFF hay hỏng). */
export function blipImage(data: Uint8Array, p: number, end: number, maxBytes: number, z?: InflateBudget): BlipImage | null {
  if (p + 8 > end) return null;
  const inst = u16(data, p) >> 4;
  const type = u16(data, p + 2);
  const len = u32(data, p + 4);
  const body = p + 8;
  if (body + len > end || len > maxBytes) return null;
  // Số UID: 2 nếu bit thấp của instance là 1 (PNG 0x6E1, JPEG 0x46B/0x6E3, DIB 0x7A9).
  const uids = inst & 1 ? 2 : 1;
  // EMF 0x3D4/0x3D5, WMF 0x216/0x217: không có byte tag sau UID.
  if (type === BLIP_EMF || type === BLIP_WMF) return metafileImage(data, body + 16 * uids, body + len, type, maxBytes, z);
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
