/**
 * PowerPoint 97–2003: hình vẽ trên slide ([MS-PPT] 2.5, [MS-ODRAW]) — vị trí/kích thước (ClientAnchor, ChildAnchor qua
 * nhóm), chữ có định dạng (StyleTextPropAtom: TextPFRun/TextCFRun, kiểu mặc định TxMasterStyleAtom), tô màu đơn sắc,
 * ảnh (BLIP trong luồng Pictures, gồm EMF/WMF — cũng là ảnh xem trước của biểu đồ/đối tượng OLE), màu nền slide, xoay/lật,
 * lề chữ, hình dựng sẵn (ánh xạ loại hình MSOSPT → prstGeom), đường thẳng, bảng (nhóm có tableProperties 0x3A0 → a:tbl).
 * Mọi phép đọc có kiểm biên; phần nào hỏng thì bỏ phần đó.
 */
import { blipImage, type BlipImage, type InflateBudget } from "./docfmt";
import { children, firstChild, header, type Rec } from "./pptrec";

const MU = 576; // đơn vị master / inch

export interface PptRun {
  text: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  sizePt?: number;
  color?: string;
  font?: string;
}
export interface PptPara {
  level: number;
  bullet: boolean;
  align?: "left" | "center" | "right" | "justify";
  runs: PptRun[];
}
export interface PptShape {
  /** inch */
  x: number;
  y: number;
  w: number;
  h: number;
  kind: "title" | "body" | "text" | "image" | "shape" | "table";
  /** Tên prstGeom OOXML. */
  geom?: string;
  fill?: string;
  line?: string;
  lineWidth?: number;
  valign?: "top" | "middle" | "bottom";
  paragraphs?: PptPara[];
  image?: BlipImage;
  rotate?: number;
  flipH?: boolean;
  flipV?: boolean;
  /** Lề chữ (pt): trái, phải, dưới, trên. */
  margin?: [number, number, number, number];
  /** Đường viền hình tự do (geom "custGeom"), tọa độ chuẩn hóa 0–1 theo khung hình. */
  path?: PathPt[];
  table?: { colW: number[]; rowH: number[]; rows: { paragraphs: PptPara[]; fill?: string; colspan?: number; rowspan?: number; valign?: "top" | "middle" | "bottom" }[][]; border?: string };
}

/** Thuộc tính đoạn/ký tự (đã gộp theo kiểu master). */
interface PF {
  bullet?: boolean;
  align?: number;
}
interface CF {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  font?: number;
  size?: number;
  /** ColorIndexStruct thô: 0xFE000000 | rgb hoặc chỉ số bảng màu (0–7). */
  color?: number;
}

const u16 = (dv: DataView, p: number) => dv.getUint16(p, true);
const u32 = (dv: DataView, p: number) => dv.getUint32(p, true);

/** TextPFException ([MS-PPT] 2.9.20). Trả vị trí sau bản ghi, hoặc -1 nếu vượt biên. */
function readPF(dv: DataView, p: number, end: number, out: PF): number {
  if (p + 4 > end) return -1;
  const m = u32(dv, p);
  p += 4;
  const take = (n: number) => {
    const q = p;
    p += n;
    return p <= end ? q : -1;
  };
  if (m & 0x0f) {
    const q = take(2);
    if (q < 0) return -1;
    if (m & 0x01) out.bullet = !!(u16(dv, q) & 1);
  }
  if (m & 0x80 && take(2) < 0) return -1; // bulletChar
  if (m & 0x10 && take(2) < 0) return -1; // bulletFontRef
  if (m & 0x40 && take(2) < 0) return -1; // bulletSize
  if (m & 0x20 && take(4) < 0) return -1; // bulletColor
  if (m & 0x800) {
    const q = take(2);
    if (q < 0) return -1;
    out.align = u16(dv, q);
  }
  for (const bit of [0x1000, 0x2000, 0x4000, 0x100, 0x400, 0x8000]) if (m & bit && take(2) < 0) return -1;
  if (m & 0x100000) {
    const q = take(2);
    if (q < 0) return -1;
    const n = u16(dv, q);
    if (n > 1000 || take(4 * n) < 0) return -1;
  }
  if (m & 0x10000 && take(2) < 0) return -1; // fontAlign
  if (m & 0xe0000 && take(2) < 0) return -1; // wrapFlags
  if (m & 0x200000 && take(2) < 0) return -1; // textDirection
  return p;
}

/** TextCFException ([MS-PPT] 2.9.6). */
function readCF(dv: DataView, p: number, end: number, out: CF): number {
  if (p + 4 > end) return -1;
  const m = u32(dv, p);
  p += 4;
  const take = (n: number) => {
    const q = p;
    p += n;
    return p <= end ? q : -1;
  };
  if (m & 0xffff) {
    const q = take(2);
    if (q < 0) return -1;
    const s = u16(dv, q);
    if (m & 0x1) out.bold = !!(s & 0x1);
    if (m & 0x2) out.italic = !!(s & 0x2);
    if (m & 0x4) out.underline = !!(s & 0x4);
  }
  if (m & 0x10000) {
    const q = take(2);
    if (q < 0) return -1;
    out.font = u16(dv, q);
  }
  for (const bit of [0x200000, 0x400000, 0x800000]) if (m & bit && take(2) < 0) return -1;
  if (m & 0x20000) {
    const q = take(2);
    if (q < 0) return -1;
    const s = u16(dv, q);
    if (s >= 1 && s <= 4000) out.size = s;
  }
  if (m & 0x40000) {
    const q = take(4);
    if (q < 0) return -1;
    out.color = u32(dv, q);
  }
  if (m & 0x80000 && take(2) < 0) return -1; // position
  if (m & 0x100000 && take(4) < 0) return -1; // pp10ext
  for (const bit of [0x1000000, 0x2000000]) if (m & bit && take(2) < 0) return -1;
  if (m & 0x4000000 && take(4) < 0) return -1; // pp11ext
  return p;
}

/** Kiểu mặc định theo loại chữ và cấp (TxMasterStyleAtom trong DocumentContainer.Environment). */
export type MasterStyles = Map<number, { pf: PF; cf: CF }[]>;

export function readMasterStyles(dv: DataView, env: Rec): MasterStyles {
  const out: MasterStyles = new Map();
  for (const r of children(dv, env)) {
    if (r.type !== 0x0fa3 || r.inst > 8) continue;
    const end = r.start + r.len;
    let p = r.start;
    if (p + 2 > end) continue;
    const n = Math.min(u16(dv, p), 5);
    p += 2;
    const levels: { pf: PF; cf: CF }[] = [];
    for (let i = 0; i < n; i++) {
      if (r.inst >= 5) p += 2; // level
      const pf: PF = {};
      const cf: CF = {};
      p = readPF(dv, p, end, pf);
      if (p < 0) break;
      p = readCF(dv, p, end, cf);
      if (p < 0) break;
      // Cấp sau kế thừa cấp trước.
      const prev = levels[i - 1];
      levels.push(prev ? { pf: { ...prev.pf, ...pf }, cf: { ...prev.cf, ...cf } } : { pf, cf });
    }
    if (levels.length) out.set(r.inst, levels);
  }
  return out;
}

/** Chữ một khung (TextHeaderAtom + chữ + StyleTextPropAtom) → đoạn có định dạng. */
export interface TextSrc {
  kind: number;
  text: string;
  style?: Rec;
}

export interface DrawCtx {
  dv: DataView;
  fonts: string[];
  master: MasterStyles;
  scheme: string[];
  pictures: (pib: number) => BlipImage | null;
}

const ALIGN = ["left", "center", "right", "justify"] as const;
const DEFAULT_SCHEME = ["FFFFFF", "000000", "808080", "000000", "BBE0E3", "333399", "009999", "99CC00"];
const hex = (r: number, g: number, b: number) => [r, g, b].map((x) => x.toString(16).padStart(2, "0")).join("").toUpperCase();

function colorOf(raw: number | undefined, scheme: string[]): string | undefined {
  if (raw === undefined) return undefined;
  const idx = raw >>> 24;
  if (idx === 0xfe) return hex(raw & 0xff, (raw >> 8) & 0xff, (raw >> 16) & 0xff);
  if (idx < 8) return scheme[idx] ?? DEFAULT_SCHEME[idx];
  return undefined;
}

/** Loại chữ → kiểu master (0 tiêu đề, 1 nội dung, 4 khác). */
const masterOf = (kind: number) => (kind === 0 || kind === 6 ? 0 : kind === 1 || kind === 5 || kind === 7 || kind === 8 ? 1 : kind === 2 ? 2 : 4);

export function formatText(ctx: DrawCtx, src: TextSrc): PptPara[] {
  const { dv } = ctx;
  const text = src.text;
  const n = text.length + 1;
  const pRuns: { len: number; level: number; pf: PF }[] = [];
  const cRuns: { len: number; cf: CF }[] = [];
  if (src.style) {
    const end = src.style.start + src.style.len;
    let p = src.style.start;
    let covered = 0;
    while (covered < n && p + 6 <= end && pRuns.length < 10_000) {
      const len = u32(dv, p);
      const level = Math.min(u16(dv, p + 4), 8);
      const pf: PF = {};
      p = readPF(dv, p + 6, end, pf);
      if (p < 0 || len === 0) break;
      pRuns.push({ len, level, pf });
      covered += len;
    }
    covered = 0;
    while (p >= 0 && covered < n && p + 4 <= end && cRuns.length < 10_000) {
      const len = u32(dv, p);
      const cf: CF = {};
      p = readCF(dv, p + 4, end, cf);
      if (p < 0 || len === 0) break;
      cRuns.push({ len, cf });
      covered += len;
    }
  }
  const styles = ctx.master.get(masterOf(src.kind)) ?? [];
  const paras: PptPara[] = [];
  let pi = 0;
  let pLeft = pRuns[0]?.len ?? Infinity;
  let ci = 0;
  let cLeft = cRuns[0]?.len ?? Infinity;
  let cur: PptPara | null = null;
  let curRun: PptRun | null = null;
  let curKey = "";
  // Thuộc tính run chỉ tính lại khi đổi run ký tự hoặc cấp đoạn (không tính cho từng ký tự).
  let propCi = -1;
  let propLevel = -1;
  let props: Omit<PptRun, "text"> = {};
  let propKey = "";
  const startPara = () => {
    const pr = pRuns[pi];
    const level = pr?.level ?? 0;
    const ms = styles[Math.min(level, styles.length - 1)];
    const pf = { ...ms?.pf, ...pr?.pf };
    cur = { level, bullet: !!pf.bullet && src.kind !== 0 && src.kind !== 6, runs: [] };
    if (pf.align !== undefined && pf.align < 4) cur.align = ALIGN[pf.align];
    paras.push(cur);
    curRun = null;
    curKey = "";
  };
  for (let i = 0; i < text.length; i++) {
    if (!cur) startPara();
    const ch = text[i];
    const para = cur as unknown as PptPara;
    if (ch === "\r") {
      cur = null;
    } else {
      if (ci !== propCi || para.level !== propLevel) {
        propCi = ci;
        propLevel = para.level;
        const ms = styles[Math.min(para.level, styles.length - 1)];
        const cf = { ...ms?.cf, ...cRuns[ci]?.cf };
        const run: Omit<PptRun, "text"> = {};
        if (cf.bold) run.bold = true;
        if (cf.italic) run.italic = true;
        if (cf.underline) run.underline = true;
        if (cf.size) run.sizePt = cf.size;
        const color = colorOf(cf.color, ctx.scheme);
        if (color) run.color = color;
        const font = cf.font !== undefined ? ctx.fonts[cf.font] : undefined;
        if (font) run.font = font;
        props = run;
        propKey = JSON.stringify(run);
      }
      const c = ch === "\u000b" ? "\n" : ch;
      if (curRun && propKey === curKey) (curRun as PptRun).text += c;
      else {
        const r: PptRun = { text: c, ...props };
        curRun = r;
        curKey = propKey;
        para.runs.push(r);
      }
    }
    if (--pLeft <= 0 && pi < pRuns.length - 1) pLeft = pRuns[++pi].len;
    if (--cLeft <= 0 && ci < cRuns.length - 1) cLeft = cRuns[++ci].len;
  }
  if (!cur && !paras.length) startPara();
  for (const p of paras) for (const r of p.runs) r.text = r.text.replace(/[\u0000-\u0008\u000c\u000e-\u001f]/g, "");
  return paras;
}

// ---------------- Hình vẽ ----------------

interface FOPT {
  pib?: number;
  fillType?: number;
  fillColor?: number;
  filled?: boolean;
  lineColor?: number;
  lined?: boolean;
  lineWidth?: number;
  anchor?: number;
  /** Độ xoay (độ). */
  rotation?: number;
  /** Lề chữ EMU: trái, trên, phải, dưới. */
  inset?: [number?, number?, number?, number?];
  /** Nhóm là bảng (tableProperties 0x39F / tableRowProperties 0x3A0). */
  table?: boolean;
  /** Chiều cao hàng bảng (đơn vị master) từ tableRowProperties. */
  rowHeights?: number[];
  /** Hình tự do: khung tọa độ (geoLeft/Top/Right/Bottom), đỉnh (pVertices) và lệnh đoạn (pSegmentInfo) thô. */
  geo?: [number, number, number, number];
  vertices?: Uint8Array;
  segments?: Uint8Array;
}

function readFopt(dv: DataView, r: Rec, o: FOPT = {}): FOPT {
  const n = Math.min(r.inst, Math.floor(r.len / 6));
  // Dữ liệu phức (fComplex) nối tiếp sau mảng thuộc tính, theo thứ tự thuộc tính.
  let cx = r.start + n * 6;
  const end = r.start + r.len;
  for (let i = 0; i < n; i++) {
    const q = r.start + i * 6;
    const raw = u16(dv, q);
    const id = raw & 0x3fff;
    const v = u32(dv, q + 2);
    if (raw & 0x8000) {
      const take = cx + v <= end && v <= 65536 ? new Uint8Array(dv.buffer, dv.byteOffset + cx, v) : undefined;
      if (id === 0x3a0) {
        o.table = true;
        // IMsoArray int32: chiều cao từng hàng.
        if (take && take.length >= 6) {
          const td = new DataView(take.buffer, take.byteOffset, take.byteLength);
          const nh = td.getUint16(0, true);
          if (nh <= 300 && 6 + nh * 4 <= take.length) o.rowHeights = Array.from({ length: nh }, (_, k) => td.getInt32(6 + k * 4, true));
        }
      } else if (id === 0x145 && take) o.vertices = take;
      else if (id === 0x146 && take) o.segments = take;
      if (cx + v > end) cx = end;
      else cx += v;
      continue;
    }
    if (id >= 0x140 && id <= 0x143) (o.geo ??= [0, 0, 21600, 21600])[id - 0x140] = v | 0;
    if (id === 0x104) o.pib = v;
    else if (id === 0x180) o.fillType = v;
    else if (id === 0x181) o.fillColor = v;
    else if (id === 0x1bf && v & 0x100000) o.filled = !!(v & 0x10);
    else if (id === 0x1c0) o.lineColor = v;
    else if (id === 0x87) o.anchor = v;
    else if (id === 0x0004) o.rotation = (v | 0) / 65536;
    else if (id >= 0x81 && id <= 0x84) (o.inset ??= [])[id - 0x81] = v;
    else if (id === 0x1cb) o.lineWidth = v;
    else if ((id === 0x39f && v & 1) || id === 0x3a0) o.table = true;
    else if (id === 0x1ff && v & 0x80000) o.lined = !!(v & 0x8);
  }
  return o;
}

/** OfficeArtCOLORREF → RRGGBB (theo bảng màu slide nếu là chỉ số). */
function artColor(v: number | undefined, scheme: string[]): string | undefined {
  if (v === undefined) return undefined;
  const flags = v >>> 24;
  if (flags & 0x10) return undefined; // màu hệ thống
  if (flags & 0x08) return scheme[v & 0xff] ?? DEFAULT_SCHEME[(v & 0xff) % 8];
  return hex(v & 0xff, (v >> 8) & 0xff, (v >> 16) & 0xff);
}

type Rect = { l: number; t: number; r: number; b: number };
type Xf = (x: Rect) => Rect;

function readRect(dv: DataView, r: Rec, order: "tlrb" | "ltrb"): Rect | null {
  if (r.len >= 16) {
    const a = [0, 4, 8, 12].map((k) => dv.getInt32(r.start + k, true));
    return order === "tlrb" ? { t: a[0], l: a[1], r: a[2], b: a[3] } : { l: a[0], t: a[1], r: a[2], b: a[3] };
  }
  if (r.len >= 8) {
    const a = [0, 2, 4, 6].map((k) => dv.getInt16(r.start + k, true));
    return order === "tlrb" ? { t: a[0], l: a[1], r: a[2], b: a[3] } : { l: a[0], t: a[1], r: a[2], b: a[3] };
  }
  return null;
}

export interface SlideDrawing {
  shapes: PptShape[];
  background?: string;
  /** Tổng số ký tự chữ (cho ngân sách). */
  chars: number;
  /** Số ảnh không chuyển được (EMF/WMF/PICT…). */
  skippedImages: number;
  /** Dừng vì hết ngân sách ký tự. */
  truncated?: boolean;
}

/** anchorText 0–9 → căn dọc. */
const VALIGN = ["top", "middle", "bottom", "top", "middle", "bottom", "top", "bottom", "top", "bottom"] as const;
/** Loại hình MSOSPT ([MS-ODRAW] 2.4.24) → prstGeom OOXML (những loại có tương ứng trực tiếp). */
const GEOM: Record<number, string> = {
  1: "rect", 2: "roundRect", 3: "ellipse", 4: "diamond", 5: "triangle", 6: "rtTriangle", 7: "parallelogram", 8: "trapezoid", 9: "hexagon", 10: "octagon",
  11: "plus", 12: "star5", 13: "rightArrow", 15: "homePlate", 16: "cube", 17: "wedgeRoundRectCallout", 19: "arc", 21: "plaque", 22: "can", 23: "donut",
  55: "chevron", 56: "pentagon", 57: "noSmoking", 58: "star8", 59: "star16", 60: "star32", 61: "wedgeRectCallout", 62: "wedgeRoundRectCallout", 63: "wedgeEllipseCallout",
  64: "wave", 65: "foldedCorner", 66: "leftArrow", 67: "downArrow", 68: "upArrow", 69: "leftRightArrow", 70: "upDownArrow", 71: "irregularSeal1", 72: "irregularSeal2",
  73: "lightningBolt", 74: "heart", 76: "quadArrow", 84: "bevel", 85: "leftBracket", 86: "rightBracket", 87: "leftBrace", 88: "rightBrace", 92: "star24",
  93: "stripedRightArrow", 94: "notchedRightArrow", 95: "blockArc", 96: "smileyFace", 106: "cloudCallout", 107: "ellipseRibbon", 108: "ellipseRibbon2",
  109: "flowChartProcess", 110: "flowChartDecision", 111: "flowChartInputOutput", 112: "flowChartPredefinedProcess", 113: "flowChartInternalStorage", 114: "flowChartDocument",
  115: "flowChartMultidocument", 116: "flowChartTerminator", 117: "flowChartPreparation", 118: "flowChartManualInput", 119: "flowChartManualOperation", 120: "flowChartConnector",
  121: "flowChartPunchedCard", 122: "flowChartPunchedTape", 123: "flowChartSummingJunction", 124: "flowChartOr", 125: "flowChartCollate", 126: "flowChartSort", 127: "flowChartExtract",
  128: "flowChartMerge", 130: "flowChartOnlineStorage", 131: "flowChartMagneticTape", 132: "flowChartMagneticDisk", 133: "flowChartMagneticDrum", 134: "flowChartDisplay", 135: "flowChartDelay",
  176: "flowChartAlternateProcess", 177: "flowChartOffpageConnector", 183: "sun", 184: "moon", 185: "bracketPair", 186: "bracePair", 187: "star4", 188: "doubleWave", 202: "rect",
};
/** Đường thẳng và đường nối thẳng. */
const LINE_TYPES = new Set([20, 32]);

export interface DrawOpts {
  /** Bỏ chỗ dành sẵn (khi đọc slide cái: chỉ lấy hình trang trí). */
  skipPlaceholders?: boolean;
}

/**
 * Đọc PPDrawing của một slide. `slwt` = chữ của slide trong SlideListWithText (đánh số cho OutlineTextRefAtom).
 * Giới hạn: 2000 hình / slide, nhóm lồng 16 tầng.
 */
export function readDrawing(ctx: DrawCtx, slide: Rec, slwt: TextSrc[], charBudget = Infinity, opts: DrawOpts = {}): SlideDrawing {
  const { dv } = ctx;
  const out: SlideDrawing = { shapes: [], chars: 0, skippedImages: 0 };
  /** Một nguồn chữ (mục SLWT hoặc bản ghi chữ) chỉ định dạng một lần dù nhiều hình trỏ tới. */
  const formatted = new Map<TextSrc | number, PptPara[]>();
  const ppd = firstChild(dv, slide, 0x040c);
  if (!ppd) return out;
  const dg = firstChild(dv, ppd, 0xf002);
  if (!dg) return out;
  const MAX_SHAPES = 2000;
  const shapeOf = (sp: Rec, xf: Xf, group?: { set: (anchor: Rect, coord: Rect, fopt: FOPT, flags: number) => void }) => {
    let flags = 0;
    let type = 0;
    let anchor: Rect | null = null;
    let child = false;
    let fopt: FOPT = {};
    let coord: Rect | null = null;
    let textbox: Rec | undefined;
    let placeholder = -1;
    for (const c of children(dv, sp)) {
      if (c.type === 0xf00a && c.len >= 8) {
        type = c.inst;
        flags = u32(dv, c.start + 4);
      } else if (c.type === 0xf00b || c.type === 0xf122) fopt = readFopt(dv, c, fopt);
      else if (c.type === 0xf010) anchor = readRect(dv, c, "tlrb");
      else if (c.type === 0xf00f) {
        anchor = readRect(dv, c, "ltrb");
        child = true;
      } else if (c.type === 0xf009) coord = readRect(dv, c, "ltrb");
      else if (c.type === 0xf00d) textbox = c;
      else if (c.type === 0xf011) {
        const ph = firstChild(dv, c, 0x0bc3);
        if (ph && ph.len >= 5) placeholder = dv.getUint8(ph.start + 4);
      }
    }
    if (flags & 0x8) return; // đã xóa
    if (flags & 0x1) {
      // Hình nhóm: thiết lập phép biến đổi tọa độ con → slide.
      if (group && anchor && coord) group.set(child ? xf(anchor) : anchor, coord, fopt, flags);
      return;
    }
    if (flags & 0x400 || !anchor) return;
    if (opts.skipPlaceholders && placeholder > 0) return;
    const a = child ? xf(anchor) : anchor;
    const box = { x: a.l / MU, y: a.t / MU, w: Math.max(0, a.r - a.l) / MU, h: Math.max(0, a.b - a.t) / MU };
    const isLine = LINE_TYPES.has(type);
    if (![box.x, box.y, box.w, box.h].every(Number.isFinite) || box.w < 0 || box.h < 0 || (!isLine && (box.w <= 0 || box.h <= 0)) || (isLine && box.w + box.h <= 0)) return;
    if (out.shapes.length >= MAX_SHAPES) return;
    // Xoay/lật: góc 45–135° và 225–315° lưu khung đã xoay → đổi rộng/cao quanh tâm.
    let rot = fopt.rotation !== undefined && Number.isFinite(fopt.rotation) ? ((fopt.rotation % 360) + 360) % 360 : 0;
    if (rot && ((rot >= 45 && rot < 135) || (rot >= 225 && rot < 315))) {
      const cx = box.x + box.w / 2;
      const cy = box.y + box.h / 2;
      [box.w, box.h] = [box.h, box.w];
      box.x = cx - box.w / 2;
      box.y = cy - box.h / 2;
    }
    rot = Math.round(rot * 100) / 100;
    const xform = { ...(rot ? { rotate: rot } : {}), ...(flags & 0x40 ? { flipH: true } : {}), ...(flags & 0x80 ? { flipV: true } : {}) };
    // Ảnh (kể cả ảnh xem trước của biểu đồ/đối tượng OLE nhúng).
    if (fopt.pib && (type === 75 || !textbox)) {
      const img = ctx.pictures(fopt.pib);
      if (img) out.shapes.push({ ...box, kind: "image", image: img, ...xform });
      else out.skippedImages++;
      return;
    }
    const lineW = fopt.lineWidth !== undefined && fopt.lineWidth > 0 && fopt.lineWidth < 12700 * 100 ? Math.round((fopt.lineWidth / 12700) * 100) / 100 : undefined;
    if (isLine) {
      if (fopt.lined === false) return;
      out.shapes.push({ ...box, kind: "shape", geom: "line", line: artColor(fopt.lineColor, ctx.scheme) ?? "000000", ...(lineW ? { lineWidth: lineW } : {}), ...xform });
      return;
    }
    // Chữ.
    let paragraphs: PptPara[] | undefined;
    let kind: PptShape["kind"] = "text";
    if (textbox) {
      let src: TextSrc | undefined;
      let srcKey: number | undefined;
      let tkind = 4;
      for (const c of children(dv, textbox)) {
        if (c.type === 0x0f9f && c.len >= 4) tkind = u32(dv, c.start);
        else if (c.type === 0x0f9e && c.len >= 4) {
          src = slwt[u32(dv, c.start)];
          srcKey = undefined;
        }
        else if (c.type === 0x0fa0 || c.type === 0x0fa8) {
          src = { kind: tkind, text: textOfRec(dv, c) };
          srcKey = c.start;
        } else if (c.type === 0x0fa1 && src && !src.style) src.style = c;
      }
      if (src && src.text.length) {
        // Ngân sách ký tự (chống khuếch đại: nhiều hình cùng trỏ một đoạn chữ dài) — vượt thì dừng đọc slide.
        if (out.chars + src.text.length > charBudget) {
          out.truncated = true;
          return;
        }
        out.chars += src.text.length;
        const key = srcKey ?? src;
        paragraphs = formatted.get(key);
        if (!paragraphs) {
          paragraphs = formatText(ctx, src);
          formatted.set(key, paragraphs);
        }
        kind = src.kind === 0 || src.kind === 6 ? "title" : src.kind === 4 ? "text" : "body";
      }
    }
    const fill = (fopt.filled ?? fopt.fillColor !== undefined) && (fopt.fillType ?? 0) === 0 ? (artColor(fopt.fillColor, ctx.scheme) ?? (fopt.filled ? "FFFFFF" : undefined)) : undefined;
    const line = (fopt.lined ?? fopt.lineColor !== undefined) && fopt.lined !== false ? (artColor(fopt.lineColor, ctx.scheme) ?? (fopt.lined ? "000000" : undefined)) : undefined;
    // Hình khác (hình tự do, đường nối cong…) có tô màu rõ ràng: xấp xỉ bằng hình chữ nhật; đường nối thì bỏ.
    // Hình tự do / hình tùy biến (LibreOffice lưu mọi hình dựng sẵn dạng đỉnh + lệnh đoạn) → custGeom; đọc không được thì xấp xỉ chữ nhật.
    const path = !GEOM[type] && fopt.vertices && fopt.segments ? freeformPath(fopt) : null;
    const geom = path ? "custGeom" : (GEOM[type] ?? (fopt.filled === true && !(type >= 32 && type <= 40) && !(flags & 0x100) ? "rect" : undefined));
    const hasText = !!paragraphs?.some((p) => p.runs.some((r) => r.text.trim()));
    if (!hasText && !(geom && (fill || line))) return;
    // Lề chữ: mặc định 0.1" trái/phải, 0.05" trên/dưới (EMU → pt).
    const ins = fopt.inset;
    const pt = (v: number | undefined, d: number) => (v !== undefined && v >= 0 && v < 914400 * 20 ? Math.round((v / 12700) * 100) / 100 : d);
    const margin: [number, number, number, number] | undefined = hasText && ins ? [pt(ins[0], 7.2), pt(ins[2], 7.2), pt(ins[3], 3.6), pt(ins[1], 3.6)] : undefined;
    out.shapes.push({
      ...box,
      kind: hasText ? kind : "shape",
      ...(geom && (fill || line) ? { geom } : {}),
      ...(path && (fill || line) ? { path } : {}),
      ...(fill ? { fill } : {}),
      ...(line ? { line } : {}),
      ...(line && lineW ? { lineWidth: lineW } : {}),
      ...(hasText ? { paragraphs } : {}),
      ...(hasText && fopt.anchor !== undefined ? { valign: VALIGN[fopt.anchor] ?? "top" } : {}),
      ...(margin ? { margin } : {}),
      ...xform,
    });
  };
  const walkGroup = (gr: Rec, xf: Xf, depth: number) => {
    if (depth > 16) return;
    let inner: Xf = xf;
    let first = true;
    let isTable = false;
    let frame: Rect | null = null;
    let rowHeights: number[] | undefined;
    let gRot = 0;
    let gFlags = 0;
    const before = out.shapes.length;
    for (const c of children(dv, gr)) {
      if (out.shapes.length >= MAX_SHAPES || out.truncated) break;
      if (c.type === 0xf004) {
        // Bản ghi SpContainer đầu tiên mô tả chính nhóm.
        // Hình nhóm (đầu tiên) neo theo hệ tọa độ cha; các hình con sau đó theo hệ tọa độ của nhóm (inner).
        shapeOf(
          c,
          first ? xf : inner,
          first
            ? {
                set: (anchor0, coord, fo, fl) => {
                  // Nhóm xoay 45–135°/225–315°: khung lưu đã xoay → đổi lại rộng/cao quanh tâm trước khi ánh xạ con.
                  const r = fo.rotation !== undefined && Number.isFinite(fo.rotation) ? ((fo.rotation % 360) + 360) % 360 : 0;
                  let anchor = anchor0;
                  if ((r >= 45 && r < 135) || (r >= 225 && r < 315)) {
                    const cx = (anchor.l + anchor.r) / 2;
                    const cy = (anchor.t + anchor.b) / 2;
                    const hw = (anchor.b - anchor.t) / 2;
                    const hh = (anchor.r - anchor.l) / 2;
                    anchor = { l: cx - hw, r: cx + hw, t: cy - hh, b: cy + hh };
                  }
                  gRot = r;
                  gFlags = fl & 0xc0;
                  inner = mapper(anchor, coord);
                  isTable = !!fo.table;
                  rowHeights = fo.rowHeights;
                  frame = anchor;
                },
              }
            : undefined,
        );
        first = false;
      } else if (c.type === 0xf003) walkGroup(c, inner, depth + 1);
    }
    if (isTable && frame && out.shapes.length > before) {
      const tbl = buildTable(out.shapes.slice(before), rowHeights?.map((x) => x / MU));
      if (tbl) out.shapes.splice(before, out.shapes.length - before, tbl);
    } else if (frame && (gRot || gFlags)) {
      // Lật/xoay của nhóm áp cho từng hình con quanh tâm nhóm (nhóm trong chạy trước nhóm ngoài).
      const f = frame as Rect;
      const gx = (f.l + f.r) / 2 / MU;
      const gy = (f.t + f.b) / 2 / MU;
      const rad = (gRot * Math.PI) / 180;
      for (let k = before; k < out.shapes.length; k++) {
        const sh = out.shapes[k];
        let cx = sh.x + sh.w / 2;
        let cy = sh.y + sh.h / 2;
        let rot = sh.rotate ?? 0;
        if (gFlags & 0x40) {
          cx = 2 * gx - cx;
          sh.flipH = !sh.flipH || undefined;
          rot = -rot;
        }
        if (gFlags & 0x80) {
          cy = 2 * gy - cy;
          sh.flipV = !sh.flipV || undefined;
          rot = -rot;
        }
        if (gRot) {
          const dx = cx - gx;
          const dy = cy - gy;
          cx = gx + dx * Math.cos(rad) - dy * Math.sin(rad);
          cy = gy + dx * Math.sin(rad) + dy * Math.cos(rad);
          rot += gRot;
        }
        rot = Math.round((((rot % 360) + 360) % 360) * 100) / 100;
        if (rot) sh.rotate = rot;
        else delete sh.rotate;
        if (!sh.flipH) delete sh.flipH;
        if (!sh.flipV) delete sh.flipV;
        sh.x = cx - sh.w / 2;
        sh.y = cy - sh.h / 2;
      }
    }
  };
  for (const c of children(dv, dg)) {
    if (c.type === 0xf003) walkGroup(c, (r) => r, 0);
    else if (c.type === 0xf004) {
      // Hình nền slide.
      let fo: FOPT = {};
      let bg = false;
      for (const s of children(dv, c)) {
        if (s.type === 0xf00a && s.len >= 8) bg = !!(u32(dv, s.start + 4) & 0x400);
        else if (s.type === 0xf00b) fo = readFopt(dv, s);
      }
      if (bg && (fo.fillType ?? 0) === 0) out.background = artColor(fo.fillColor, ctx.scheme) ?? "FFFFFF";
    }
  }
  return out;
}

/**
 * Bảng PowerPoint 97–2003 = nhóm hình: mỗi ô là một hình chữ nhật có chữ/tô màu, đường kẻ là các hình đường thẳng.
 * Dựng lưới từ mép các ô (gộp mép gần nhau), ô trải nhiều cột/hàng → colspan/rowspan. Lưới mâu thuẫn → null (giữ hình rời).
 */
function buildTable(shapes: PptShape[], rowHeights?: number[]): PptShape | null {
  const cells = shapes.filter((s) => s.geom !== "line" && s.kind !== "image");
  const lines = shapes.filter((s) => s.geom === "line");
  if (cells.length < 2 || cells.length > 3000) return null;
  // Dung sai gộp mép: 0.03" nhưng không quá 1/4 cạnh ô nhỏ nhất (LibreOffice ghi mỗi hàng cao 1 đơn vị, chiều cao thật tự giãn theo chữ).
  const TOL = Math.min(0.03, ...cells.map((c) => Math.min(c.w, c.h) / 4));
  const edges = (vals: number[]) => {
    const out: number[] = [];
    for (const v of [...vals].sort((a, b) => a - b)) if (!out.length || v - out[out.length - 1] > TOL) out.push(v);
    return out;
  };
  const xs = edges(cells.flatMap((c) => [c.x, c.x + c.w]));
  const ys = edges(cells.flatMap((c) => [c.y, c.y + c.h]));
  if (xs.length < 2 || ys.length < 2 || xs.length > 64 || ys.length > 300) return null;
  const idx = (arr: number[], v: number) => {
    let best = 0;
    for (let i = 1; i < arr.length; i++) if (Math.abs(arr[i] - v) < Math.abs(arr[best] - v)) best = i;
    return Math.abs(arr[best] - v) <= TOL * 2 ? best : -1;
  };
  const nR = ys.length - 1;
  const nC = xs.length - 1;
  const owner: number[][] = Array.from({ length: nR }, () => new Array<number>(nC).fill(-1));
  const placed: { r: number; c: number; rs: number; cs: number; s: PptShape }[] = [];
  for (const s of cells) {
    const c0 = idx(xs, s.x);
    const c1 = idx(xs, s.x + s.w);
    const r0 = idx(ys, s.y);
    const r1 = idx(ys, s.y + s.h);
    if (c0 < 0 || c1 <= c0 || r0 < 0 || r1 <= r0) return null;
    for (let r = r0; r < r1; r++) for (let c = c0; c < c1; c++) {
      if (owner[r][c] !== -1) return null;
      owner[r][c] = placed.length;
    }
    placed.push({ r: r0, c: c0, rs: r1 - r0, cs: c1 - c0, s });
  }
  const rows: NonNullable<PptShape["table"]>["rows"] = [];
  for (let r = 0; r < nR; r++) {
    const row: NonNullable<PptShape["table"]>["rows"][number] = [];
    for (let c = 0; c < nC; c++) {
      const o = owner[r][c];
      if (o === -1) {
        row.push({ paragraphs: [] });
        continue;
      }
      const p = placed[o];
      if (p.r !== r || p.c !== c) continue; // ô bị gộp
      row.push({
        paragraphs: p.s.paragraphs ?? [],
        ...(p.s.fill ? { fill: p.s.fill } : {}),
        ...(p.cs > 1 ? { colspan: p.cs } : {}),
        ...(p.rs > 1 ? { rowspan: p.rs } : {}),
        ...(p.s.valign ? { valign: p.s.valign } : {}),
      });
    }
    rows.push(row);
  }
  const border = lines[0]?.line ?? cells.find((c) => c.line)?.line;
  // Chiều cao hàng ghi riêng (tableRowProperties) được ưu tiên khi khớp số hàng.
  const rowH = rowHeights && rowHeights.length === nR && rowHeights.every((x) => x > 0 && x < 100) ? rowHeights : ys.slice(1).map((y, i) => y - ys[i]);
  return {
    kind: "table",
    x: xs[0],
    y: ys[0],
    w: xs[nC] - xs[0],
    h: rowH.reduce((a, x) => a + x, 0),
    table: { colW: xs.slice(1).map((x, i) => x - xs[i]), rowH, rows, ...(border ? { border } : {}) },
  };
}

export type PathPt = { x: number; y: number; move?: boolean; close?: boolean; c?: [number, number, number, number] };

/**
 * pVertices (IMsoArray POINT) + pSegmentInfo (MSOPATHINFO) → đường dẫn chuẩn hóa. null nếu dùng công thức (guide),
 * gặp lệnh không hỗ trợ, hoặc dữ liệu hỏng. Tối đa 5000 đỉnh.
 */
function freeformPath(o: FOPT): PathPt[] | null {
  const v = o.vertices!;
  const sg = o.segments!;
  if (v.length < 6 || sg.length < 6) return null;
  const vd = new DataView(v.buffer, v.byteOffset, v.byteLength);
  const sd = new DataView(sg.buffer, sg.byteOffset, sg.byteLength);
  const nv = vd.getUint16(0, true);
  const cbv = vd.getUint16(4, true);
  const size = cbv === 0xfff0 ? 4 : cbv;
  if ((size !== 4 && size !== 8) || nv > 5000 || 6 + nv * size > v.length) return null;
  const pts: [number, number][] = [];
  for (let i = 0; i < nv; i++) {
    const q = 6 + i * size;
    const x = size === 4 ? vd.getInt16(q, true) : vd.getInt32(q, true);
    const y = size === 4 ? vd.getInt16(q + 2, true) : vd.getInt32(q + 4, true);
    const ux = size === 4 ? x & 0xffff : x >>> 0;
    const uy = size === 4 ? y & 0xffff : y >>> 0;
    const isGuide = (u: number) => (size === 4 ? u >= 0x8000 && u <= 0x807f : u >= 0x80000000 && u <= 0x8000007f);
    if (isGuide(ux) || isGuide(uy)) return null;
    pts.push([x, y]);
  }
  const ns = sd.getUint16(0, true);
  const cbs = sd.getUint16(4, true);
  const ssz = cbs === 0xfff0 ? 2 : cbs;
  if (ssz !== 2 || ns > 10_000 || 6 + ns * 2 > sg.length) return null;
  // Khung tọa độ: geo* nếu hợp lệ, nếu không thì khung bao các đỉnh.
  let [l, t, r, b] = o.geo ?? [0, 0, 21600, 21600];
  if (!(r > l && b > t)) {
    l = Math.min(...pts.map((p) => p[0]));
    r = Math.max(...pts.map((p) => p[0]));
    t = Math.min(...pts.map((p) => p[1]));
    b = Math.max(...pts.map((p) => p[1]));
  }
  const W = r - l || 1;
  const H = b - t || 1;
  const nx = (x: number) => (x - l) / W;
  const ny = (y: number) => (y - t) / H;
  const out: PathPt[] = [];
  let vi = 0;
  const next = () => (vi < pts.length ? pts[vi++] : null);
  for (let i = 0; i < ns; i++) {
    const w = sd.getUint16(6 + i * 2, true);
    const type = w >> 13;
    const count = w & 0x1fff;
    if (type === 0 || type === 2) {
      for (let k = 0; k < Math.max(1, count); k++) {
        const p = next();
        if (!p) return null;
        out.push({ x: nx(p[0]), y: ny(p[1]), ...(type === 2 ? { move: true } : {}) });
      }
    } else if (type === 1) {
      for (let k = 0; k < Math.max(1, count); k++) {
        const a = next();
        const c = next();
        const p = next();
        if (!a || !c || !p) return null;
        out.push({ x: nx(p[0]), y: ny(p[1]), c: [nx(a[0]), ny(a[1]), nx(c[0]), ny(c[1])] });
      }
    } else if (type === 3) out.push({ x: 0, y: 0, close: true });
    else if (type === 4) break;
    else if (type === 5) {
      // Lệnh thoát: 0xA không tô, 0xB không viền (không dùng đỉnh); lệnh khác có đỉnh → không hỗ trợ.
      const esc = (w >> 8) & 0x1f;
      if (esc !== 0xa && esc !== 0xb && (w & 0xff) > 0) return null;
    } else return null;
    if (out.length > 10_000) return null;
  }
  if (out.length < 2 || out.some((p) => !Number.isFinite(p.x) || !Number.isFinite(p.y))) return null;
  if (!out[0].move) out[0].move = true;
  return out;
}

function mapper(anchor: Rect, coord: Rect): Xf {
  const fw = coord.r - coord.l || 1;
  const fh = coord.b - coord.t || 1;
  const sx = (anchor.r - anchor.l) / fw;
  const sy = (anchor.b - anchor.t) / fh;
  return (x) => ({ l: anchor.l + (x.l - coord.l) * sx, r: anchor.l + (x.r - coord.l) * sx, t: anchor.t + (x.t - coord.t) * sy, b: anchor.t + (x.b - coord.t) * sy });
}

export function textOfRec(dv: DataView, r: Rec): string {
  const parts: string[] = [];
  if (r.type === 0x0fa0) {
    for (let i = 0; i + 1 < r.len; i += 2) parts.push(String.fromCharCode(u16(dv, r.start + i)));
  } else for (let i = 0; i < r.len; i++) parts.push(String.fromCharCode(dv.getUint8(r.start + i)));
  return parts.join("");
}

/** Bảng màu slide (ColorSchemeAtom, 8 màu). */
export function readScheme(dv: DataView, slide: Rec): string[] | undefined {
  for (const r of children(dv, slide)) {
    if (r.type === 0x07f0 && r.len >= 32) return Array.from({ length: 8 }, (_, i) => hex(dv.getUint8(r.start + i * 4), dv.getUint8(r.start + i * 4 + 1), dv.getUint8(r.start + i * 4 + 2)));
  }
  return undefined;
}

/**
 * Kho ảnh: DrawingGroup → BStoreContainer → FBSE; dữ liệu ảnh ở luồng Pictures (foDelay) hoặc nhúng trong FBSE.
 * Trả hàm tra ảnh theo pib (1-based), có ghi nhớ và ngân sách tổng.
 */
export function pictureStore(dv: DataView, docRec: Rec, pictures: Uint8Array | null, budget: { left: number }, maxImage: number, z?: InflateBudget): (pib: number) => BlipImage | null {
  const fbse: Rec[] = [];
  try {
    const dgg = firstChild(dv, docRec, 0x040b);
    const dggc = dgg && firstChild(dv, dgg, 0xf000);
    const store = dggc && firstChild(dv, dggc, 0xf001);
    if (store) for (const r of children(dv, store)) if (r.type === 0xf007 && fbse.length < 10_000) fbse.push(r);
  } catch {
    /* kho ảnh hỏng: không có ảnh */
  }
  const memo = new Map<number, BlipImage | null>();
  const pdv = pictures ? new DataView(pictures.buffer, pictures.byteOffset, pictures.byteLength) : null;
  // Ghi nhớ theo vị trí BLIP: nhiều FBSE trỏ cùng một BLIP chỉ giải nén và trừ ngân sách một lần.
  const byOff = new Map<string, BlipImage | null>();
  return (pib) => {
    if (memo.has(pib)) return memo.get(pib)!;
    let img: BlipImage | null = null;
    const r = fbse[pib - 1];
    if (r && r.len >= 36) {
      let key = "";
      try {
        const cbName = dv.getUint8(r.start + 33);
        const embedded = r.start + 36 + cbName;
        key = embedded + 8 <= r.start + r.len ? `d${embedded}` : `p${u32(dv, r.start + 28)}`;
        if (byOff.has(key)) img = byOff.get(key)!;
        else {
          if (embedded + 8 <= r.start + r.len) img = blipImage(new Uint8Array(dv.buffer, dv.byteOffset, dv.byteLength), embedded, r.start + r.len, maxImage, z);
          else if (pictures && pdv) {
            const fo = u32(dv, r.start + 28);
            if (fo + 8 <= pictures.length) {
              const h = header(pdv, fo);
              img = blipImage(pictures, fo, h.start + h.len, maxImage, z);
            }
          }
          if (img && img.data.length > budget.left) img = null;
          if (img) budget.left -= img.data.length;
          byOff.set(key, img);
        }
      } catch {
        img = null;
        if (key) byOff.set(key, null);
      }
    }
    memo.set(pib, img);
    return img;
  };
}
