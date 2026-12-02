/**
 * PowerPoint 97–2003: hình vẽ trên slide ([MS-PPT] 2.5, [MS-ODRAW]) — vị trí/kích thước (ClientAnchor, ChildAnchor qua
 * nhóm), chữ có định dạng (StyleTextPropAtom: TextPFRun/TextCFRun, kiểu mặc định TxMasterStyleAtom), tô màu đơn sắc,
 * ảnh (BLIP trong luồng Pictures) và màu nền slide. Mọi phép đọc có kiểm biên; phần nào hỏng thì bỏ phần đó.
 */
import { blipImage, type BlipImage } from "./docfmt";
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
  kind: "title" | "body" | "text" | "image" | "shape";
  geom?: "rect" | "roundRect" | "ellipse";
  fill?: string;
  line?: string;
  valign?: "top" | "middle" | "bottom";
  paragraphs?: PptPara[];
  image?: BlipImage;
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
  anchor?: number;
}

function readFopt(dv: DataView, r: Rec): FOPT {
  const o: FOPT = {};
  const n = Math.min(r.inst, Math.floor(r.len / 6));
  for (let i = 0; i < n; i++) {
    const q = r.start + i * 6;
    const id = u16(dv, q) & 0x3fff;
    const v = u32(dv, q + 2);
    if (id === 0x104) o.pib = v;
    else if (id === 0x180) o.fillType = v;
    else if (id === 0x181) o.fillColor = v;
    else if (id === 0x1bf && v & 0x100000) o.filled = !!(v & 0x10);
    else if (id === 0x1c0) o.lineColor = v;
    else if (id === 0x87) o.anchor = v;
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
const GEOM: Record<number, PptShape["geom"]> = { 1: "rect", 2: "roundRect", 3: "ellipse" };

/**
 * Đọc PPDrawing của một slide. `slwt` = chữ của slide trong SlideListWithText (đánh số cho OutlineTextRefAtom).
 * Giới hạn: 2000 hình / slide, nhóm lồng 16 tầng.
 */
export function readDrawing(ctx: DrawCtx, slide: Rec, slwt: TextSrc[], charBudget = Infinity): SlideDrawing {
  const { dv } = ctx;
  const out: SlideDrawing = { shapes: [], chars: 0, skippedImages: 0 };
  /** Một nguồn chữ (mục SLWT hoặc bản ghi chữ) chỉ định dạng một lần dù nhiều hình trỏ tới. */
  const formatted = new Map<TextSrc | number, PptPara[]>();
  const ppd = firstChild(dv, slide, 0x040c);
  if (!ppd) return out;
  const dg = firstChild(dv, ppd, 0xf002);
  if (!dg) return out;
  const MAX_SHAPES = 2000;
  const shapeOf = (sp: Rec, xf: Xf, group?: { set: (anchor: Rect, coord: Rect) => void }) => {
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
      } else if (c.type === 0xf00b) fopt = readFopt(dv, c);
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
      if (group && anchor && coord) group.set(child ? xf(anchor) : anchor, coord);
      return;
    }
    if (flags & 0x400 || !anchor) return;
    const a = child ? xf(anchor) : anchor;
    const box = { x: a.l / MU, y: a.t / MU, w: Math.max(0, a.r - a.l) / MU, h: Math.max(0, a.b - a.t) / MU };
    if (![box.x, box.y, box.w, box.h].every(Number.isFinite) || box.w <= 0 || box.h <= 0) return;
    if (out.shapes.length >= MAX_SHAPES) return;
    // Ảnh.
    if (fopt.pib && (type === 75 || !textbox)) {
      const img = ctx.pictures(fopt.pib);
      if (img) out.shapes.push({ ...box, kind: "image", image: img });
      else out.skippedImages++;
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
    void placeholder;
    const fill = (fopt.filled ?? fopt.fillColor !== undefined) && (fopt.fillType ?? 0) === 0 ? (artColor(fopt.fillColor, ctx.scheme) ?? (fopt.filled ? "FFFFFF" : undefined)) : undefined;
    const line = (fopt.lined ?? fopt.lineColor !== undefined) && fopt.lined !== false ? (artColor(fopt.lineColor, ctx.scheme) ?? (fopt.lined ? "000000" : undefined)) : undefined;
    // Hình khác (hình tự do, mũi tên…) có tô màu rõ ràng: xấp xỉ bằng hình chữ nhật; đường thẳng/nối thì bỏ.
    const geom = GEOM[type] ?? (fopt.filled === true && type !== 20 && !(type >= 32 && type <= 40) && !(flags & 0x100) ? "rect" : undefined);
    const hasText = !!paragraphs?.some((p) => p.runs.some((r) => r.text.trim()));
    if (!hasText && !(geom && (fill || line))) return;
    out.shapes.push({ ...box, kind: hasText ? kind : "shape", ...(geom && (fill || line) ? { geom } : {}), ...(fill ? { fill } : {}), ...(line ? { line } : {}), ...(hasText ? { paragraphs } : {}), ...(hasText && fopt.anchor !== undefined ? { valign: VALIGN[fopt.anchor] ?? "top" } : {}) });
  };
  const walkGroup = (gr: Rec, xf: Xf, depth: number) => {
    if (depth > 16) return;
    let inner: Xf = xf;
    let first = true;
    for (const c of children(dv, gr)) {
      if (out.shapes.length >= MAX_SHAPES || out.truncated) return;
      if (c.type === 0xf004) {
        // Bản ghi SpContainer đầu tiên mô tả chính nhóm.
        shapeOf(c, xf, first ? { set: (anchor, coord) => (inner = mapper(anchor, coord)) } : undefined);
        first = false;
      } else if (c.type === 0xf003) walkGroup(c, inner, depth + 1);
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
export function pictureStore(dv: DataView, docRec: Rec, pictures: Uint8Array | null, budget: { left: number }, maxImage: number): (pib: number) => BlipImage | null {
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
  return (pib) => {
    if (memo.has(pib)) return memo.get(pib)!;
    let img: BlipImage | null = null;
    const r = fbse[pib - 1];
    if (r && r.len >= 36) {
      try {
        const cbName = dv.getUint8(r.start + 33);
        const embedded = r.start + 36 + cbName;
        if (embedded + 8 <= r.start + r.len) img = blipImage(new Uint8Array(dv.buffer, dv.byteOffset, dv.byteLength), embedded, r.start + r.len, maxImage);
        else if (pictures && pdv) {
          const fo = u32(dv, r.start + 28);
          if (fo + 8 <= pictures.length) {
            const h = header(pdv, fo);
            img = blipImage(pictures, fo, h.start + h.len, maxImage);
          }
        }
      } catch {
        img = null;
      }
    }
    if (img && img.data.length > budget.left) img = null;
    if (img) budget.left -= img.data.length;
    memo.set(pib, img);
    return img;
  };
}
