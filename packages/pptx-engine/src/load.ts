import type JSZip from "jszip";
import { openZipSafely } from "@taki/zip-gate";
import { parseChartXml } from "./charts";
import { type Deck, type Para, type PptxWarning, type Run, type Shape, type ShapeKind, type Slide, type TableCell, type TableModel, type ThemeModel, type CellBorder } from "./model";
import { IMAGE_MIME, readRels, readXml, REL_LAYOUT, REL_MASTER, REL_NOTES, REL_SLIDE, REL_THEME, toBase64, type Rel } from "./opc";
import { restyle } from "./table";
import { parseTableStyles, type TableStyleDef } from "./tablestyles";
import { parseTransition } from "./transitions";
import { readSlideAnimations, type SlideAnimation } from "./animations";
import { attr, child, childrenNamed, els, find, findAll, path, textOf, type XDoc, type XEl } from "./xml";

export interface Theme {
  name?: string;
  colors: Record<string, string>;
  major: string;
  minor: string;
  /** Kiểu bảng định nghĩa trong ppt/tableStyles.xml (khóa GUID viết hoa). */
  tableStyles?: Map<string, TableStyleDef>;
}

interface PartCtx {
  doc: XDoc;
  rels: Rel[];
  path: string;
}

export interface LoadedSlidePart {
  path: string;
  doc: XDoc;
  /** spId → node trong spTree. */
  nodes: Map<string, XEl>;
  /** Ảnh chụp model ban đầu (JSON) theo shape id để phát hiện thay đổi. */
  original: Map<string, string>;
  hidden: boolean;
  rels: Rel[];
  /** Ảnh chụp thuộc tính cấp slide (chuyển trang, nền, ghi chú) để biết cần ghi lại hay không. */
  slideOrig: string;
  /** Part ghi chú hiện có. */
  notesPath?: string;
}

/** Thuộc tính cấp slide dùng để phát hiện thay đổi. */
/** Khóa so sánh hoạt ảnh (bỏ mã phiên). */
export function animKey(a: SlideAnimation[] | undefined): string {
  return JSON.stringify((a ?? []).map(({ id: _id, ...rest }) => rest));
}

export function slideSnapshot(s: Slide): string {
  return JSON.stringify({ t: s.transition ?? null, bg: s.background ?? null, bgRef: s.backgroundRef ?? null, bgImg: s.backgroundImage?.dataUri.length ?? null, notes: s.notesText ?? "", an: animKey(s.anims) });
}

/** Giữ zip và XML đã parse để lưu không mất dữ liệu. */
export interface PptxHandle {
  /** Bytes gốc: mỗi lần lưu dựng lại từ bản gốc + model (idempotent). */
  bytes: Uint8Array;
  zip: JSZip;
  presentation: XDoc;
  presRels: Rel[];
  slides: Map<string, LoadedSlidePart>;
  theme: Theme;
  /** Theme part của slide master đầu tiên (để ghi theme). */
  themePath?: string;
  /** Theme của mọi master (đầu tiên = themePath). */
  themePaths?: string[];
  /** Kích thước slide gốc. */
  size: { cx: number; cy: number };
}

export interface LoadResult {
  deck: Deck;
  warnings: PptxWarning[];
  fonts: string[];
  handle: PptxHandle;
}

const DEFAULT_THEME: Theme = {
  colors: { dk1: "000000", lt1: "FFFFFF", dk2: "44546A", lt2: "E7E6E6", accent1: "4472C4", accent2: "ED7D31", accent3: "A5A5A5", accent4: "FFC000", accent5: "5B9BD5", accent6: "70AD47", hlink: "0563C1", folHlink: "954F72" },
  major: "Calibri Light",
  minor: "Calibri",
};

function parseTheme(doc: XDoc | null): Theme {
  if (!doc) return DEFAULT_THEME;
  const scheme = find(doc.root, "a:clrScheme");
  const colors: Record<string, string> = { ...DEFAULT_THEME.colors };
  for (const c of els(scheme)) {
    const key = c.name.replace(/^a:/, "");
    const srgb = child(c, "a:srgbClr");
    const sys = child(c, "a:sysClr");
    const v = srgb ? attr(srgb, "val") : sys ? attr(sys, "lastClr") ?? (attr(sys, "val") === "window" ? "FFFFFF" : "000000") : undefined;
    if (v) colors[key] = v.toUpperCase();
  }
  const major = attr(path(find(doc.root, "a:majorFont"), "a:latin"), "typeface") ?? DEFAULT_THEME.major;
  const minor = attr(path(find(doc.root, "a:minorFont"), "a:latin"), "typeface") ?? DEFAULT_THEME.minor;
  return { name: attr(scheme, "name"), colors, major, minor };
}

/** Đọc màu từ phần tử chứa (solidFill / color). */
export function readColor(node: XEl | undefined, theme: Theme): string | undefined {
  if (!node) return undefined;
  const srgb = child(node, "a:srgbClr");
  if (srgb) return attr(srgb, "val")?.toUpperCase();
  const scheme = child(node, "a:schemeClr");
  if (scheme) {
    const v = attr(scheme, "val") ?? "";
    const map: Record<string, string> = { tx1: "dk1", tx2: "dk2", bg1: "lt1", bg2: "lt2" };
    let base = theme.colors[map[v] ?? v];
    if (base) {
      const lumMod = attr(child(scheme, "a:lumMod"), "val");
      const lumOff = attr(child(scheme, "a:lumOff"), "val");
      if (lumMod || lumOff) base = adjustLum(base, lumMod ? Number(lumMod) / 100000 : 1, lumOff ? Number(lumOff) / 100000 : 0);
    }
    return base;
  }
  const sys = child(node, "a:sysClr");
  if (sys) return (attr(sys, "lastClr") ?? "000000").toUpperCase();
  const prst = child(node, "a:prstClr");
  if (prst) return ({ black: "000000", white: "FFFFFF", red: "FF0000", blue: "0000FF", green: "00FF00" } as Record<string, string>)[attr(prst, "val") ?? ""] ?? "000000";
  return undefined;
}

/** Khóa scheme (accent1, tx1…) nếu màu lấy thẳng từ theme không chỉnh độ sáng. */
export function readColorRef(node: XEl | undefined): string | undefined {
  const scheme = child(node, "a:schemeClr");
  if (!scheme || els(scheme).length) return undefined;
  const v = attr(scheme, "val");
  return v && v !== "phClr" ? v : undefined;
}

function adjustLum(hex: string, mod: number, off: number): string {
  const r = parseInt(hex.slice(0, 2), 16) / 255, g = parseInt(hex.slice(2, 4), 16) / 255, b = parseInt(hex.slice(4, 6), 16) / 255;
  const max = Math.max(r, g, b), min = Math.min(r, g, b);
  let h = 0, s = 0;
  let l = (max + min) / 2;
  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
    h /= 6;
  }
  l = Math.min(1, Math.max(0, l * mod + off));
  const hue = (p: number, q: number, t: number) => {
    if (t < 0) t += 1;
    if (t > 1) t -= 1;
    if (t < 1 / 6) return p + (q - p) * 6 * t;
    if (t < 1 / 2) return q;
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
    return p;
  };
  let R = l, G = l, B = l;
  if (s) {
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
    const p = 2 * l - q;
    R = hue(p, q, h + 1 / 3);
    G = hue(p, q, h);
    B = hue(p, q, h - 1 / 3);
  }
  return [R, G, B].map((x) => Math.round(x * 255).toString(16).padStart(2, "0")).join("").toUpperCase();
}

function readXfrm(xfrm: XEl | undefined) {
  if (!xfrm) return null;
  const off = child(xfrm, "a:off");
  const ext = child(xfrm, "a:ext");
  if (!off || !ext) return null;
  return {
    x: Number(attr(off, "x") ?? 0),
    y: Number(attr(off, "y") ?? 0),
    w: Number(attr(ext, "cx") ?? 0),
    h: Number(attr(ext, "cy") ?? 0),
    rot: Number(attr(xfrm, "rot") ?? 0) / 60000,
    flipH: attr(xfrm, "flipH") === "1",
    flipV: attr(xfrm, "flipV") === "1",
  };
}

function placeholderOf(nv: XEl | undefined): { type?: string; idx?: string } | undefined {
  const ph = path(nv, "p:nvPr", "p:ph");
  if (!ph) return undefined;
  return { type: attr(ph, "type"), idx: attr(ph, "idx") };
}

interface PhInfo {
  geom: ReturnType<typeof readXfrm>;
  sz?: number;
  color?: string;
  colorRef?: string;
  anchor?: Shape["anchor"];
  font?: string;
}

/** Tìm placeholder tương ứng trong layout/master để lấy vị trí và cỡ chữ kế thừa. */
function findPh(part: PartCtx | null, ph: { type?: string; idx?: string }, theme: Theme): PhInfo | null {
  if (!part) return null;
  const tree = find(part.doc.root, "p:spTree");
  const cands = els(tree).filter((n) => n.name === "p:sp");
  const type = ph.type ?? "body";
  const norm = (t: string | undefined) => (t === "ctrTitle" ? "title" : t === "subTitle" || t === "obj" || !t ? "body" : t);
  let hit: XEl | undefined;
  if (ph.idx !== undefined) hit = cands.find((n) => placeholderOf(child(n, "p:nvSpPr"))?.idx === ph.idx);
  if (!hit) hit = cands.find((n) => placeholderOf(child(n, "p:nvSpPr"))?.type === type);
  if (!hit) hit = cands.find((n) => {
    const p = placeholderOf(child(n, "p:nvSpPr"));
    return p && norm(p.type) === norm(type);
  });
  if (!hit) return null;
  const lvl1 = path(hit, "p:txBody", "a:lstStyle", "a:lvl1pPr", "a:defRPr");
  const sz = attr(lvl1, "sz");
  return {
    geom: readXfrm(path(hit, "p:spPr", "a:xfrm")),
    sz: sz ? Number(sz) / 100 : undefined,
    color: readColor(child(lvl1, "a:solidFill"), theme),
    colorRef: readColorRef(child(lvl1, "a:solidFill")),
    anchor: attr(path(hit, "p:txBody", "a:bodyPr"), "anchor") as Shape["anchor"],
  };
}

function masterTextDefaults(master: PartCtx | null, kind: "title" | "body" | "other", theme: Theme) {
  if (!master) return {};
  const style = path(master.doc.root, "p:txStyles", kind === "title" ? "p:titleStyle" : kind === "body" ? "p:bodyStyle" : "p:otherStyle");
  const def = path(style, "a:lvl1pPr", "a:defRPr");
  const sz = attr(def, "sz");
  const latin = attr(child(def, "a:latin"), "typeface");
  return { sz: sz ? Number(sz) / 100 : undefined, color: readColor(child(def, "a:solidFill"), theme), colorRef: readColorRef(child(def, "a:solidFill")), font: latin };
}

export function resolveFont(f: string | undefined, theme: Theme): string | undefined {
  if (!f) return undefined;
  if (f.startsWith("+mj")) return theme.major;
  if (f.startsWith("+mn")) return theme.minor;
  return f;
}

export function readParagraphs(txBody: XEl | undefined, theme: Theme): Para[] {
  if (!txBody) return [];
  return childrenNamed(txBody, "a:p").map((p) => {
    const pPr = child(p, "a:pPr");
    const para: Para = { runs: [] };
    const algn = attr(pPr, "algn");
    if (algn === "l" || algn === "ctr" || algn === "r" || algn === "just") para.align = algn;
    const lvl = attr(pPr, "lvl");
    if (lvl) para.level = Number(lvl);
    const lnPct = attr(path(pPr, "a:lnSpc", "a:spcPct"), "val");
    if (lnPct) para.lineSpacing = Number(lnPct) / 100000;
    const sb = attr(path(pPr, "a:spcBef", "a:spcPts"), "val");
    if (sb) para.spaceBefore = Number(sb) / 100;
    const sa = attr(path(pPr, "a:spcAft", "a:spcPts"), "val");
    if (sa) para.spaceAfter = Number(sa) / 100;
    if (child(pPr, "a:buAutoNum")) para.bullet = "num";
    else if (child(pPr, "a:buChar")) para.bullet = true;
    for (const r of els(p)) {
      if (r.name === "a:r" || r.name === "a:fld") {
        const rPr = child(r, "a:rPr");
        const run: Run = { text: textOf(child(r, "a:t")) };
        readRunProps(rPr, run, theme);
        para.runs.push(run);
      } else if (r.name === "a:br") {
        const run: Run = { text: "\n" };
        readRunProps(child(r, "a:rPr"), run, theme);
        para.runs.push(run);
      }
    }
    if (!para.runs.length) {
      // Đoạn trống: giữ thuộc tính chữ từ endParaRPr để gõ tiếp đúng cỡ/màu.
      const end = child(p, "a:endParaRPr");
      const run: Run = { text: "" };
      readRunProps(end, run, theme);
      if (Object.keys(run).length > 1) para.runs.push(run);
    }
    return para;
  });
}

function readRunProps(rPr: XEl | undefined, run: Run, theme: Theme) {
  if (!rPr) return;
  const b = attr(rPr, "b");
  const i = attr(rPr, "i");
  const u = attr(rPr, "u");
  const sz = attr(rPr, "sz");
  // Ghi nhận cả giá trị "tắt" tường minh để không kế thừa đậm/nghiêng/gạch chân từ master sau khi sửa.
  if (b === "1" || b === "true") run.b = true;
  else if (b === "0" || b === "false") run.b = false;
  if (i === "1" || i === "true") run.i = true;
  else if (i === "0" || i === "false") run.i = false;
  if (u) run.u = u !== "none";
  const strike = attr(rPr, "strike");
  if (strike) run.strike = strike !== "noStrike";
  const hl = readColor(child(rPr, "a:highlight"), theme);
  if (hl) run.highlight = hl;
  if (sz) run.sz = Number(sz) / 100;
  const c = readColor(child(rPr, "a:solidFill"), theme);
  if (c) run.color = c;
  const cr = readColorRef(child(rPr, "a:solidFill"));
  if (cr) run.colorRef = cr;
  const rawFont = attr(child(rPr, "a:latin"), "typeface") ?? attr(child(rPr, "a:cs"), "typeface");
  const f = resolveFont(rawFont, theme);
  if (f) run.font = f;
  if (rawFont?.startsWith("+mj")) run.fontRef = "+mj";
  else if (rawFont?.startsWith("+mn")) run.fontRef = "+mn";
}

function readFill(spPr: XEl | undefined, theme: Theme): string | null | undefined {
  if (!spPr) return undefined;
  if (child(spPr, "a:noFill")) return null;
  const sf = child(spPr, "a:solidFill");
  if (sf) return readColor(sf, theme);
  return undefined;
}
function readLine(spPr: XEl | undefined, theme: Theme): Shape["line"] | undefined {
  const ln = child(spPr, "a:ln");
  if (!ln) return undefined;
  if (child(ln, "a:noFill")) return null;
  const c = readColor(child(ln, "a:solidFill"), theme);
  const w = Number(attr(ln, "w") ?? 12700);
  return c ? { color: c, width: w } : undefined;
}
function styleColorRef(sp: XEl, ref: string): string | undefined {
  const r = path(sp, "p:style", ref);
  if (!r || attr(r, "idx") === "0") return undefined;
  return readColorRef(r);
}
/** Fill/line từ p:style (fillRef/lnRef) khi spPr không ghi rõ. */
function styleColor(sp: XEl, ref: string, theme: Theme): string | undefined {
  const r = path(sp, "p:style", ref);
  if (!r || attr(r, "idx") === "0") return undefined;
  return readColor(r, theme);
}

export function snapshotOf(s: Shape): string {
  const chart = s.chart ? { type: s.chart.type, title: s.chart.title ?? null, c: s.chart.categories, s: s.chart.series, l: !!s.chart.showLabels, g: s.chart.showLegend !== false } : null;
  return JSON.stringify({ name: s.name ?? "", x: s.x, y: s.y, w: s.w, h: s.h, rot: s.rot, fill: s.fill, line: s.line, anchor: s.anchor ?? null, paragraphs: s.paragraphs ?? null, image: s.image?.dataUri.length ?? null, chart, table: s.table ?? null });
}

interface Ctx {
  zip: JSZip;
  theme: Theme;
  layout: PartCtx | null;
  master: PartCtx | null;
  rels: Rel[];
  warnings: Set<PptxWarning>;
  fonts: Set<string>;
  media: Map<string, string>;
}

async function imageUri(ctx: Ctx, rid: string | undefined): Promise<{ dataUri: string; target?: string } | undefined> {
  const rel = ctx.rels.find((r) => r.id === rid);
  if (!rel || rel.external) return undefined;
  const cached = ctx.media.get(rel.resolved);
  if (cached) return { dataUri: cached, target: rel.resolved };
  const f = ctx.zip.file(rel.resolved);
  if (!f) return undefined;
  const ext = rel.resolved.split(".").pop()?.toLowerCase() ?? "png";
  const uri = `data:${IMAGE_MIME[ext] ?? "application/octet-stream"};base64,${toBase64(await f.async("uint8array"))}`;
  ctx.media.set(rel.resolved, uri);
  return { dataUri: uri, target: rel.resolved };
}

const NV_NAME: Record<string, string> = { "p:sp": "p:nvSpPr", "p:pic": "p:nvPicPr", "p:cxnSp": "p:nvCxnSpPr", "p:grpSp": "p:nvGrpSpPr", "p:graphicFrame": "p:nvGraphicFramePr" };

/** Phần tử p:nv* và phần tử mục tiêu (bỏ lớp mc:AlternateContent). */
function nvOf(node: XEl): { nv: XEl | undefined; target: XEl } | null {
  const nvName = NV_NAME[node.name];
  if (nvName) return { nv: child(node, nvName), target: node };
  if (node.name !== "mc:AlternateContent") return null;
  const inner = els(child(node, "mc:Fallback") ?? child(node, "mc:Choice")).find((c) => c.name.startsWith("p:"));
  if (!inner) return { nv: undefined, target: node };
  return { nv: els(inner).find((c) => c.name.startsWith("p:nv")), target: inner };
}

/** Định danh ổn định của shape trong một slide (dùng chung cho load và save). */
export function shapeIdOf(node: XEl, seq: { n: number; seen?: Map<string, number> }): string | null {
  const r = nvOf(node);
  if (!r) return null;
  const spId = Number(attr(child(r.nv, "p:cNvPr"), "id") ?? 0) || undefined;
  if (!spId) return `anon${seq.n++}`;
  // id trùng trong cùng slide (tệp từ công cụ khác): phân biệt theo thứ tự xuất hiện — load và save đi cùng thứ tự.
  seq.seen ??= new Map();
  const k = seq.seen.get(`sp${spId}`) ?? 0;
  seq.seen.set(`sp${spId}`, k + 1);
  return k ? `sp${spId}~${k}` : `sp${spId}`;
}

/** Map id → node của spTree. */
export function indexNodes(tree: XEl | undefined): Map<string, XEl> {
  const m = new Map<string, XEl>();
  const seq = { n: 1 };
  for (const n of els(tree)) {
    const id = shapeIdOf(n, seq);
    if (id) m.set(id, n);
  }
  return m;
}

async function readShape(node: XEl, ctx: Ctx, nodes: Map<string, XEl>, seq: { n: number }): Promise<Shape | null> {
  const r = nvOf(node);
  if (!r) return null;
  const { nv, target } = r;
  const id = shapeIdOf(node, seq)!;
  const cNvPr = child(nv, "p:cNvPr");
  const spId = Number(attr(cNvPr, "id") ?? 0) || undefined;
  nodes.set(id, node);
  const name = attr(cNvPr, "name") ?? "";
  const ph = placeholderOf(nv);
  const base = { id, spId, name, rot: 0, editable: true } as Shape;
  if (ph) base.placeholder = ph;

  if (node.name === "p:sp") {
    const spPr = child(node, "p:spPr");
    let g = readXfrm(child(spPr, "a:xfrm"));
    let phInfo: PhInfo | null = null;
    if (ph) {
      phInfo = findPh(ctx.layout, ph, ctx.theme) ?? findPh(ctx.master, ph, ctx.theme);
      const mInfo = findPh(ctx.master, ph, ctx.theme);
      if (!g) g = phInfo?.geom ?? mInfo?.geom ?? null;
      if (phInfo && !phInfo.sz && mInfo?.sz) phInfo.sz = mInfo.sz;
    }
    const geom = attr(child(spPr, "a:prstGeom"), "prst");
    const isTxBox = attr(child(nv, "p:cNvSpPr"), "txBox") === "1";
    let kind: ShapeKind;
    if (child(spPr, "a:custGeom")) kind = "other";
    else if (ph || isTxBox || !geom) kind = "text";
    else if (geom === "ellipse") kind = "ellipse";
    else if (geom === "line" || geom === "straightConnector1") kind = "line";
    else if (geom === "rect" || geom === "roundRect" || geom === "snip1Rect") kind = "rect";
    else kind = "rect";
    const shape: Shape = { ...base, kind, x: g?.x ?? 0, y: g?.y ?? 0, w: g?.w ?? 0, h: g?.h ?? 0, rot: g?.rot ?? 0, flipH: g?.flipH, flipV: g?.flipV };
    if (kind === "other") {
      shape.editable = false;
      shape.label = "Hình tùy biến";
      ctx.warnings.add("customGeometry");
    }
    const fill = readFill(spPr, ctx.theme);
    const lnNode = readLine(spPr, ctx.theme);
    if (kind === "rect" && child(node, "p:txBody") && fill === null && !lnNode && !styleColor(node, "a:lnRef", ctx.theme)) {
      shape.kind = kind = "text";
    }
    shape.fill = fill !== undefined ? fill : kind !== "text" ? styleColor(node, "a:fillRef", ctx.theme) : undefined;
    const fRef = fill !== undefined ? readColorRef(child(spPr, "a:solidFill")) : kind !== "text" ? styleColorRef(node, "a:fillRef") : undefined;
    if (fRef && shape.fill) shape.fillRef = fRef;
    const line = lnNode;
    shape.line = line !== undefined ? line : kind !== "text" ? (() => {
      const c = styleColor(node, "a:lnRef", ctx.theme);
      return c ? { color: c, width: 12700 } : undefined;
    })() : undefined;
    const lRef = line !== undefined ? readColorRef(child(child(spPr, "a:ln"), "a:solidFill")) : kind !== "text" ? styleColorRef(node, "a:lnRef") : undefined;
    if (lRef && shape.line) shape.lineRef = lRef;
    const txBody = child(node, "p:txBody");
    if (txBody) {
      shape.paragraphs = readParagraphs(txBody, ctx.theme);
      const anchor = attr(child(txBody, "a:bodyPr"), "anchor") as Shape["anchor"];
      shape.anchor = anchor ?? phInfo?.anchor ?? (ph && (ph.type === "title" || ph.type === "ctrTitle") ? "ctr" : "t");
      const md = masterTextDefaults(ctx.master, ph && (ph.type === "title" || ph.type === "ctrTitle") ? "title" : ph ? "body" : "other", ctx.theme);
      shape.defaultSz = phInfo?.sz ?? md.sz ?? 18;
      shape.defaultColor = phInfo?.color ?? md.color ?? ctx.theme.colors.dk1;
      const dRef = phInfo?.color ? phInfo.colorRef : md.color ? md.colorRef : "tx1";
      if (dRef) shape.defaultColorRef = dRef;
      shape.defaultFont = resolveFont(md.font, ctx.theme) ?? (ph && (ph.type === "title" || ph.type === "ctrTitle") ? ctx.theme.major : ctx.theme.minor);
      if (!md.font || md.font.startsWith("+")) shape.defaultFontRef = md.font?.startsWith("+mn") ? "+mn" : md.font?.startsWith("+mj") || (ph && (ph.type === "title" || ph.type === "ctrTitle")) ? "+mj" : "+mn";
      for (const p of shape.paragraphs) for (const r of p.runs) if (r.font) ctx.fonts.add(r.font);
      if (shape.defaultFont) ctx.fonts.add(shape.defaultFont);
    } else if (kind === "text") {
      shape.paragraphs = [];
    }
    return shape;
  }
  if (node.name === "p:pic") {
    const g = readXfrm(path(node, "p:spPr", "a:xfrm"));
    const blip = find(node, "a:blip");
    const rid = attr(blip, "r:embed");
    const shape: Shape = { ...base, kind: "image", x: g?.x ?? 0, y: g?.y ?? 0, w: g?.w ?? 0, h: g?.h ?? 0, rot: g?.rot ?? 0 };
    const vf = find(node, "a:videoFile");
    const af = find(node, "a:audioFile");
    const p14 = find(node, "p14:media");
    if (vf || af || p14) {
      ctx.warnings.add("media");
      shape.editable = false;
      shape.label = vf ? "Video" : af ? "Âm thanh" : "Video/âm thanh";
      const relOf = (rid: string | undefined) => ctx.rels.find((r) => r.id === rid);
      const embed = relOf(attr(p14, "r:embed"));
      const link = relOf(attr(vf ?? af, "r:link"));
      const rel = embed && !embed.external ? embed : link;
      const ext = (rel?.resolved.split(".").pop() ?? "").toLowerCase();
      const MEDIA_MIME: Record<string, string> = { mp4: "video/mp4", m4v: "video/mp4", mov: "video/quicktime", webm: "video/webm", wmv: "video/x-ms-wmv", avi: "video/x-msvideo", mp3: "audio/mpeg", m4a: "audio/mp4", wav: "audio/wav", wma: "audio/x-ms-wma", ogg: "audio/ogg" };
      shape.media = { kind: vf || (!af && /^video/.test(MEDIA_MIME[ext] ?? "")) ? "video" : "audio", mime: MEDIA_MIME[ext] };
      if (rel?.external) shape.media.external = rel.target;
      else if (rel) shape.media.target = rel.resolved;
    }
    shape.image = await imageUri(ctx, rid);
    return shape;
  }
  if (node.name === "p:cxnSp") {
    const spPr = child(node, "p:spPr");
    const g = readXfrm(child(spPr, "a:xfrm"));
    const line = readLine(spPr, ctx.theme);
    return { ...base, kind: "line", x: g?.x ?? 0, y: g?.y ?? 0, w: g?.w ?? 0, h: g?.h ?? 0, rot: g?.rot ?? 0, flipH: g?.flipH, flipV: g?.flipV, line: line ?? { color: styleColor(node, "a:lnRef", ctx.theme) ?? "000000", width: 12700 } };
  }
  if (node.name === "p:grpSp") {
    const xf = path(node, "p:grpSpPr", "a:xfrm");
    const g = readXfrm(xf);
    ctx.warnings.add("groups");
    const ch = { x: Number(attr(child(xf, "a:chOff"), "x") ?? g?.x ?? 0), y: Number(attr(child(xf, "a:chOff"), "y") ?? g?.y ?? 0), w: Number(attr(child(xf, "a:chExt"), "cx") ?? g?.w ?? 0), h: Number(attr(child(xf, "a:chExt"), "cy") ?? g?.h ?? 0) };
    const box = { x: g?.x ?? 0, y: g?.y ?? 0, w: g?.w ?? 0, h: g?.h ?? 0 };
    const children: Shape[] = [];
    const cseq = { n: 1 };
    for (const c of els(node)) {
      if (c.name === "p:nvGrpSpPr" || c.name === "p:grpSpPr") continue;
      const cs = await readShape(c, ctx, new Map(), cseq);
      if (!cs) continue;
      cs.id = `${id}/${cs.id}`;
      cs.editable = false;
      children.push(transformShape(cs, box, ch));
    }
    return { ...base, kind: "group", editable: false, label: "Nhóm đối tượng", ...box, rot: g?.rot ?? 0, children };
  }
  // graphicFrame / AlternateContent
  const g = readXfrm(child(target, "p:xfrm")) ?? readXfrm(find(target, "a:xfrm"));
  const uri = attr(find(target, "a:graphicData"), "uri") ?? "";
  let kind: ShapeKind = "other";
  let label = "Đối tượng";
  const geom = { x: g?.x ?? 0, y: g?.y ?? 0, w: g?.w ?? 0, h: g?.h ?? 0, rot: g?.rot ?? 0 };
  if (uri.endsWith("/table")) {
    ctx.warnings.add("tables");
    // Bảng: sửa ô, hàng/cột, gộp ô; khi lưu chỉ ghi lại ô đã đổi (xem save.ts patchTable).
    // Bảng trong mc:AlternateContent (nhiều nhánh Choice/Fallback): chỉ xem — tránh sửa một nhánh mà nhánh kia vẫn cũ.
    const table = readTable(find(target, "a:tbl"), ctx.theme);
    const editable = node.name === "p:graphicFrame";
    if (!editable) ctx.warnings.add("tablesReadOnly");
    return { ...base, kind: "table", editable, label: editable ? "Bảng" : "Bảng (chỉ xem)", ...geom, table };
  }
  if (uri.includes("chart")) {
    ctx.warnings.add("charts");
    const rid = attr(find(target, "c:chart"), "r:id");
    const rel = ctx.rels.find((r) => r.id === rid);
    const xml = rel && !rel.external ? await ctx.zip.file(rel.resolved)?.async("string") : undefined;
    if (xml) {
      try {
        const chart = parseChartXml(xml, rel!.resolved);
        return { ...base, kind: "chart", editable: target.name === "p:graphicFrame", label: "Biểu đồ", ...geom, chart };
      } catch {
        /* biểu đồ hỏng: hiển thị khung giữ chỗ */
      }
    }
    label = "Biểu đồ";
  } else if (uri.includes("diagram")) {
    label = "SmartArt";
    ctx.warnings.add("smartArt");
  }
  return { ...base, kind, editable: false, label, ...geom };
}

/** Quy toạ độ con (không gian chOff/chExt) về toạ độ của nhóm trên slide; áp đệ quy cho nhóm lồng. */
export function groupTransform(box: { x: number; y: number; w: number; h: number }, ch: { x: number; y: number; w: number; h: number }) {
  const sx = ch.w ? box.w / ch.w : 1;
  const sy = ch.h ? box.h / ch.h : 1;
  return (g: { x: number; y: number; w: number; h: number }) => ({ x: box.x + (g.x - ch.x) * sx, y: box.y + (g.y - ch.y) * sy, w: g.w * sx, h: g.h * sy });
}

function transformShape(s: Shape, box: { x: number; y: number; w: number; h: number }, ch: { x: number; y: number; w: number; h: number }): Shape {
  const f = groupTransform(box, ch);
  const g = f(s);
  return { ...s, ...g, children: s.children?.map((c) => transformShape(c, box, ch)) };
}

function readBorder(ln: XEl | undefined, theme: Theme): CellBorder | null | undefined {
  if (!ln) return undefined;
  if (child(ln, "a:noFill")) return null;
  const color = readColor(child(ln, "a:solidFill"), theme);
  if (!color) return undefined;
  return { color, width: Number(attr(ln, "w") ?? 12700) };
}

export function readTable(tbl: XEl | undefined, theme: Theme): TableModel {
  const cols = childrenNamed(child(tbl, "a:tblGrid"), "a:gridCol").map((c) => Number(attr(c, "w") ?? 0));
  const tblPr = child(tbl, "a:tblPr");
  const firstRow = ["1", "true"].includes(attr(tblPr, "firstRow") ?? "");
  const bandRow = ["1", "true"].includes(attr(tblPr, "bandRow") ?? "");
  const hasStyle = !!child(tblPr, "a:tableStyleId");
  const rows = childrenNamed(tbl, "a:tr").map((tr, ri) => ({
    key: `r${ri}`,
    h: Number(attr(tr, "h") ?? 0),
    cells: childrenNamed(tr, "a:tc").map((tc, ci): TableCell => {
      const tcPr = child(tc, "a:tcPr");
      const noFill = !!child(tcPr, "a:noFill");
      const explicit = noFill ? null : readColor(child(tcPr, "a:solidFill"), theme);
      const paras = readParagraphs(child(tc, "a:txBody"), theme);
      const anchor = attr(tcPr, "anchor");
      const cell: TableCell = {
        key: `r${ri}c${ci}`,
        paras,
        span: Number(attr(tc, "gridSpan") ?? 1) > 1 ? Number(attr(tc, "gridSpan")) : undefined,
        rowSpan: Number(attr(tc, "rowSpan") ?? 1) > 1 ? Number(attr(tc, "rowSpan")) : undefined,
        merged: ["1", "true"].includes(attr(tc, "hMerge") ?? "") || ["1", "true"].includes(attr(tc, "vMerge") ?? "") ? true : undefined,
        anchor: anchor === "ctr" || anchor === "b" || anchor === "t" ? (anchor as "t" | "ctr" | "b") : undefined,
      };
      if (explicit !== undefined) cell.fill = explicit;
      const borders: NonNullable<TableCell["borders"]> = {};
      for (const [k, n] of [["l", "a:lnL"], ["r", "a:lnR"], ["t", "a:lnT"], ["b", "a:lnB"]] as const) {
        const b = readBorder(child(tcPr, n), theme);
        if (b !== undefined) borders[k] = b;
      }
      if (Object.keys(borders).length) cell.borders = borders;
      return cell;
    }),
  }));
  const out: TableModel = { cols, rows, colKeys: cols.map((_, i) => `c${i}`) };
  if (hasStyle) {
    const styleId = textOf(child(tblPr, "a:tableStyleId")).trim().toUpperCase();
    const flag = (n: string) => ["1", "true"].includes(attr(tblPr, n) ?? "");
    // Định nghĩa trong tableStyles.xml của tệp ưu tiên (PowerPoint ghi đủ định nghĩa kiểu đang dùng); không có thì dùng danh mục dựng sẵn.
    const def = /^\{[0-9A-F-]{36}\}$/.test(styleId) ? theme.tableStyles?.get(styleId) : undefined;
    out.styleInfo = {
      firstRow,
      bandRow,
      ...(flag("firstCol") ? { firstCol: true } : {}),
      ...(flag("lastRow") ? { lastRow: true } : {}),
      ...(flag("lastCol") ? { lastCol: true } : {}),
      ...(flag("bandCol") ? { bandCol: true } : {}),
      accent: theme.colors.accent1 ?? "4472C4",
      colors: { ...theme.colors },
      ...(/^\{[0-9A-F-]{36}\}$/.test(styleId) ? { styleId } : {}),
      ...(def ? { def } : {}),
    };
    restyle(out);
  }
  return out;
}

function readBackground(doc: XDoc, theme: Theme): string | undefined {
  const bgPr = path(doc.root, "p:cSld", "p:bg", "p:bgPr");
  if (bgPr) return readColor(child(bgPr, "a:solidFill"), theme);
  const bgRef = path(doc.root, "p:cSld", "p:bg", "p:bgRef");
  if (bgRef) return readColor(bgRef, theme);
  return undefined;
}

function readBackgroundRef(doc: XDoc): string | undefined {
  const bgPr = path(doc.root, "p:cSld", "p:bg", "p:bgPr");
  if (bgPr) return readColorRef(child(bgPr, "a:solidFill"));
  return readColorRef(path(doc.root, "p:cSld", "p:bg", "p:bgRef"));
}

export async function readSlidePart(zip: JSZip, slidePath: string, theme: Theme, warnings: Set<PptxWarning>, fonts: Set<string>, media: Map<string, string>, partCache: Map<string, PartCtx | null>) {
  const doc = await readXml(zip, slidePath);
  if (!doc) return null;
  const { rels } = await readRels(zip, slidePath);
  const loadPart = async (p: string | undefined): Promise<PartCtx | null> => {
    if (!p) return null;
    if (partCache.has(p)) return partCache.get(p)!;
    const d = await readXml(zip, p);
    const r = d ? (await readRels(zip, p)).rels : [];
    const ctx = d ? { doc: d, rels: r, path: p } : null;
    partCache.set(p, ctx);
    return ctx;
  };
  const layout = await loadPart(rels.find((r) => r.type === REL_LAYOUT)?.resolved);
  const master = await loadPart(layout?.rels.find((r) => r.type === REL_MASTER)?.resolved);
  const ctx: Ctx = { zip, theme, layout, master, rels, warnings, fonts, media };
  const tree = path(doc.root, "p:cSld", "p:spTree");
  const nodes = new Map<string, XEl>();
  const shapes: Shape[] = [];
  const seq = { n: 1 };
  for (const n of els(tree)) {
    const s = await readShape(n, ctx, nodes, seq);
    if (s) shapes.push(s);
  }
  const underlay: Shape[] = [];
  const decor = async (part: PartCtx | null) => {
    if (!part) return;
    const uctx: Ctx = { ...ctx, rels: part.rels, warnings: new Set(), fonts: new Set() };
    for (const n of els(path(part.doc.root, "p:cSld", "p:spTree"))) {
      if (n.name === "p:sp" && placeholderOf(child(n, "p:nvSpPr"))) continue;
      const s = await readShape(n, uctx, new Map(), { n: 1 });
      if (s && (s.kind === "image" || s.kind === "rect" || s.kind === "ellipse" || s.kind === "line" || (s.kind === "text" && s.paragraphs?.some((p) => p.runs.some((r) => r.text.trim()))))) {
        s.id = `u-${part.path}-${s.id}`;
        s.editable = false;
        underlay.push(s);
      }
    }
  };
  if (attr(layout?.doc.root, "showMasterSp") !== "0" && attr(doc.root, "showMasterSp") !== "0") await decor(master);
  if (attr(doc.root, "showMasterSp") !== "0") await decor(layout);
  const transition = parseTransition(doc.root);
  if (transition) warnings.add("transitions");
  if (child(doc.root, "p:timing")) warnings.add("animations");
  const hidden = attr(doc.root, "show") === "0";
  if (hidden) warnings.add("hiddenSlides");
  let notesText: string | undefined;
  const notesRel = rels.find((r) => r.type === REL_NOTES);
  const notesPath = notesRel?.resolved;
  if (notesRel) {
    const nd = await readXml(zip, notesRel.resolved);
    if (nd) {
      const body = findAll(nd.root, "p:sp").find((s) => placeholderOf(child(s, "p:nvSpPr"))?.type === "body");
      notesText = body ? readParagraphs(child(body, "p:txBody"), theme).map((p) => p.runs.map((r) => r.text).join("")).join("\n") : undefined;

    }
  }
  const bgSrc = [doc, layout?.doc, master?.doc].find((d) => d && readBackground(d, theme) !== undefined);
  const background = bgSrc ? readBackground(bgSrc, theme) : undefined;
  const backgroundRef = bgSrc ? readBackgroundRef(bgSrc) : undefined;
  let backgroundImage: Slide["backgroundImage"];
  const blipOwner = [{ d: doc, r: rels }, { d: layout?.doc, r: layout?.rels }, { d: master?.doc, r: master?.rels }].find((x) => x.d && path(x.d.root, "p:cSld", "p:bg", "p:bgPr", "a:blipFill"));
  if (blipOwner?.d) {
    const rid = attr(find(path(blipOwner.d.root, "p:cSld", "p:bg", "p:bgPr", "a:blipFill"), "a:blip"), "r:embed");
    backgroundImage = await imageUri({ ...ctx, rels: blipOwner.r ?? [] }, rid);
  }
  const layoutName = layout ? attr(path(layout.doc.root, "p:cSld"), "name") : undefined;
  const original = new Map<string, string>();
  for (const s of shapes) original.set(s.id, snapshotOf(s));
  const anims = readSlideAnimations(doc.root, shapes);
  // Âm thanh của hiệu ứng: r:embed → part trong gói (trình chiếu đọc bằng MediaLoader).
  for (const a of anims) if (a.fx?.soundRid) {
    const rel = rels.find((r) => r.id === a.fx!.soundRid);
    if (rel && !rel.external) a.fx.soundPart = rel.resolved;
  }
  const slide: Slide = { key: slidePath, path: slidePath, hidden, layoutName, layoutPath: layout?.path, background, shapes, underlay, notesText };
  if (backgroundRef) slide.backgroundRef = backgroundRef;
  if (backgroundImage) slide.backgroundImage = backgroundImage;
  if (transition) slide.transition = transition;
  if (anims.length) slide.anims = anims;
  const part: LoadedSlidePart = { path: slidePath, doc, nodes, original, hidden, rels, slideOrig: slideSnapshot(slide), notesPath };
  return { slide, part };
}

export async function loadPptx(bytes: Uint8Array): Promise<LoadResult> {
  const zip = await openZipSafely(bytes);
  const presentation = await readXml(zip, "ppt/presentation.xml");
  if (!presentation) throw new Error("Thiếu ppt/presentation.xml");
  const { rels: presRels } = await readRels(zip, "ppt/presentation.xml");
  const sz = child(presentation.root, "p:sldSz");
  const size = { cx: Number(attr(sz, "cx") ?? 12192000), cy: Number(attr(sz, "cy") ?? 6858000) };
  const masterRel = presRels.find((r) => r.type === REL_MASTER);
  let theme = DEFAULT_THEME;
  let themePath: string | undefined;
  if (masterRel) {
    const { rels: mRels } = await readRels(zip, masterRel.resolved);
    const t = mRels.find((r) => r.type === REL_THEME);
    if (t) {
      theme = parseTheme(await readXml(zip, t.resolved));
      themePath = t.resolved;
    }
  } else {
    const t = presRels.find((r) => r.type === REL_THEME);
    if (t) {
      theme = parseTheme(await readXml(zip, t.resolved));
      themePath = t.resolved;
    }
  }
  {
    const tsRel = presRels.find((r) => r.type.endsWith("/tableStyles"));
    const tsDoc = await readXml(zip, tsRel?.resolved ?? "ppt/tableStyles.xml");
    theme = { ...theme, tableStyles: parseTableStyles(tsDoc?.root) };
  }
  // Mọi theme của các master: đổi chủ đề áp cho cả bản trình bày (mọi master), khớp với cách trình biên tập hiển thị.
  const themePaths = themePath ? [themePath] : [];
  for (const mr of presRels.filter((r) => r.type === REL_MASTER)) {
    const { rels: mRels } = await readRels(zip, mr.resolved);
    for (const t of mRels) if (t.type === REL_THEME && !themePaths.includes(t.resolved)) themePaths.push(t.resolved);
  }
  const warnings = new Set<PptxWarning>();
  const fonts = new Set<string>();
  const media = new Map<string, string>();
  const partCache = new Map<string, PartCtx | null>();
  const slides: Slide[] = [];
  const parts = new Map<string, LoadedSlidePart>();
  for (const sldId of childrenNamed(child(presentation.root, "p:sldIdLst"), "p:sldId")) {
    const rid = attr(sldId, "r:id");
    const rel = presRels.find((r) => r.id === rid && r.type === REL_SLIDE);
    if (!rel) continue;
    const res = await readSlidePart(zip, rel.resolved, theme, warnings, fonts, media, partCache);
    if (!res) continue;
    slides.push(res.slide);
    parts.set(rel.resolved, res.part);
  }
  const themeModel: ThemeModel = { name: theme.name, colors: { ...theme.colors }, major: theme.major, minor: theme.minor };
  return { deck: { size, slides, theme: themeModel }, warnings: [...warnings], fonts: [...fonts], handle: { bytes, zip, presentation, presRels, slides: parts, theme, themePath, themePaths, size: { ...size } } };
}
