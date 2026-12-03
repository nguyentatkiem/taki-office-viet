/* =====================================================================
 * Bảng tạm đối tượng dùng chung giữa các bản trình chiếu đang mở (cùng cửa sổ).
 * Dán sang bản khác: giữ diện mạo nguồn — màu/phông theo theme nguồn được ghi cứng,
 * kiểu bảng không có trong tệp đích (hoặc theme khác) được "nướng" thành nền/chữ/viền trực tiếp,
 * ảnh/biểu đồ tạo part mới trong tệp đích. Video/âm thanh không dán được sang tệp khác.
 * ===================================================================== */

import { bakeTableStyle, isBuiltinTableStyle, newAnimId, newId, themedShape, type CellBorder, type ChartModel, type Para, type Run, type Shape, type Slide, type SlideAnimation, type TableCell, type TableModel, type ThemeModel, type Transition } from "@taki/pptx-engine";

export interface ShapeClip {
  /** Mã của trình biên tập nguồn (so sánh tham chiếu). */
  source: object;
  shapes: Shape[];
  theme?: ThemeModel;
  /** Mã lần chép (ghi kèm JSON trên bảng tạm hệ thống) — dán dùng bản trong bộ nhớ chỉ khi khớp. */
  copyId?: string;
}

export interface SlideClip {
  source: object;
  slides: Slide[];
  theme?: ThemeModel;
  copyId?: string;
}

let currentSlides: SlideClip | null = null;
/** Bảng tạm slide dùng chung trong cửa sổ (mọi bản trình chiếu đang mở). */
export const slideClipboard = {
  get: (): SlideClip | null => currentSlides,
  set: (c: SlideClip | null) => {
    currentSlides = c;
  },
};

let copySeq = 0;
/** Mã duy nhất cho mỗi lần chép. */
export const newCopyId = () => `c${Date.now().toString(36)}${(copySeq++).toString(36)}${Math.random().toString(36).slice(2, 8)}`;

let current: ShapeClip | null = null;

export const shapeClipboard = {
  get: (): ShapeClip | null => current,
  set: (c: ShapeClip | null) => {
    current = c;
  },
};

const THEME_KEYS = ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];

export function themesDiffer(a: ThemeModel | undefined, b: ThemeModel | undefined): boolean {
  if (!a || !b) return !!a !== !!b;
  return a.major !== b.major || a.minor !== b.minor || THEME_KEYS.some((k) => (a.colors[k] ?? "").toUpperCase() !== (b.colors[k] ?? "").toUpperCase());
}

function stripParas(p: Para[] | undefined): Para[] | undefined {
  return p?.map((x) => ({
    ...x,
    runs: x.runs.map((r) => {
      const n = { ...r };
      delete n.colorRef;
      delete n.fontRef;
      return n;
    }),
  }));
}

/** Bỏ tham chiếu theme (giữ giá trị hex/phông đã tính theo theme nguồn). */
function stripThemeRefs(s: Shape): Shape {
  const n: Shape = { ...s };
  delete n.fillRef;
  delete n.lineRef;
  delete n.defaultColorRef;
  delete n.defaultFontRef;
  if (n.paragraphs) n.paragraphs = stripParas(n.paragraphs);
  if (n.table) n.table = { ...n.table, rows: n.table.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, paras: stripParas(c.paras) ?? c.paras })) })) };
  if (n.children) n.children = n.children.map(stripThemeRefs);
  return n;
}

/**
 * Chuẩn bị đối tượng dán sang bản trình chiếu khác.
 * `tableStyleIds`: GUID kiểu bảng định nghĩa trong tableStyles.xml của tệp đích.
 */
export function adaptForDeck(shapes: Shape[], src: ThemeModel | undefined, dst: { theme?: ThemeModel; tableStyleIds: Set<string> }): { shapes: Shape[]; skipped: number; baked: number } {
  const differ = themesDiffer(src, dst.theme);
  let skipped = 0;
  let baked = 0;
  const out: Shape[] = [];
  for (const s0 of shapes) {
    if (s0.media) {
      skipped++;
      continue;
    }
    let s = structuredClone(s0);
    if (differ && src) s = stripThemeRefs(themedShape(s, src));
    if (s.image) s.image = { dataUri: s.image.dataUri };
    if (s.chart) {
      s.chart = { ...s.chart };
      delete s.chart.target;
    }
    if (s.table?.styleInfo) {
      const st = s.table.styleInfo;
      const id = st.styleId?.toUpperCase();
      const available = !!id && (dst.tableStyleIds.has(id) || isBuiltinTableStyle(id));
      if (differ || !available) {
        s.table = bakeTableStyle(s.table);
        baked++;
      }
    }
    out.push(s);
  }
  return { shapes: out, skipped, baked };
}

/* ---------------------------------------------------------------------
 * Bảng tạm hệ thống (giữa các cửa sổ / phiên bản ứng dụng): định dạng riêng
 * application/x-taki-slides+json (ảnh nhúng base64, có giới hạn kích thước) kèm text/html + text/plain dự phòng.
 * Khi dán: dựng lại từng đối tượng theo lược đồ chặt (màu hex, giá trị liệt kê, mảng có kiểu, giới hạn kích thước),
 * không sao chép nguyên khối; bỏ mọi tham chiếu part/quan hệ ngoài (target, spId, media, placeholder) và thông tin phát fx.
 * --------------------------------------------------------------------- */

export const TAKI_CLIP_MIME = "application/x-taki-slides+json";
/** Giới hạn JSON trên bảng tạm (ký tự). */
export const CLIP_MAX_CHARS = 16 * 1024 * 1024;
/** Giới hạn HTML dự phòng được xét khi dán ảnh từ ứng dụng khác. */
export const HTML_MAX_CHARS = 12 * 1024 * 1024;
const MAX_IMAGE_CHARS = 10 * 1024 * 1024;
const MAX_SHAPES = 500;
const MAX_SLIDES = 100;
const MAX_PARAS = 5000;
const MAX_RUNS = 20000;
const MAX_TABLE = 200;
const MAX_POINTS = 10000;
/** Loại đối tượng dán được (nhóm/đối tượng khác không ghi lại được ở tệp mới → bỏ qua). */
const PASTE_KINDS = new Set(["text", "rect", "ellipse", "line", "image", "table", "chart"]);
/** Ảnh nhúng nhận được: ảnh raster (SVG không có ảnh PNG dự phòng khi lưu → không nhận). */
const IMG_URI = /^data:image\/(png|jpeg|gif|bmp|webp);base64,[A-Za-z0-9+/]+={0,2}$/;
const HEX = /^[0-9A-Fa-f]{6}$/;
const GUID = /^\{[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}\}$/;
const THEME_REF = /^(dk[12]|lt[12]|accent[1-6]|hlink|folHlink|tx[12]|bg[12])$/;
const ANIM_PRESETS = new Set(["appear", "fade", "fly", "wipe", "zoom", "pulse", "spin", "grow"]);

/** Mã của cửa sổ này (để biết bảng tạm hệ thống có phải do chính cửa sổ này ghi). */
export const CLIP_ORIGIN = `w${Math.random().toString(36).slice(2, 10)}${Date.now().toString(36)}`;

export interface SystemClip {
  v: 1;
  app: "taki-slides";
  origin: string;
  /** Mã lần chép. */
  copyId: string;
  kind: "shapes" | "slides";
  size: { cx: number; cy: number };
  /** Bản chép quá lớn: chỉ có dấu hiệu, nội dung ở bộ nhớ của cửa sổ đã chép. */
  oversize?: boolean;
  theme?: ThemeModel;
  shapes?: Shape[];
  slides?: Slide[];
}

/**
 * JSON để ghi lên bảng tạm. Vượt giới hạn → chỉ ghi dấu hiệu (oversize, mã lần chép): dán ở cửa sổ đã chép dùng bản trong bộ nhớ,
 * nơi khác báo không dán được (không rơi xuống ảnh HTML).
 */
export function encodeSystemClip(c: { kind: "shapes" | "slides"; size: { cx: number; cy: number }; copyId: string; theme?: ThemeModel; shapes?: Shape[]; slides?: Slide[] }): { json: string; oversize: boolean } {
  const head = { v: 1 as const, app: "taki-slides" as const, origin: CLIP_ORIGIN, copyId: c.copyId, kind: c.kind, size: c.size };
  const strip = (s: Shape): Shape => {
    const n = structuredClone(s);
    delete n.spId;
    delete n.placeholder;
    if (n.image) n.image = { dataUri: n.image.dataUri };
    if (n.chart) delete n.chart.target;
    return n;
  };
  const ok = (s: Shape) => !s.media && s.editable && PASTE_KINDS.has(s.kind);
  const body: SystemClip = {
    ...head,
    ...(c.theme ? { theme: c.theme } : {}),
    ...(c.shapes ? { shapes: c.shapes.filter(ok).map(strip) } : {}),
    ...(c.slides ? { slides: c.slides.map((sl) => ({ ...slideForClip(sl), shapes: sl.shapes.filter(ok).map(strip) })) } : {}),
  };
  const json = JSON.stringify(body);
  return json.length > CLIP_MAX_CHARS ? { json: JSON.stringify({ ...head, oversize: true }), oversize: true } : { json, oversize: false };
}

function slideForClip(sl: Slide): Slide {
  const n: Slide = { key: sl.key, path: null, hidden: sl.hidden, shapes: [] };
  if (sl.layoutName) n.layoutName = sl.layoutName;
  if (sl.background) n.background = sl.background;
  if (sl.backgroundImage) n.backgroundImage = { dataUri: sl.backgroundImage.dataUri };
  if (sl.transition) n.transition = sl.transition;
  if (sl.notesText) n.notesText = sl.notesText;
  // Chỉ giữ hiệu ứng dựng lại được (hiệu ứng giữ nguyên XML tham chiếu mã hình/quan hệ của tệp nguồn).
  const anims = sl.anims?.filter((a) => a.preset).map(({ fx: _fx, raw: _raw, label: _l, ...a }) => a);
  if (anims?.length) n.anims = anims;
  return n;
}

/* ---------- Lược đồ chặt: mỗi hàm dựng đối tượng MỚI chỉ với trường hợp lệ; sai kiểu → ném Bad ---------- */

class Bad extends Error {}
const fail = (why: string): never => {
  throw new Bad(why);
};
const isObj = (v: unknown): v is Record<string, unknown> => !!v && typeof v === "object" && !Array.isArray(v);
const obj = (v: unknown): Record<string, unknown> => (isObj(v) ? v : fail("object"));
const arr = (v: unknown, max: number): unknown[] => (Array.isArray(v) && v.length <= max ? v : fail("array"));
const num = (v: unknown, lo: number, hi: number): number => (typeof v === "number" && Number.isFinite(v) && v >= lo && v <= hi ? v : fail("number"));
const int = (v: unknown, lo: number, hi: number): number => (Number.isInteger(v) ? num(v, lo, hi) : fail("int"));
const str = (v: unknown, max: number): string => (typeof v === "string" && v.length <= max ? v : fail("string"));
const bool = (v: unknown): boolean => (typeof v === "boolean" ? v : fail("bool"));
const hex = (v: unknown): string => (typeof v === "string" && HEX.test(v) ? v.toUpperCase() : fail("hex"));
const oneOf = <T extends string>(v: unknown, set: readonly T[]): T => (set.includes(v as T) ? (v as T) : fail("enum"));
/** Tên phông: không ký tự điều khiển/ngoặc/dấu chấm phẩy. */
const font = (v: unknown): string => {
  const f = str(v, 120);
  return /^[^\u0000-\u001f<>{};"\\]*$/.test(f) ? f : fail("font");
};
/** Gán trường tùy chọn: chỉ khi có mặt (undefined bỏ qua). */
function opt<T>(o: Record<string, unknown>, k: string, out: Record<string, unknown>, f: (v: unknown) => T) {
  if (o[k] !== undefined) out[k] = f(o[k]);
}

function cleanRun(v: unknown): Run {
  const o = obj(v);
  const r: Record<string, unknown> = { text: str(o.text, 100_000) };
  for (const k of ["b", "i", "u", "strike"]) opt(o, k, r, bool);
  opt(o, "highlight", r, hex);
  opt(o, "sz", r, (x) => num(x, 1, 4000));
  opt(o, "color", r, hex);
  opt(o, "font", r, font);
  opt(o, "colorRef", r, (x) => (THEME_REF.test(str(x, 20)) ? x : fail("ref")));
  opt(o, "fontRef", r, (x) => oneOf(x, ["+mj", "+mn"] as const));
  return r as unknown as Run;
}

function cleanParas(v: unknown, count: { runs: number }): Para[] {
  return arr(v, MAX_PARAS).map((pv) => {
    const o = obj(pv);
    const runs = arr(o.runs, MAX_RUNS);
    count.runs += runs.length;
    if (count.runs > MAX_RUNS) fail("runs");
    const p: Record<string, unknown> = { runs: runs.map(cleanRun) };
    opt(o, "align", p, (x) => oneOf(x, ["l", "ctr", "r", "just"] as const));
    opt(o, "bullet", p, (x) => (x === "num" ? "num" : bool(x)));
    opt(o, "level", p, (x) => int(x, 0, 8));
    opt(o, "lineSpacing", p, (x) => num(x, 0, 10));
    opt(o, "spaceBefore", p, (x) => num(x, 0, 2000));
    opt(o, "spaceAfter", p, (x) => num(x, 0, 2000));
    return p as unknown as Para;
  });
}

const SIDES = ["l", "r", "t", "b"] as const;
function cleanBorder(v: unknown): CellBorder {
  const o = obj(v);
  return { color: hex(o.color), width: num(o.width, 0, 1_000_000) };
}
function cleanBorders(v: unknown, allowNull: boolean): Record<string, CellBorder | null> {
  const o = obj(v);
  const out: Record<string, CellBorder | null> = {};
  for (const k of SIDES) if (o[k] !== undefined) out[k] = o[k] === null && allowNull ? null : cleanBorder(o[k]);
  return out;
}

function cleanTable(v: unknown, count: { runs: number }): TableModel {
  const o = obj(v);
  const cols = arr(o.cols, MAX_TABLE).map((c) => num(c, 0, 1e9));
  if (!cols.length) fail("cols");
  const rows = arr(o.rows, MAX_TABLE).map((rv) => {
    const r = obj(rv);
    const cells = arr(r.cells, MAX_TABLE);
    if (cells.length !== cols.length) fail("cells");
    return {
      h: num(r.h, 0, 1e9),
      cells: cells.map((cv) => {
        const c = obj(cv);
        const out: Record<string, unknown> = { paras: cleanParas(c.paras, count) };
        opt(c, "fill", out, (x) => (x === null ? null : hex(x)));
        opt(c, "styleFill", out, hex);
        opt(c, "styleColor", out, hex);
        opt(c, "styleBold", out, bool);
        opt(c, "styleItalic", out, bool);
        opt(c, "styleBorders", out, (x) => cleanBorders(x, false));
        opt(c, "span", out, (x) => int(x, 1, MAX_TABLE));
        opt(c, "rowSpan", out, (x) => int(x, 1, MAX_TABLE));
        opt(c, "merged", out, bool);
        opt(c, "anchor", out, (x) => oneOf(x, ["t", "ctr", "b"] as const));
        opt(c, "borders", out, (x) => cleanBorders(x, true));
        return out as unknown as TableCell;
      }),
    };
  });
  if (!rows.length) fail("rows");
  const t: TableModel = { cols, rows };
  if (o.styleInfo !== undefined) {
    const si = obj(o.styleInfo);
    const info: Record<string, unknown> = { firstRow: bool(si.firstRow), bandRow: bool(si.bandRow), accent: hex(si.accent) };
    for (const k of ["firstCol", "lastRow", "lastCol", "bandCol"]) opt(si, k, info, bool);
    opt(si, "styleId", info, (x) => (GUID.test(str(x, 40)) ? (x as string).toUpperCase() : fail("guid")));
    opt(si, "colors", info, (x) => Object.fromEntries(Object.entries(obj(x)).slice(0, 40).map(([k, c]) => [THEME_REF.test(k) ? k : fail("key"), hex(c)])));
    // Định nghĩa kiểu (def) không nhận từ bảng tạm: màu hiển thị đã có ở styleFill/styleColor/styleBorders từng ô.
    t.styleInfo = info as TableModel["styleInfo"];
  }
  return t;
}

function cleanChart(v: unknown): ChartModel {
  const o = obj(v);
  if (o.readOnlyReason !== undefined) fail("readonly chart");
  const categories = arr(o.categories, MAX_POINTS).map((c) => str(c, 1000));
  const series = arr(o.series, 255).map((sv) => {
    const so = obj(sv);
    const s: Record<string, unknown> = { name: str(so.name, 1000), values: arr(so.values, MAX_POINTS).map((x) => (x === null ? null : num(x, -1e300, 1e300))) };
    opt(so, "color", s, hex);
    return s as unknown as ChartModel["series"][number];
  });
  const c: Record<string, unknown> = { type: oneOf(o.type, ["col", "bar", "line", "pie", "area"] as const), categories, series };
  opt(o, "title", c, (x) => str(x, 1000));
  opt(o, "showLabels", c, bool);
  opt(o, "showLegend", c, bool);
  return c as unknown as ChartModel;
}

/** Dựng lại một đối tượng từ bảng tạm. "skip": loại không dán được (nhóm, đối tượng khác, video); ném Bad nếu sai lược đồ. */
function cleanShape(v: unknown, count: { n: number; runs: number }): Shape | "skip" {
  const o = obj(v);
  if (++count.n > MAX_SHAPES) fail("too many");
  if (o.editable !== true || o.media !== undefined || !PASTE_KINDS.has(o.kind as string)) return "skip";
  const s: Record<string, unknown> = {
    id: str(o.id, 200),
    kind: o.kind,
    name: o.name === undefined ? "" : str(o.name, 1000),
    x: num(o.x, -1e10, 1e10),
    y: num(o.y, -1e10, 1e10),
    w: num(o.w, 0, 1e10),
    h: num(o.h, 0, 1e10),
    rot: o.rot === undefined ? 0 : num(o.rot, -1e6, 1e6),
    editable: true,
  };
  opt(o, "flipH", s, bool);
  opt(o, "flipV", s, bool);
  opt(o, "fill", s, (x) => (x === null ? null : hex(x)));
  opt(o, "line", s, (x) => (x === null ? null : cleanBorder(x)));
  opt(o, "paragraphs", s, (x) => cleanParas(x, count));
  opt(o, "anchor", s, (x) => oneOf(x, ["t", "ctr", "b"] as const));
  opt(o, "defaultSz", s, (x) => num(x, 1, 4000));
  opt(o, "defaultColor", s, hex);
  opt(o, "defaultFont", s, font);
  opt(o, "fillRef", s, (x) => (THEME_REF.test(str(x, 20)) ? x : fail("ref")));
  opt(o, "lineRef", s, (x) => (THEME_REF.test(str(x, 20)) ? x : fail("ref")));
  opt(o, "defaultColorRef", s, (x) => (THEME_REF.test(str(x, 20)) ? x : fail("ref")));
  opt(o, "defaultFontRef", s, (x) => oneOf(x, ["+mj", "+mn"] as const));
  if (o.image !== undefined) {
    const uri = str(obj(o.image).dataUri, MAX_IMAGE_CHARS);
    s.image = { dataUri: IMG_URI.test(uri) ? uri : fail("image") };
  }
  if (s.kind === "image" && !s.image) fail("image");
  if (o.table !== undefined) s.table = cleanTable(o.table, count);
  if (s.kind === "table" && !s.table) fail("table");
  if (o.chart !== undefined) s.chart = cleanChart(o.chart);
  if (s.kind === "chart" && !s.chart) fail("chart");
  return s as unknown as Shape;
}

function cleanTransition(v: unknown): Transition {
  const o = obj(v);
  const t: Record<string, unknown> = { type: oneOf(o.type, ["none", "fade", "push", "wipe", "split", "cover"] as const), duration: num(o.duration, 0, 60_000) };
  opt(o, "dir", t, (x) => oneOf(x, ["l", "r", "u", "d"] as const));
  return t as unknown as Transition;
}

/** Hiệu ứng dán: chỉ mẫu dựng lại được, giá trị liệt kê hợp lệ, đoạn trong phạm vi; bỏ fx/raw. Hiệu ứng không hợp lệ bị bỏ. */
function cleanAnims(v: unknown, shapes: Shape[]): SlideAnimation[] {
  const byId = new Map(shapes.map((x) => [x.id, x]));
  const out: SlideAnimation[] = [];
  for (const av of arr(v, 1000)) {
    try {
      const o = obj(av);
      const target = byId.get(str(o.target, 200));
      if (!target || !ANIM_PRESETS.has(o.preset as string)) continue;
      const a: Record<string, unknown> = {
        id: newAnimId(),
        target: target.id,
        cls: oneOf(o.cls, ["entr", "emph", "exit"] as const),
        preset: o.preset,
        trigger: oneOf(o.trigger, ["click", "with", "after"] as const),
        duration: num(o.duration, 0, 60_000),
        delay: num(o.delay, 0, 600_000),
      };
      opt(o, "dir", a, (x) => oneOf(x, ["t", "b", "l", "r"] as const));
      if (o.para !== undefined) a.para = int(o.para, 0, Math.max(0, (target.paragraphs?.length ?? 0) - 1));
      if (o.iterate !== undefined) {
        const it = obj(o.iterate);
        const n: Record<string, unknown> = { type: oneOf(it.type, ["wd", "lt"] as const) };
        if (it.ms !== undefined) n.ms = num(it.ms, 0, 60_000);
        else if (it.pct !== undefined) n.pct = num(it.pct, 0, 1);
        a.iterate = n;
      }
      if (o.onShape !== undefined) {
        const on = byId.get(str(o.onShape, 200));
        if (!on) continue;
        a.onShape = on.id;
      }
      out.push(a as unknown as SlideAnimation);
    } catch (e) {
      if (!(e instanceof Bad)) throw e;
    }
  }
  return out;
}

function cleanSlide(v: unknown, count: { n: number; runs: number }): { slide: Slide; skipped: number } {
  const o = obj(v);
  let skipped = 0;
  const shapes: Shape[] = [];
  for (const sv of arr(o.shapes, MAX_SHAPES)) {
    const c = cleanShape(sv, count);
    if (c === "skip") skipped++;
    else shapes.push(c);
  }
  const n: Slide = { key: newId("slide"), path: null, hidden: o.hidden === true, shapes };
  if (o.layoutName !== undefined) n.layoutName = str(o.layoutName, 500);
  if (o.background !== undefined) n.background = hex(o.background);
  if (o.backgroundImage !== undefined) {
    const uri = str(obj(o.backgroundImage).dataUri, MAX_IMAGE_CHARS);
    n.backgroundImage = { dataUri: IMG_URI.test(uri) ? uri : fail("image") };
  }
  if (o.transition !== undefined) n.transition = cleanTransition(o.transition);
  if (o.notesText !== undefined) n.notesText = str(o.notesText, 1_000_000);
  if (o.anims !== undefined) {
    const anims = cleanAnims(o.anims, shapes);
    if (anims.length) n.anims = anims;
  }
  return { slide: n, skipped };
}

export type DecodeResult = { ok: true; clip: SystemClip; skipped: number } | { ok: false; reason: string };

/** Đọc bảng tạm hệ thống: kiểm lược đồ chặt, giới hạn, dựng lại đối tượng sạch. Không bao giờ ném lỗi. */
export function decodeSystemClip(text: string): DecodeResult {
  if (!text || text.length > CLIP_MAX_CHARS) return { ok: false, reason: "Nội dung bảng tạm quá lớn." };
  let raw: unknown;
  try {
    raw = JSON.parse(text);
  } catch {
    return { ok: false, reason: "Dữ liệu bảng tạm hỏng." };
  }
  const unsupported = { ok: false as const, reason: "Định dạng bảng tạm không hỗ trợ." };
  try {
    const o = obj(raw);
    if (o.v !== 1 || o.app !== "taki-slides" || (o.kind !== "shapes" && o.kind !== "slides")) return unsupported;
    const size = obj(o.size);
    const clip: SystemClip = { v: 1, app: "taki-slides", origin: str(o.origin, 100), copyId: o.copyId === undefined ? "" : str(o.copyId, 100), kind: o.kind, size: { cx: num(size.cx, 1, 1e10), cy: num(size.cy, 1, 1e10) } };
    if (o.oversize === true) return { ok: true, clip: { ...clip, oversize: true }, skipped: 0 };
    if (o.theme !== undefined) {
      const th = obj(o.theme);
      clip.theme = { major: font(th.major), minor: font(th.minor), colors: Object.fromEntries(Object.entries(obj(th.colors)).slice(0, 40).filter(([k, c]) => THEME_REF.test(k) && typeof c === "string" && HEX.test(c))) } as ThemeModel;
    }
    const count = { n: 0, runs: 0 };
    let skipped = 0;
    if (o.kind === "shapes") {
      clip.shapes = [];
      for (const sv of arr(o.shapes, MAX_SHAPES)) {
        const c = cleanShape(sv, count);
        if (c === "skip") skipped++;
        else clip.shapes.push(c);
      }
    } else {
      clip.slides = arr(o.slides, MAX_SLIDES).map((sv) => {
        const r = cleanSlide(sv, count);
        skipped += r.skipped;
        return r.slide;
      });
    }
    return { ok: true, clip, skipped };
  } catch (e) {
    if (e instanceof Bad) return { ok: false, reason: count0(e) };
    // RangeError (JSON lồng quá sâu…) hay lỗi bất ngờ: từ chối, không làm hỏng trình biên tập.
    return unsupported;
  }
}
const count0 = (e: Bad) => (e.message === "too many" ? "Quá nhiều đối tượng trên bảng tạm." : "Dữ liệu trên bảng tạm không hợp lệ.");

/** Đổi mã đối tượng (tránh trùng) và ánh xạ đích hiệu ứng theo. */
export function refreshIds(slide: Slide): Slide {
  const map = new Map<string, string>();
  const walk = (s: Shape): Shape => {
    const id = newId("sh");
    map.set(s.id, id);
    return { ...s, id, ...(s.children ? { children: s.children.map(walk) } : {}) };
  };
  const shapes = slide.shapes.map(walk);
  const anims = slide.anims?.map((a) => ({ ...a, id: newAnimId(), target: map.get(a.target) ?? a.target, ...(a.onShape ? { onShape: map.get(a.onShape) ?? a.onShape } : {}) }));
  return { ...slide, shapes, ...(anims ? { anims } : {}) };
}

/**
 * Ảnh dán từ ứng dụng khác (PowerPoint/trình duyệt…) qua HTML: ảnh data: đầu tiên.
 * Quét tuyến tính có giới hạn (không dùng biểu thức chính quy quay lui trên HTML lớn); ảnh http(s)/file không được tải.
 */
export function imageFromHtml(html: string): string | null {
  if (!html || html.length > HTML_MAX_CHARS) return null;
  const lower = html.toLowerCase();
  let at = 0;
  for (let guard = 0; guard < 10_000; guard++) {
    const tag = lower.indexOf("<img", at);
    if (tag < 0) return null;
    // Kết thúc thẻ: dấu ">" đầu tiên NGOÀI giá trị thuộc tính có nháy (Chromium không thoát ">" trong thuộc tính).
    // Đồng thời ghi lại vị trí thuộc tính "src" đứng riêng (không phải data-src…) ở ngoài nháy.
    let end = -1;
    let src = -1;
    let quote = "";
    for (let i = tag + 4; i < lower.length; i++) {
      const ch = lower[i];
      if (quote) {
        if (ch === quote) quote = "";
      } else if (ch === '"' || ch === "'") quote = ch;
      else if (ch === ">") {
        end = i;
        break;
      } else if (src < 0 && ch === "s" && lower.startsWith("src", i) && /[\s"'/]/.test(lower[i - 1]) && /[\s=]/.test(lower[i + 3] ?? "")) src = i;
    }
    if (end < 0) return null;
    at = end + 1;
    if (src < 0) continue;
    let k = src + 3;
    while (k < end && /\s/.test(html[k])) k++;
    if (html[k] !== "=") continue;
    k++;
    while (k < end && /\s/.test(html[k])) k++;
    const q = html[k];
    if (q !== '"' && q !== "'") continue;
    const close = html.indexOf(q, k + 1);
    if (close < 0 || close > end || close - k > MAX_IMAGE_CHARS + 64) continue;
    const uri = html.slice(k + 1, close).replace(/\s+/g, "");
    return IMG_URI.test(uri) ? uri : null;
  }
  return null;
}
