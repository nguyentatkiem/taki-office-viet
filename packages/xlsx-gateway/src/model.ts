/** Mô hình workbook độc lập với thư viện I/O (Node + trình duyệt, không DOM). */

export type CellValue = string | number | boolean | Date | null;
/** s chuỗi · n số · b logic · d ngày · e lỗi · f (dự phòng) — t mô tả kiểu của v; công thức nằm ở `f`. */
export type CellType = "s" | "n" | "b" | "d" | "e" | "f";

export interface CellStyle {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  color?: string; // #RRGGBB
  fill?: string; // #RRGGBB
  align?: "left" | "center" | "right";
  fontSize?: number;
  font?: string;
  valign?: "top" | "middle" | "bottom";
  wrap?: boolean;
  border?: CellBorder;
}

export type BorderLine = "thin" | "medium" | "thick" | "double" | "dotted" | "dashed";
export interface CellBorder {
  top?: BorderLine;
  bottom?: BorderLine;
  left?: BorderLine;
  right?: BorderLine;
}

/* ---------- Biểu đồ (XLS-07) ---------- */

export type ChartType = "col" | "bar" | "line" | "pie" | "area" | "scatter" | "combo";
export interface CellPos {
  r: number;
  c: number;
}
export interface ChartSeriesCache {
  name: string;
  cats: (string | number)[];
  vals: (number | null)[];
}
/** Phần phụ thuộc của biểu đồ gốc. data: chuỗi XML, hoặc base64 khi b64 (vd. workbook nhúng, ảnh). */
export interface ChartSrcPart {
  rel: string;
  type: string;
  target: string;
  data: string;
  b64?: boolean;
  contentType: string;
  /** Quan hệ của chính phần này (vd. userShapes → ảnh), một cấp. */
  nested?: ChartSrcPart[];
}

export interface ChartModel {
  id: string;
  type: ChartType;
  title?: string;
  showLabels: boolean;
  showGrid: boolean;
  showLegend: boolean;
  /** Vùng nguồn A1, có thể kèm tên sheet ("'Doanh thu'!A1:D5"); rỗng nếu biểu đồ gốc không suy ra được vùng. */
  source: string;
  /** true: mỗi cột là một chuỗi số liệu (hàng đầu là tên); false: mỗi hàng. */
  seriesByCol: boolean;
  anchor: { from: CellPos; to: CellPos };
  /** XML phần biểu đồ gốc — ghi nguyên văn nếu người dùng không sửa biểu đồ này. */
  srcXml?: string;
  /** Các phần phụ thuộc của biểu đồ gốc (style/colors…): đường dẫn tương đối → nội dung. */
  srcParts?: ChartSrcPart[];
  /** Neo gốc (twoCellAnchor) — ghi lại nguyên văn khi biểu đồ không di chuyển. */
  srcAnchorXml?: string;
  /** Dữ liệu đệm đọc từ tệp (dùng khi không suy ra được vùng nguồn). */
  cache?: ChartSeriesCache[];
  /** Đã sửa trong phiên → dựng lại XML. */
  dirty?: boolean;
  moved?: boolean;
}

/* ---------- Định dạng có điều kiện ---------- */

export type CfKind = "gt" | "lt" | "ge" | "le" | "between" | "eq" | "ne" | "dup" | "unique" | "top" | "bottom" | "text" | "scale2" | "scale3" | "dataBar" | "iconSet" | "raw";
/** Mốc giá trị của thanh dữ liệu / bộ biểu tượng (cfvo). */
export interface CfValue {
  type: "min" | "max" | "num" | "percent" | "percentile" | "formula" | "autoMin" | "autoMax";
  value?: number | string;
  /** Biểu tượng: so sánh ≥ (mặc định) hay >. */
  gte?: boolean;
}
export interface CfDataBar {
  color: string;
  gradient: boolean;
  border?: boolean;
  borderColor?: string;
  /** Màu thanh âm (không có = cùng màu thanh dương). */
  negColor?: string;
  axis: "auto" | "middle" | "none";
  axisColor?: string;
  min: CfValue;
  max: CfValue;
  /** Ẩn giá trị, chỉ hiện thanh. */
  hideValue?: boolean;
  direction?: "leftToRight" | "rightToLeft" | "context";
}
export interface CfIconSet {
  /** Tên bộ theo Excel: 3TrafficLights1, 3Arrows, 4Rating, 5Quarters… */
  set: string;
  cfvo: CfValue[];
  reverse?: boolean;
  hideValue?: boolean;
}
export interface CfRule {
  ref: string;
  kind: CfKind;
  /** Hằng số so sánh (gt/lt/between…), N của top/bottom, chuỗi của text. */
  values: (number | string)[];
  percent?: boolean;
  /** Định dạng áp khi thỏa (không dùng cho thang màu). */
  fill?: string;
  color?: string;
  bold?: boolean;
  /** Thang màu: 2 hoặc 3 màu (min → [mid] → max). */
  colors?: string[];
  /** Thang màu: mốc min/[mid]/max (mặc định min / percentile 50 / max). */
  scaleCfvo?: CfValue[];
  bar?: CfDataBar;
  icons?: CfIconSet;
  /** Ưu tiên gốc trong tệp (nhỏ = trước). Danh sách quy tắc luôn theo thứ tự ưu tiên. */
  priority?: number;
  /** Dừng xét các quy tắc sau nếu quy tắc này thỏa. */
  stopIfTrue?: boolean;
  /** Quy tắc ExcelJS gốc (giữ nguyên khi không sửa / không hiểu). */
  raw?: unknown;
}

/* ---------- Xác thực dữ liệu ---------- */

export type DvType = "list" | "whole" | "decimal" | "date" | "textLength" | "custom";
export interface DvRule {
  ref: string;
  type: DvType;
  operator?: "between" | "notBetween" | "equal" | "notEqual" | "greaterThan" | "lessThan" | "greaterThanOrEqual" | "lessThanOrEqual";
  formulae: (string | number | Date)[];
  allowBlank?: boolean;
  showErrorMessage?: boolean;
  errorTitle?: string;
  error?: string;
  prompt?: string;
  /** Loại gốc ExcelJS khi không phải loại hỗ trợ (giữ nguyên khi ghi). */
  rawType?: string;
}

/** Điều kiện lọc cột lưu vào AutoFilter của tệp. */
export interface FilterColumnModel {
  values: string[] | null;
  contains?: string;
}

export interface CellModel {
  v: CellValue;
  /** Công thức không có dấu "=". */
  f?: string;
  /** Giá trị đã tính đọc từ tệp (cache). */
  cached?: CellValue;
  t: CellType;
  numFmt?: string;
  style?: CellStyle;
  /** Công thức dùng hàm chưa hỗ trợ: giữ cache, chưa tính lại. */
  stale?: boolean;
  /** Style đã đổi trong phiên → ghi lại khi lưu. */
  styleChanged?: boolean;
  /** Chữ ký giá trị lúc tải (ô không công thức) — ô không đổi thì giữ nguyên giá trị gốc khi lưu. */
  src?: string;
}

export type StructuralOp = { kind: "rows" | "cols"; at: number; delta: number };

export interface SheetModel {
  name: string;
  state: "visible" | "hidden" | "veryHidden";
  protected: boolean;
  cells: Map<string, CellModel>;
  rowCount: number;
  colCount: number;
  /** Độ rộng cột theo px (chỉ cột khác mặc định). */
  colWidths: Record<number, number>;
  rowHeights: Record<number, number>;
  frozen: { rows: number; cols: number };
  merges: string[];
  /** Vùng gộp gốc khi tải (để biết gộp/tách nào cần ghi). */
  sourceMerges?: string[];
  autoFilter?: string;
  /** id worksheet trong tệp gốc (ExcelJS) để ghi ngược. */
  sourceId?: number;
  /** Thao tác chèn/xóa hàng cột chờ phát lại khi lưu. */
  ops: StructuralOp[];
  /** Sheet nhân bản từ sheet nguồn (sourceId) — chép style khi lưu. */
  duplicateOf?: number;
  colWidthsChanged?: boolean;
  charts?: ChartModel[];
  condFormats?: CfRule[];
  cfChanged?: boolean;
  validations?: DvRule[];
  dvChanged?: boolean;
  /** Điều kiện lọc theo cột (chỉ số cột tuyệt đối). */
  filterCols?: Record<number, FilterColumnModel>;
  /** Hàng bị ẩn do lọc (ghi hidden vào tệp). */
  filterHidden?: number[];
  autoFilterChanged?: boolean;
  /** PivotTable đặt trên sheet này (XLS-10). */
  pivots?: import("./pivot").PivotModel[];
}

export interface WorkbookModel {
  sheets: SheetModel[];
  activeSheet: number;
  /** Tên được định nghĩa: tên viết thường → "Sheet!$A$1:$B$2". */
  names?: Record<string, string>;
  /** Tên hiển thị (giữ hoa/thường) theo khóa viết thường. */
  nameDisplay?: Record<string, string>;
  /** Tên đơn vùng có trong tệp lúc tải (được quản lý; tên khác như _xlnm giữ nguyên). */
  namesLoaded?: string[];
  namesChanged?: boolean;
  /** Liên kết tới workbook ngoài (đường dẫn đích). */
  externalLinks?: string[];
}

export const DEFAULT_COL_PX = 88;
export const DEFAULT_ROW_PX = 22;

export const key = (r: number, c: number) => `${r},${c}`;
export function parseKey(k: string): [number, number] {
  const i = k.indexOf(",");
  return [Number(k.slice(0, i)), Number(k.slice(i + 1))];
}

export function colName(c: number): string {
  let s = "";
  let n = c + 1;
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export function colIndex(name: string): number {
  let n = 0;
  for (const ch of name.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

export function a1(r: number, c: number): string {
  return `${colName(c)}${r + 1}`;
}

/** "B12" → [11, 1]; trả null nếu sai. */
export function parseA1(ref: string): [number, number] | null {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/.exec(ref.trim());
  if (!m) return null;
  const r = Number(m[2]) - 1;
  const c = colIndex(m[1]);
  if (r < 0 || c < 0 || c > 16383 || r > 1048575) return null;
  return [r, c];
}

export interface Range {
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}

export function normRange(r: Range): Range {
  return { r1: Math.min(r.r1, r.r2), c1: Math.min(r.c1, r.c2), r2: Math.max(r.r1, r.r2), c2: Math.max(r.c1, r.c2) };
}

export function rangeA1(r: Range): string {
  const n = normRange(r);
  return n.r1 === n.r2 && n.c1 === n.c2 ? a1(n.r1, n.c1) : `${a1(n.r1, n.c1)}:${a1(n.r2, n.c2)}`;
}

export function parseRangeA1(s: string): Range | null {
  const parts = s.trim().split(":");
  const a = parseA1(parts[0]);
  if (!a) return null;
  const b = parts[1] ? parseA1(parts[1]) : a;
  if (!b) return null;
  return normRange({ r1: a[0], c1: a[1], r2: b[0], c2: b[1] });
}

export function newSheet(name: string): SheetModel {
  return { name, state: "visible", protected: false, cells: new Map(), rowCount: 100, colCount: 26, colWidths: {}, rowHeights: {}, frozen: { rows: 0, cols: 0 }, merges: [], ops: [] };
}

export function newWorkbook(): WorkbookModel {
  return { sheets: [newSheet("Trang tính 1")], activeSheet: 0 };
}

/**
 * Tên sheet trong công thức: không cần nháy chỉ khi là định danh ASCII đơn giản, không trông như ô A1
 * (A1, XFD1048576), ô R1C1 (R1C1, RC, R2, C3), không phải TRUE/FALSE.
 */
export function quoteSheet(name: string): string {
  const plain = /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name)
    && !/^[A-Za-z]{1,3}\d+$/.test(name)
    && !/^(R(\d*)?C?(\d*)?|C\d*)$/i.test(name)
    && !/^(true|false)$/i.test(name);
  return plain ? name : `'${name.replace(/'/g, "''")}'`;
}

export function cloneCell(c: CellModel): CellModel {
  return { ...c, style: c.style ? { ...c.style } : undefined };
}

export function typeOf(v: CellValue): CellType {
  if (v instanceof Date) return "d";
  if (typeof v === "number") return "n";
  if (typeof v === "boolean") return "b";
  return "s";
}

/** Tên sheet hợp lệ theo Excel (≤31 ký tự, không : \ / ? * [ ]), không trùng. */
export function validSheetName(name: string, existing: string[]): string | null {
  const n = name.trim();
  if (!n || n.length > 31) return "length";
  if (/[:\\/?*[\]]/.test(n) || n.startsWith("'") || n.endsWith("'")) return "chars";
  if (existing.some((e) => e.toLowerCase() === n.toLowerCase())) return "duplicate";
  return null;
}

export function uniqueSheetName(base: string, existing: string[]): string {
  if (!existing.some((e) => e.toLowerCase() === base.toLowerCase())) return base;
  for (let i = 2; ; i++) {
    const n = `${base.slice(0, 27)} (${i})`;
    if (!existing.some((e) => e.toLowerCase() === n.toLowerCase())) return n;
  }
}

/** Kích thước dữ liệu thực (hàng/cột cuối có ô). */
export function usedExtent(s: SheetModel): { rows: number; cols: number } {
  let rows = 0;
  let cols = 0;
  for (const k of s.cells.keys()) {
    const [r, c] = parseKey(k);
    if (r + 1 > rows) rows = r + 1;
    if (c + 1 > cols) cols = c + 1;
  }
  return { rows, cols };
}
