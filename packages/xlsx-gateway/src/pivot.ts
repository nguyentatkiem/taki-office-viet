/**
 * PivotTable (XLS-10): tính toán, bố cục ô, ghi phần OOXML thật (pivotCacheDefinition/Records + pivotTable),
 * đọc PivotTable có sẵn trong tệp (sửa được nếu thuộc phạm vi hỗ trợ; còn lại giữ nguyên văn, chỉ xem).
 *
 * Bố cục dạng bảng (tabular, compact=0 outline=0) giống Excel: mỗi trường hàng một cột nhãn, tổng phụ ở cuối nhóm,
 * trường “Giá trị” (nhiều trường giá trị) đặt ở cột. Ô kết quả cũng được ghi vào trang tính, nên trình đọc không
 * làm mới vẫn thấy số; tệp đặt refreshOnLoad để Excel tính lại khi mở.
 */
import { evalCalc, parseCalcFormula, calcToString, type CalcNode } from "./pivot-calc";
import JSZip from "jszip";
import { addOverride, attrOf, nextRid, parseRels, parseSourceRef, relsPath, relsXml, resolvePath, sheetPathsOf, xmlEsc, type Rel } from "./charts";
import { dateToSerial, formatValue } from "./format";
import { a1, key, quoteSheet, rangeA1, type CellModel, type CellStyle, type CellValue, type Range, type SheetModel, type WorkbookModel } from "./model";

export type PivotAgg = "sum" | "count" | "average" | "min" | "max";
export type PivotDateGroup = "years" | "quarters" | "months";

/** Hiển thị giá trị dạng (showDataAs của Excel). */
export type PivotShowAsType = "percentOfTotal" | "percentOfRow" | "percentOfCol" | "difference" | "percentDiff" | "runTotal";
export interface PivotShowAs {
  type: PivotShowAsType;
  /** Trường gốc (chỉ số cột nguồn) — với chênh lệch / cộng dồn; phải nằm ở Hàng hoặc Cột. */
  baseField?: number;
  /** Mục gốc (chênh lệch): "prev" | "next" | khóa mục. */
  baseItem?: string;
}
export const PIVOT_SHOWAS_LABEL: Record<PivotShowAsType, string> = {
  percentOfTotal: "% của tổng chung",
  percentOfRow: "% của tổng hàng",
  percentOfCol: "% của tổng cột",
  difference: "Chênh lệch so với",
  percentDiff: "% chênh lệch so với",
  runTotal: "Cộng dồn theo",
};
/** Trường tính toán: công thức trên tên trường nguồn (vd. Tiền/SL). */
export interface PivotCalcField {
  name: string;
  formula: string;
}

export interface PivotValueField {
  /** Chỉ số cột trong vùng nguồn (0 = cột đầu). Bỏ qua khi `calc` có giá trị. */
  field: number;
  /** Trường tính toán (chỉ số trong PivotModel.calcFields) — luôn tổng hợp kiểu Tổng, như Excel. */
  calc?: number;
  agg: PivotAgg;
  showAs?: PivotShowAs;
  /** Tên hiển thị (mặc định “Tổng <cột>”). */
  name?: string;
  numFmt?: string;
}
export interface PivotFilterField {
  field: number;
  /** Chọn đúng một mục (pageField item); null = không chọn riêng. Mục không còn → coi như tất cả (như Excel). */
  include: string[] | null;
  /** Nhiều mục: khóa mục bị ẩn (h="1"). Mục mới xuất hiện sau khi làm mới được hiện, như Excel. */
  exclude?: string[];
}
export interface PivotSort {
  by: "label" | "value";
  dir: "asc" | "desc";
}
/** Phần gốc của PivotTable đọc từ tệp — ghi nguyên văn khi người dùng không sửa. */
export interface PivotSrc {
  tableXml: string;
  cacheXml: string;
  recordsXml?: string;
  /** Đường dẫn cache gốc (nhiều PivotTable có thể dùng chung một cache). */
  cacheKey: string;
  cacheId: number;
}

export interface PivotModel {
  id: string;
  name: string;
  /** Vùng nguồn có hàng tiêu đề, kèm tên sheet: "'Dữ liệu'!$A$1:$D$20". */
  source: string;
  /** Ô trên-trái của cả khối (kể cả vùng bộ lọc phía trên bảng). */
  anchor: { r: number; c: number };
  rows: number[];
  cols: number[];
  values: PivotValueField[];
  filters: PivotFilterField[];
  subtotals: boolean;
  grandRows: boolean;
  grandCols: boolean;
  sort: PivotSort;
  dateGroups?: Record<number, PivotDateGroup>;
  calcFields?: PivotCalcField[];
  /** Tự làm mới khi ô nguồn đổi. */
  autoRefresh?: boolean;
  /** Vùng đã vẽ trên sheet chứa (kể cả bộ lọc). */
  extent?: Range;
  src?: PivotSrc;
  /** Lý do chỉ xem (PivotTable từ tệp có tính năng chưa hỗ trợ). */
  readOnly?: string;
  /** Định nghĩa/kết quả đã đổi trong phiên (thông tin; phần OOXML luôn lấy từ lần vẽ gần nhất trong `src`). */
  dirty?: boolean;
  /**
   * PivotTable từ tệp có bố cục/định dạng mà TAKI không tái tạo (dạng gọn, định dạng riêng…): giữ nguyên văn;
   * chỉ dựng lại khi người dùng sửa định nghĩa. Giá trị là lý do hiển thị.
   */
  foreign?: string;
  /** Thông báo chờ hiển thị (vd. trường bị bỏ vì cột nguồn bị xóa). */
  notice?: string;
}

export const PIVOT_AGG_LABEL: Record<PivotAgg, string> = { sum: "Tổng", count: "Đếm", average: "Trung bình", min: "Nhỏ nhất", max: "Lớn nhất" };
export const PIVOT_GROUP_LABEL: Record<PivotDateGroup, string> = { years: "Năm", quarters: "Quý", months: "Tháng" };
export const PIVOT_MAX_RECORDS = 500_000;
export const PIVOT_MAX_CELLS = 400_000;
const BLANK_LABEL = "(trống)";
const GRAND = "Tổng cộng";

export function newPivotId(): string {
  return `pv${Date.now().toString(36)}${Math.random().toString(36).slice(2, 7)}`;
}

export function clonePivot(p: PivotModel): PivotModel {
  return {
    ...p,
    anchor: { ...p.anchor },
    rows: [...p.rows],
    cols: [...p.cols],
    values: p.values.map((v) => ({ ...v, ...(v.showAs ? { showAs: { ...v.showAs } } : {}) })),
    calcFields: p.calcFields?.map((c) => ({ ...c })),
    filters: p.filters.map((f) => ({ ...f, include: f.include ? [...f.include] : null, exclude: f.exclude ? [...f.exclude] : undefined })),
    sort: { ...p.sort },
    dateGroups: p.dateGroups ? { ...p.dateGroups } : undefined,
    extent: p.extent ? { ...p.extent } : undefined,
    src: p.src ? { ...p.src } : undefined,
  };
}

/** Tên PivotTable chưa dùng trong workbook. */
export function uniquePivotName(model: WorkbookModel): string {
  const used = new Set(model.sheets.flatMap((s) => (s.pivots ?? []).map((p) => p.name.toLowerCase())));
  for (let i = 1; ; i++) if (!used.has(`pivottable${i}`)) return `PivotTable${i}`;
}

/* ---------- Đọc nguồn ---------- */

type PvT = "s" | "n" | "d" | "b" | "e" | "m";
interface Pv {
  t: PvT;
  v: string | number | boolean | null;
  /** Ô gốc (để định dạng nhãn theo numFmt nguồn). */
  cell?: CellModel;
}

function pvOf(cell: CellModel | undefined): Pv {
  if (!cell) return { t: "m", v: null };
  const v = cell.v;
  if (cell.t === "e" && typeof v === "string") return { t: "e", v, cell };
  if (v === null || v === undefined || v === "") return { t: "m", v: null };
  if (v instanceof Date) return { t: "d", v: v.getTime(), cell };
  if (typeof v === "number") return Number.isFinite(v) ? { t: "n", v, cell } : { t: "e", v: "#NUM!", cell };
  if (typeof v === "boolean") return { t: "b", v, cell };
  return { t: "s", v: String(v), cell };
}

export interface PivotSource {
  sheet: SheetModel;
  range: Range;
  headers: string[];
  /** Bản ghi (bỏ hàng tiêu đề), mỗi phần tử là giá trị theo cột. */
  records: Pv[][];
}

export type PivotError =
  | "sourceInvalid"
  | "sourceSheetMissing"
  | "sourceTooSmall"
  | "headerBlank"
  | "sourceTooLarge"
  | "noValues"
  | "fieldTwice"
  | "fieldOutOfRange"
  | "groupNotDate"
  | "resultTooLarge"
  | "filterEmpty"
  | "overSource"
  | "calcInvalid"
  | "showAsBase";

export const PIVOT_ERROR_TEXT: Record<PivotError, string> = {
  sourceInvalid: "Vùng nguồn không hợp lệ",
  sourceSheetMissing: "Không còn trang tính nguồn",
  sourceTooSmall: "Vùng nguồn cần hàng tiêu đề và ít nhất một hàng dữ liệu",
  headerBlank: "Hàng tiêu đề có ô trống — đặt tên cho mọi cột trước khi tạo PivotTable",
  sourceTooLarge: `Vùng nguồn quá lớn (tối đa ${PIVOT_MAX_RECORDS.toLocaleString("vi-VN")} hàng)`,
  noValues: "Chọn ít nhất một trường vào ô Giá trị",
  fieldTwice: "Một trường chỉ được nằm ở một trong Bộ lọc, Hàng hoặc Cột",
  fieldOutOfRange: "Trường không còn trong vùng nguồn",
  groupNotDate: "Chỉ nhóm theo năm/quý/tháng được khi mọi ô của cột là ngày (không có ô trống hay chữ)",
  resultTooLarge: "Kết quả PivotTable quá lớn — hãy bớt trường ở Hàng/Cột hoặc dùng Bộ lọc",
  filterEmpty: "Bộ lọc đang ẩn mọi mục — chọn ít nhất một mục",
  overSource: "Không đặt PivotTable chồng lên vùng nguồn của nó",
  calcInvalid: "Công thức trường tính toán không hợp lệ",
  showAsBase: "Chênh lệch / cộng dồn cần trường gốc nằm ở Hàng hoặc Cột",
};

export function readPivotSource(model: WorkbookModel, source: string, defaultSheet: string): { ok: true; src: PivotSource } | { ok: false; error: PivotError; detail?: string } {
  const ref = parseSourceRef(source, defaultSheet);
  if (!ref) return { ok: false, error: "sourceInvalid" };
  const sheet = model.sheets.find((s) => s.name.toLowerCase() === ref.sheet.toLowerCase());
  if (!sheet) return { ok: false, error: "sourceSheetMissing" };
  const range = ref.range;
  if (range.r2 <= range.r1) return { ok: false, error: "sourceTooSmall" };
  if (range.r2 - range.r1 > PIVOT_MAX_RECORDS) return { ok: false, error: "sourceTooLarge" };
  // Tên trường giữ nguyên văn (Excel không cắt khoảng trắng); chỉ dùng trim để phát hiện ô trống.
  const raw: string[] = [];
  for (let c = range.c1; c <= range.c2; c++) {
    const h = formatValue(sheet.cells.get(key(range.r1, c)));
    if (!h.trim()) return { ok: false, error: "headerBlank", detail: a1(range.r1, c) };
    raw.push(h);
  }
  // Tên trùng → thêm số (2, 3…) sao cho không trùng bất kỳ tên gốc hay tên đã tạo (như Excel).
  const lc = (x: string) => x.normalize("NFC").toLocaleLowerCase("vi");
  const taken = new Set(raw.map(lc));
  const seenOnce = new Set<string>();
  const headers = raw.map((h) => {
    if (!seenOnce.has(lc(h))) {
      seenOnce.add(lc(h));
      return h;
    }
    for (let n = 2; ; n++) {
      const cand = `${h}${n}`;
      if (!taken.has(lc(cand))) {
        taken.add(lc(cand));
        return cand;
      }
    }
  });
  const records: Pv[][] = [];
  for (let r = range.r1 + 1; r <= range.r2; r++) {
    const row: Pv[] = [];
    for (let c = range.c1; c <= range.c2; c++) row.push(pvOf(sheet.cells.get(key(r, c))));
    records.push(row);
  }
  // Bỏ các hàng trống ở cuối vùng (vùng chọn rộng hơn dữ liệu).
  while (records.length && records[records.length - 1].every((x) => x.t === "m")) records.pop();
  if (!records.length) return { ok: false, error: "sourceTooSmall" };
  // Vùng nguồn ghi vào cache khớp số bản ghi thật (bỏ hàng trống cuối).
  return { ok: true, src: { sheet, range: { ...range, r2: range.r1 + records.length }, headers, records } };
}

/** Cột nguồn có thể nhóm theo ngày: mọi ô là ngày. */
export function fieldIsAllDates(src: PivotSource, field: number): boolean {
  return src.records.length > 0 && src.records.every((r) => r[field]?.t === "d");
}

/* ---------- Mục (item) của trường ---------- */

export interface PivotItem {
  key: string;
  label: string;
  /** Hạng sắp xếp: số/ngày < chữ < logic < lỗi < trống. */
  rank: number;
  sortVal: number | string;
  /** Giá trị gốc (mục đầu tiên gặp) để ghi sharedItems. */
  pv: Pv;
}

const collator = new Intl.Collator("vi", { numeric: true });
const MONTH = (m: number) => `Tháng ${m}`;
const QUARTER = (q: number) => `Quý ${q}`;

function dateParts(ms: number): { y: number; m: number; q: number } {
  const d = new Date(ms);
  const m = d.getUTCMonth() + 1;
  return { y: d.getUTCFullYear(), m, q: Math.ceil(m / 3) };
}

function itemOf(pv: Pv, group?: PivotDateGroup): PivotItem {
  switch (pv.t) {
    case "m":
      return { key: "m", label: BLANK_LABEL, rank: 9, sortVal: 0, pv };
    case "n":
      return { key: `n:${pv.v}`, label: formatValue(pv.cell) || String(pv.v), rank: 0, sortVal: pv.v as number, pv };
    case "d": {
      const ms = pv.v as number;
      if (group) {
        const p = dateParts(ms);
        if (group === "years") return { key: `gy:${p.y}`, label: String(p.y), rank: 0, sortVal: p.y, pv };
        if (group === "quarters") return { key: `gq:${p.q}`, label: QUARTER(p.q), rank: 0, sortVal: p.q, pv };
        return { key: `gm:${p.m}`, label: MONTH(p.m), rank: 0, sortVal: p.m, pv };
      }
      const label = pv.cell?.numFmt ? formatValue(pv.cell) : formatValue({ v: new Date(ms), t: "d", numFmt: "dd/mm/yyyy" });
      return { key: `d:${ms}`, label, rank: 0, sortVal: dateToSerial(new Date(ms)), pv };
    }
    case "b":
      return { key: `b:${pv.v ? 1 : 0}`, label: pv.v ? "TRUE" : "FALSE", rank: 2, sortVal: pv.v ? 1 : 0, pv };
    case "e":
      return { key: `e:${pv.v}`, label: String(pv.v), rank: 3, sortVal: String(pv.v), pv };
    default: {
      const s = String(pv.v);
      return { key: `s:${s.normalize("NFC").toLocaleLowerCase("vi")}`, label: s, rank: 1, sortVal: s, pv };
    }
  }
}

function compareItems(a: PivotItem, b: PivotItem): number {
  if (a.rank !== b.rank) return a.rank - b.rank;
  if (typeof a.sortVal === "number" && typeof b.sortVal === "number") return a.sortVal - b.sortVal;
  return collator.compare(String(a.sortVal), String(b.sortVal));
}

/** Mọi mục của một trường (trên toàn bộ nguồn, không lọc), theo thứ tự nhãn. */
export function fieldItems(src: PivotSource, field: number, group?: PivotDateGroup): PivotItem[] {
  const map = new Map<string, PivotItem>();
  for (const r of src.records) {
    const it = itemOf(r[field] ?? { t: "m", v: null }, group);
    if (!map.has(it.key)) map.set(it.key, it);
  }
  return [...map.values()].sort(compareItems);
}

/* ---------- Tổng hợp ---------- */

interface Acc {
  sum: number;
  /** Tổng trị tuyệt đối — để làm sạch sai số dấu phẩy động gần 0. */
  abs: number;
  num: number;
  cnt: number;
  min: number;
  max: number;
  err?: string;
}
const newAcc = (): Acc => ({ sum: 0, abs: 0, num: 0, cnt: 0, min: Infinity, max: -Infinity });

/** Chữ trông như số (vd. "1.250.000") — Excel bỏ qua khi cộng; đếm để cảnh báo. */
const NUMERIC_TEXT = /^\s*[-+]?\(?\d[\d.,\s]*\)?\s*(?:₫|đ|vnđ|vnd)?\s*$/i;

function addTo(a: Acc, pv: Pv) {
  switch (pv.t) {
    case "m":
      return;
    case "e":
      a.cnt++;
      if (!a.err) a.err = String(pv.v);
      return;
    case "n":
    case "d": {
      const x = pv.t === "d" ? dateToSerial(new Date(pv.v as number)) : (pv.v as number);
      a.cnt++;
      a.num++;
      a.sum += x;
      a.abs += Math.abs(x);
      if (x < a.min) a.min = x;
      if (x > a.max) a.max = x;
      return;
    }
    case "s":
      a.cnt++;
      return;
    default:
      a.cnt++;
  }
}

const tidy = (x: number) => (Number.isFinite(x) ? Number(x.toPrecision(15)) : x);

function finalize(a: Acc | undefined, agg: PivotAgg): { v: CellValue; t: CellModel["t"] } {
  if (!a) return { v: null, t: "s" };
  // Như Excel: nhóm chỉ có ô trống → ô kết quả trống (cả với Đếm).
  if (agg === "count") return a.cnt ? { v: a.cnt, t: "n" } : { v: null, t: "s" };
  if (!a.cnt) return { v: null, t: "s" };
  const sum = Math.abs(a.sum) < a.abs * 1e-12 ? 0 : a.sum;
  if (a.err) return { v: a.err, t: "e" };
  switch (agg) {
    // Không có số nào (chỉ chữ/logic) → ô trống, như LibreOffice khi tính lại.
    case "sum":
      return a.num ? { v: tidy(sum), t: "n" } : { v: null, t: "s" };
    case "average":
      return a.num ? { v: tidy(sum / a.num), t: "n" } : { v: "#DIV/0!", t: "e" };
    case "min":
      return a.num ? { v: a.min, t: "n" } : { v: null, t: "s" };
    case "max":
      return a.num ? { v: a.max, t: "n" } : { v: null, t: "s" };
  }
}

export function valueCaption(p: PivotModel, vi: number, headers: string[]): string {
  const vf = p.values[vi];
  if (vf.name?.trim()) return vf.name.trim();
  if (vf.calc !== undefined) return `Tổng ${p.calcFields?.[vf.calc]?.name ?? ""}`.trim();
  return `${PIVOT_AGG_LABEL[vf.agg]} ${headers[vf.field] ?? ""}`.trim();
}

/** Tên trường giá trị: duy nhất, không trùng tên cột nguồn (Excel yêu cầu). */
export function valueNames(p: PivotModel, headers: string[]): string[] {
  const taken = new Set([...headers, ...(p.calcFields ?? []).map((c) => c.name)].map((h) => h.toLocaleLowerCase("vi")));
  return p.values.map((_, i) => {
    let n = valueCaption(p, i, headers);
    while (taken.has(n.toLocaleLowerCase("vi"))) n += " ";
    taken.add(n.toLocaleLowerCase("vi"));
    return n;
  });
}

export interface PivotRowLine {
  kind: "data" | "sub" | "grand";
  /** Khóa mục theo từng cấp (sub: tới cấp `level`). */
  path: string[];
  level: number;
}
export interface PivotColLine extends PivotRowLine {
  vi: number;
}
export interface PivotCell {
  r: number;
  c: number;
  v: CellValue;
  t: CellModel["t"];
  numFmt?: string;
  style?: CellStyle;
}
export interface PivotLayout {
  /** Tọa độ tương đối với anchor. */
  cells: PivotCell[];
  width: number;
  height: number;
  /** Hàng (tương đối) bắt đầu bảng — sau vùng bộ lọc. */
  tableRow: number;
  headerRows: number;
  rowLabelCols: number;
  rowLines: PivotRowLine[];
  colLines: PivotColLine[];
  /** Mục theo trường trục (thứ tự = thứ tự pivotField items). */
  items: Map<number, PivotItem[]>;
  valueNames: string[];
  textNumbers: number;
}

const HEAD: CellStyle = { bold: true, fill: "#DCE6F1" };
const SUB: CellStyle = { bold: true, fill: "#F2F2F2" };
const TOTAL: CellStyle = { bold: true, fill: "#DCE6F1", border: { top: "thin" } };

/**
 * Bộ lọc hiệu lực trên các mục hiện có: một mục (nếu còn), hoặc ẩn các mục trong `exclude` (mục mới được hiện).
 * Mục không còn bị bỏ; ẩn hết hoặc mục chọn không còn → tất cả (như Excel khi làm mới).
 */
export function effectiveFilter(f: PivotFilterField, items: PivotItem[]): { keys: Set<string> | null; single?: string } {
  const have = new Set(items.map((i) => i.key));
  if (f.include?.length === 1 && have.has(f.include[0])) return { keys: new Set(f.include), single: f.include[0] };
  if (f.include && f.include.length > 1) {
    const keep = f.include.filter((k) => have.has(k));
    if (keep.length && keep.length < have.size) return { keys: new Set(keep) };
    return { keys: null };
  }
  const ex = (f.exclude ?? []).filter((k) => have.has(k));
  if (!ex.length || ex.length >= have.size) return { keys: null };
  const exs = new Set(ex);
  return { keys: new Set(items.filter((i) => !exs.has(i.key)).map((i) => i.key)) };
}

/** Kiểm tra cấu hình trước khi tính. */
export function validatePivot(p: PivotModel, src: PivotSource): PivotError | null {
  if (!p.values.length) return "noValues";
  const n = src.headers.length;
  const axis = [...p.rows, ...p.cols, ...p.filters.map((f) => f.field)];
  if ([...axis, ...p.values.filter((v) => v.calc === undefined).map((v) => v.field)].some((f) => f < 0 || f >= n)) return "fieldOutOfRange";
  if (calcProblem(p, src.headers)) return "calcInvalid";
  for (const v of p.values) {
    if (v.calc !== undefined && !p.calcFields?.[v.calc]) return "calcInvalid";
    const t = v.showAs?.type;
    if ((t === "difference" || t === "percentDiff" || t === "runTotal") && (v.showAs!.baseField === undefined || ![...p.rows, ...p.cols].includes(v.showAs!.baseField))) return "showAsBase";
  }
  if (new Set(axis).size !== axis.length) return "fieldTwice";
  for (const f of p.filters) if ((f.include && f.include.length === 0) || (f.exclude && f.exclude.length && fieldItems(src, f.field, p.dateGroups?.[f.field]).every((it) => f.exclude!.includes(it.key)))) return "filterEmpty";
  for (const [f, g] of Object.entries(p.dateGroups ?? {})) if (g && axis.includes(Number(f)) && !fieldIsAllDates(src, Number(f))) return "groupNotDate";
  return null;
}

/** Lỗi đầu tiên của các trường tính toán (tên trùng/trống, công thức sai); null nếu ổn. */
export function calcProblem(p: PivotModel, headers: string[]): string | null {
  const names = new Set(headers.map((h) => h.normalize("NFC").trim().toLocaleLowerCase("vi")));
  for (const c of p.calcFields ?? []) {
    const k = c.name.normalize("NFC").trim().toLocaleLowerCase("vi");
    if (!k) return "Trường tính toán cần tên";
    if (names.has(k)) return `Tên “${c.name}” trùng tên trường khác`;
    names.add(k);
    const r = parseCalcFormula(c.formula, headers);
    if (!r.ok) return `${c.name}: ${r.error}`;
  }
  return null;
}

/** Tính kết quả PivotTable (không đụng sheet). */
export function computePivot(model: WorkbookModel, p: PivotModel, defaultSheet: string): { ok: true; layout: PivotLayout; src: PivotSource } | { ok: false; error: PivotError; detail?: string } {
  const read = readPivotSource(model, p.source, defaultSheet);
  if (!read.ok) return read;
  const src = read.src;
  const bad = validatePivot(p, src);
  if (bad) return { ok: false, error: bad };
  const group = (f: number) => p.dateGroups?.[f];
  const R = p.rows.length;
  const C = p.cols.length;
  const V = p.values.length;
  const items = new Map<number, PivotItem[]>();
  for (const f of [...p.rows, ...p.cols, ...p.filters.map((x) => x.field)]) {
    const list = fieldItems(src, f, group(f));
    items.set(f, p.sort.by === "label" && p.sort.dir === "desc" && !p.filters.some((x) => x.field === f) ? [...list].reverse() : list);
  }
  const itemIndex = new Map<number, Map<string, number>>();
  for (const [f, list] of items) itemIndex.set(f, new Map(list.map((it, i) => [it.key, i])));
  const labelOf = (f: number, k: string) => items.get(f)?.[itemIndex.get(f)?.get(k) ?? -1]?.label ?? "";

  // Bộ lọc trang.
  const effFilters = new Map(p.filters.map((f) => [f.field, effectiveFilter(f, items.get(f.field) ?? [])]));
  const filterSets = p.filters.filter((f) => effFilters.get(f.field)!.keys).map((f) => ({ field: f.field, set: effFilters.get(f.field)!.keys! }));
  const records = filterSets.length ? src.records.filter((r) => filterSets.every((fs) => fs.set.has(itemOf(r[fs.field], group(fs.field)).key))) : src.records;

  // Tích lũy theo (tiền tố hàng, tiền tố cột, trường giá trị).
  const warn = { textNumbers: 0 };
  const acc = new Map<string, Acc>();
  type Node = { key: string; children: Map<string, Node> };
  const rowRoot: Node = { key: "", children: new Map() };
  const colRoot: Node = { key: "", children: new Map() };
  const add = (root: Node, path: string[]) => {
    let n = root;
    for (const k of path) {
      let c = n.children.get(k);
      if (!c) n.children.set(k, (c = { key: k, children: new Map() }));
      n = c;
    }
  };
  const numericValueFields = [...new Set(p.values.filter((v) => v.agg !== "count" && v.calc === undefined).map((v) => v.field))];
  // Trường tính toán: tổng của các trường được tham chiếu, theo từng nhóm.
  const calcNodes: (CalcNode | null)[] = (p.calcFields ?? []).map((c) => {
    const r = parseCalcFormula(c.formula, src.headers);
    return r.ok ? r.node : null;
  });
  const calcRefs = new Map<number, number[]>();
  (p.calcFields ?? []).forEach((c, i) => {
    const r = parseCalcFormula(c.formula, src.headers);
    if (r.ok) calcRefs.set(i, r.refs);
  });
  const refFields = [...new Set(p.values.flatMap((v) => (v.calc !== undefined ? calcRefs.get(v.calc) ?? [] : [])))];
  const anyCalc = p.values.some((v) => v.calc !== undefined);
  const PRESENT: Pv = { v: 1, t: "n" };
  for (const rec of records) {
    const rk = p.rows.map((f) => itemOf(rec[f], group(f)).key);
    const ck = p.cols.map((f) => itemOf(rec[f], group(f)).key);
    add(rowRoot, rk);
    add(colRoot, ck);
    const rp = [""];
    for (let i = 0; i < R; i++) rp.push(rp[i] + "\u0001" + rk[i]);
    const cp = [""];
    for (let j = 0; j < C; j++) cp.push(cp[j] + "\u0001" + ck[j]);
    // Chữ trông như số trong trường giá trị cộng/trung bình/nhỏ/lớn: Excel bỏ qua → đếm (mỗi ô một lần) để cảnh báo.
    for (const f of numericValueFields) if (rec[f].t === "s" && NUMERIC_TEXT.test(String(rec[f].v))) warn.textNumbers++;
    if (anyCalc)
      for (let i = 0; i <= R; i++)
        for (let j = 0; j <= C; j++) {
          const base = `${rp[i]}\u0002${cp[j]}\u0002`;
          for (const f of refFields) {
            const k = `${base}r${f}`;
            let a = acc.get(k);
            if (!a) acc.set(k, (a = newAcc()));
            addTo(a, rec[f]);
          }
          const kn = `${base}n`;
          let an = acc.get(kn);
          if (!an) acc.set(kn, (an = newAcc()));
          addTo(an, PRESENT);
        }
    for (let vi = 0; vi < V; vi++) {
      if (p.values[vi].calc !== undefined) continue;
      const pv = rec[p.values[vi].field];
      for (let i = 0; i <= R; i++)
        for (let j = 0; j <= C; j++) {
          const k = `${rp[i]}\u0002${cp[j]}\u0002${vi}`;
          let a = acc.get(k);
          if (!a) acc.set(k, (a = newAcc()));
          addTo(a, pv);
        }
    }
  }
  const pathKey = (path: string[]) => path.reduce((s, k) => s + "\u0001" + k, "");
  const rawAt = (rpath: string[], cpath: string[], vi: number): { v: CellValue; t: CellModel["t"] } => {
    const base = `${pathKey(rpath)}\u0002${pathKey(cpath)}\u0002`;
    const vf = p.values[vi];
    if (vf.calc === undefined) return finalize(acc.get(`${base}${vi}`), vf.agg);
    // Nhóm không có bản ghi → ô trống; tham chiếu không có số → 0 (như Excel).
    if (!acc.get(`${base}n`)) return { v: null, t: "s" };
    const node = calcNodes[vf.calc];
    if (!node) return { v: "#NAME?", t: "e" };
    const sumOf = (f: number) => {
      const a = acc.get(`${base}r${f}`);
      if (!a || !a.num) return 0;
      return Math.abs(a.sum) < a.abs * 1e-12 ? 0 : a.sum;
    };
    const r = evalCalc(node, sumOf);
    return typeof r === "number" ? { v: tidy(r), t: "n" } : { v: r, t: "e" };
  };
  const BLANK = { v: null as CellValue, t: "s" as CellModel["t"] };
  const numAt = (rpath: string[], cpath: string[], vi: number): number | null => {
    const x = rawAt(rpath, cpath, vi).v;
    return typeof x === "number" ? x : null;
  };
  /** Giá trị hiển thị (showDataAs): % tổng / hàng / cột, chênh lệch, % chênh lệch, cộng dồn — như Excel. */
  const valueAt = (rpath: string[], cpath: string[], vi: number): { v: CellValue; t: CellModel["t"] } => {
    const x = rawAt(rpath, cpath, vi);
    const sa = p.values[vi].showAs;
    if (!sa || x.t === "e") return x;
    const xv = typeof x.v === "number" ? x.v : null;
    const ratio = (a: number | null, b: number | null) => (a === null ? BLANK : b === null || b === 0 ? { v: "#DIV/0!", t: "e" as const } : { v: tidy(a / b), t: "n" as const });
    switch (sa.type) {
      case "percentOfTotal":
        return ratio(xv, numAt([], [], vi));
      case "percentOfRow":
        return ratio(xv, numAt(rpath, [], vi));
      case "percentOfCol":
        return ratio(xv, numAt([], cpath, vi));
    }
    const bf = sa.baseField!;
    const inRows = p.rows.indexOf(bf);
    const L = inRows >= 0 ? inRows : p.cols.indexOf(bf);
    const path = inRows >= 0 ? rpath : cpath;
    // Dòng tổng phụ phía trên trường gốc / tổng chung: Excel để trống.
    if (L < 0 || path.length <= L) return BLANK;
    // Thứ tự HIỂN THỊ (đã sắp theo nhãn/giá trị) của các mục cùng cha — cộng dồn, mục trước/sau đi theo thứ tự này như Excel.
    let order = (items.get(bf) ?? []).map((it) => it.key);
    if (inRows >= 0) order = displayOrder(L, path.slice(0, L)) ?? order;
    const idx = order.indexOf(path[L]);
    const at = (k: string) => {
      const np = [...path];
      np[L] = k;
      return inRows >= 0 ? numAt(np, cpath, vi) : numAt(rpath, np, vi);
    };
    if (sa.type === "runTotal") {
      let sum = 0;
      let any = false;
      for (let i = 0; i <= idx; i++) {
        const y = at(order[i]);
        if (y !== null) {
          sum += y;
          any = true;
        }
      }
      return any ? { v: tidy(sum), t: "n" } : BLANK;
    }
    const baseKey = sa.baseItem === "prev" ? order[idx - 1] : sa.baseItem === "next" ? order[idx + 1] : sa.baseItem;
    // Chính mục gốc, hoặc không có mục trước/sau: để trống như Excel.
    if (baseKey === undefined || baseKey === path[L] || !order.includes(baseKey)) return BLANK;
    const b = at(baseKey);
    if (sa.type === "difference") return xv === null && b === null ? BLANK : { v: tidy((xv ?? 0) - (b ?? 0)), t: "n" };
    if (xv === null) return BLANK;
    return b === null || b === 0 ? { v: "#NULL!", t: "e" } : { v: tidy((xv - b) / b), t: "n" };
  };
  // Sắp theo giá trị gốc của trường Giá trị đầu (không theo dạng hiển thị — tránh vòng lặp với cộng dồn/chênh lệch).
  const sortNum = (rpath: string[]) => numAt(rpath, [], 0) ?? -Infinity;
  const orderCache = new Map<string, string[] | null>();
  const displayOrder = (depth: number, prefix: string[]): string[] | null => {
    const ck = depth + "\u0001" + prefix.join("\u0001");
    if (orderCache.has(ck)) return orderCache.get(ck)!;
    let n: Node | undefined = rowRoot;
    for (const k of prefix) n = n?.children.get(k);
    const out = n ? sortedChildren(n, depth, prefix).map((c) => c.key) : null;
    orderCache.set(ck, out);
    return out;
  };

  // Dòng hàng.
  const rowLines: PivotRowLine[] = [];
  const sortedChildren = (n: Node, depth: number, prefix: string[]): Node[] => {
    const f = p.rows[depth];
    const idx = itemIndex.get(f)!;
    const kids = [...n.children.values()];
    kids.sort((a, b) => idx.get(a.key)! - idx.get(b.key)!);
    if (p.sort.by === "value") {
      const d = p.sort.dir === "asc" ? 1 : -1;
      kids.sort((a, b) => d * (sortNum([...prefix, a.key]) - sortNum([...prefix, b.key])) || idx.get(a.key)! - idx.get(b.key)!);
    }
    return kids;
  };
  const emitRows = (n: Node, depth: number, path: string[]) => {
    for (const ch of sortedChildren(n, depth, path)) {
      const np = [...path, ch.key];
      if (depth === R - 1) rowLines.push({ kind: "data", path: np, level: depth });
      else {
        emitRows(ch, depth + 1, np);
        if (p.subtotals) rowLines.push({ kind: "sub", path: np, level: depth });
      }
    }
  };
  if (R === 0) rowLines.push({ kind: "data", path: [], level: 0 });
  else {
    emitRows(rowRoot, 0, []);
    if (p.grandRows) rowLines.push({ kind: "grand", path: [], level: 0 });
  }

  // Dòng cột.
  const colLines: PivotColLine[] = [];
  const emitCols = (n: Node, depth: number, path: string[]) => {
    const idx = itemIndex.get(p.cols[depth])!;
    const kids = [...n.children.values()].sort((a, b) => idx.get(a.key)! - idx.get(b.key)!);
    for (const ch of kids) {
      const np = [...path, ch.key];
      if (depth === C - 1) for (let vi = 0; vi < V; vi++) colLines.push({ kind: "data", path: np, level: depth, vi });
      else {
        emitCols(ch, depth + 1, np);
        if (p.subtotals) for (let vi = 0; vi < V; vi++) colLines.push({ kind: "sub", path: np, level: depth, vi });
      }
    }
  };
  if (C === 0) for (let vi = 0; vi < V; vi++) colLines.push({ kind: "data", path: [], level: 0, vi });
  else {
    emitCols(colRoot, 0, []);
    if (p.grandCols) for (let vi = 0; vi < V; vi++) colLines.push({ kind: "grand", path: [], level: 0, vi });
  }

  const names = valueNames(p, src.headers);

  const levels = C + (V > 1 ? 1 : 0);
  const headerRows = levels === 0 ? 1 : levels + 1;
  const RL = R;
  const nF = p.filters.length;
  const tableRow = nF ? nF + 1 : 0;
  const width = Math.max(RL + colLines.length, nF ? 2 : 0);
  const height = tableRow + headerRows + rowLines.length;
  if (width * (headerRows + rowLines.length) > PIVOT_MAX_CELLS) return { ok: false, error: "resultTooLarge" };

  const cells: PivotCell[] = [];
  const put = (r: number, c: number, v: CellValue, style?: CellStyle, numFmt?: string, t?: CellModel["t"]) => {
    if (v === null || v === "") {
      if (style) cells.push({ r, c, v: null, t: "s", style });
      return;
    }
    cells.push({ r, c, v, t: t ?? (typeof v === "number" ? "n" : "s"), style, numFmt });
  };

  // Bộ lọc.
  p.filters.forEach((f, i) => {
    put(i, 0, src.headers[f.field], { bold: true });
    const eff = effFilters.get(f.field)!;
    const label = !eff.keys ? "(Tất cả)" : eff.single ? labelOf(f.field, eff.single) : eff.keys.size === 1 ? labelOf(f.field, [...eff.keys][0]) : "(Nhiều mục)";
    put(i, 1, label, { fill: "#F2F2F2" });
  });

  const T = tableRow;
  // Hàng tiêu đề.
  if (levels === 0) {
    p.rows.forEach((f, i) => put(T, i, src.headers[f], HEAD));
    put(T, RL, names[0], HEAD);
  } else {
    put(T, 0, V === 1 ? names[0] : "", HEAD);
    for (let c = 1; c < RL; c++) put(T, c, "", HEAD);
    const capNames = [...p.cols.map((f) => src.headers[f]), ...(V > 1 ? ["Giá trị"] : [])];
    for (let j = 0; j < colLines.length; j++) put(T, RL + j, j < capNames.length ? capNames[j] : "", HEAD);
    for (let lv = 0; lv < levels; lv++) {
      const r = T + 1 + lv;
      const isLast = lv === levels - 1;
      if (isLast) p.rows.forEach((f, i) => put(r, i, src.headers[f], HEAD));
      else for (let c = 0; c < RL; c++) put(r, c, "", HEAD);
      let prev: string[] | null = null;
      colLines.forEach((cl, j) => {
        const c = RL + j;
        let text = "";
        if (cl.kind === "grand") {
          if (lv === 0) text = V > 1 ? `${GRAND}: ${names[cl.vi]}` : GRAND;
        } else if (cl.kind === "sub") {
          if (lv === cl.level) text = `${labelOf(p.cols[cl.level], cl.path[cl.level])} Tổng${V > 1 ? `: ${names[cl.vi]}` : ""}`;
        } else if (lv < C) {
          const same = prev && cl.path.slice(0, lv + 1).every((k, i) => k === prev![i]) && colLines[j - 1]?.kind === "data";
          if (!same) text = labelOf(p.cols[lv], cl.path[lv]);
        } else text = names[cl.vi];
        put(r, c, text, HEAD);
        if (cl.kind === "data") prev = cl.path;
      });
    }
  }

  // Dữ liệu.
  const fmts = p.values.map((v) => v.numFmt ?? defaultNumFmt(src, v));
  const fmtOf = (vi: number) => fmts[vi];
  let prevData: string[] | null = null;
  rowLines.forEach((rl, i) => {
    const r = T + headerRows + i;
    const style = rl.kind === "grand" ? TOTAL : rl.kind === "sub" ? SUB : undefined;
    if (rl.kind === "grand") {
      put(r, 0, GRAND, TOTAL);
      for (let c = 1; c < RL; c++) put(r, c, "", TOTAL);
    } else if (rl.kind === "sub") {
      for (let c = 0; c < RL; c++) put(r, c, c === rl.level ? `${labelOf(p.rows[rl.level], rl.path[rl.level])} Tổng` : "", SUB);
    } else {
      for (let lv = 0; lv < R; lv++) {
        const same = prevData && rl.path.slice(0, lv + 1).every((k, x) => k === prevData![x]);
        put(r, lv, same ? "" : labelOf(p.rows[lv], rl.path[lv]));
      }
      prevData = rl.path;
    }
    colLines.forEach((cl, j) => {
      const rpath = rl.kind === "grand" ? [] : rl.path;
      const cpath = cl.kind === "grand" ? [] : cl.path;
      const x = valueAt(rpath, cpath, cl.vi);
      const colStyle = style ?? (cl.kind === "grand" ? { bold: true } : cl.kind === "sub" ? { bold: true } : undefined);
      put(r, RL + j, x.v, colStyle, x.t === "n" ? fmtOf(cl.vi) : undefined, x.t);
    });
  });

  return {
    ok: true,
    src,
    layout: { cells, width, height, tableRow, headerRows, rowLabelCols: RL, rowLines, colLines, items, valueNames: names, textNumbers: warn.textNumbers },
  };
}

function defaultNumFmt(src: PivotSource, vf: PivotValueField): string {
  const t = vf.showAs?.type;
  if (t === "percentOfTotal" || t === "percentOfRow" || t === "percentOfCol" || t === "percentDiff") return "0.00%";
  if (vf.calc !== undefined) return "#,##0.00";
  if (vf.agg === "count") return "#,##0";
  if (vf.agg === "average") return "#,##0.00";
  let fmt: string | undefined;
  let allInt = true;
  for (const r of src.records) {
    const pv = r[vf.field];
    if (pv?.t === "n") {
      if (!fmt && pv.cell?.numFmt && !/[dy]/i.test(pv.cell.numFmt)) fmt = pv.cell.numFmt;
      if (!Number.isInteger(pv.v)) allInt = false;
    }
  }
  return fmt ?? (allInt ? "#,##0" : "#,##0.00");
}

/* ---------- Vẽ vào sheet ---------- */

export function pivotExtent(p: PivotModel, layout: PivotLayout): Range {
  return { r1: p.anchor.r, c1: p.anchor.c, r2: p.anchor.r + Math.max(1, layout.height) - 1, c2: p.anchor.c + Math.max(1, layout.width) - 1 };
}

const inRange = (rg: Range | undefined, r: number, c: number) => !!rg && r >= rg.r1 && r <= rg.r2 && c >= rg.c1 && c <= rg.c2;

/** PivotTable chứa ô (r, c) trên sheet, nếu có. */
export function pivotAt(sheet: SheetModel, r: number, c: number): PivotModel | undefined {
  return (sheet.pivots ?? []).find((p) => inRange(p.extent, r, c));
}

export interface PivotCellChange {
  k: string;
  before: CellModel | undefined;
  after: CellModel | undefined;
}

/**
 * Các thay đổi ô để vẽ kết quả: xóa vùng cũ, ghi vùng mới.
 * `overlap`: ô có dữ liệu ngoài PivotTable nằm trong vùng mới (người dùng cần xác nhận ghi đè).
 */
export function renderPivot(sheet: SheetModel, p: PivotModel, layout: PivotLayout): { changes: PivotCellChange[]; extent: Range; overlap: string[] } {
  const extent = pivotExtent(p, layout);
  const next = new Map<string, CellModel>();
  for (const c of layout.cells) {
    const k = key(p.anchor.r + c.r, p.anchor.c + c.c);
    next.set(k, { v: c.v, t: c.t, numFmt: c.numFmt, style: c.style ? { ...c.style } : undefined, styleChanged: true });
  }
  const overlap: string[] = [];
  const others = (sheet.pivots ?? []).filter((x) => x.id !== p.id);
  for (let r = extent.r1; r <= extent.r2; r++)
    for (let c = extent.c1; c <= extent.c2; c++) {
      if (inRange(p.extent, r, c)) continue;
      const cell = sheet.cells.get(key(r, c));
      const busy = (cell && (cell.v !== null && cell.v !== "" || cell.f)) || others.some((o) => inRange(o.extent, r, c));
      if (busy) overlap.push(a1(r, c));
    }
  const changes: PivotCellChange[] = [];
  const old = p.extent;
  if (old)
    for (let r = old.r1; r <= old.r2; r++)
      for (let c = old.c1; c <= old.c2; c++) {
        const k = key(r, c);
        if (next.has(k)) continue;
        const b = sheet.cells.get(k);
        if (b) changes.push({ k, before: b, after: undefined });
      }
  for (let r = extent.r1; r <= extent.r2; r++)
    for (let c = extent.c1; c <= extent.c2; c++) {
      const k = key(r, c);
      const b = sheet.cells.get(k);
      const a = next.get(k);
      if (!a) {
        // Ô trong khung nhưng không có nội dung → để trống (giữ ô của người dùng ngoài vùng cũ chỉ khi không chồng lấn).
        if (b && inRange(old, r, c)) continue;
        if (b && (b.v !== null || b.f)) changes.push({ k, before: b, after: undefined });
        continue;
      }
      if (b && JSON.stringify({ ...b, styleChanged: undefined, src: undefined }) === JSON.stringify({ ...a, styleChanged: undefined })) continue;
      changes.push({ k, before: b, after: a });
    }
  return { changes, extent, overlap };
}

/* ---------- Ghi OOXML ---------- */

const NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const REL_PT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable";
const REL_PCD = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition";
const REL_PCR = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords";
const CT_PT = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml";
const CT_PCD = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml";
const CT_PCR = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml";

/** Thoát giá trị thuộc tính XML, kể cả xuống dòng/tab (nếu không, trình đọc chuẩn hóa thành khoảng trắng). */
const attrEsc = (s: string) =>
  xmlEsc(s.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, "")).replace(/\n/g, "&#10;").replace(/\r/g, "&#13;").replace(/\t/g, "&#9;");
const isoDate = (ms: number) => new Date(ms).toISOString().slice(0, 19);
const fmtDateVi = (ms: number) => {
  const d = new Date(ms);
  return `${String(d.getUTCDate()).padStart(2, "0")}/${String(d.getUTCMonth() + 1).padStart(2, "0")}/${d.getUTCFullYear()}`;
};
const numStr = (n: number) => String(tidy(n));

function pvXml(pv: Pv): string {
  switch (pv.t) {
    case "m":
      return "<m/>";
    case "n":
      return `<n v="${numStr(pv.v as number)}"/>`;
    case "d":
      return `<d v="${isoDate(pv.v as number)}"/>`;
    case "b":
      return `<b v="${pv.v ? 1 : 0}"/>`;
    case "e":
      return `<e v="${attrEsc(String(pv.v))}"/>`;
    default:
      return `<s v="${attrEsc(String(pv.v))}"/>`;
  }
}

/** Thuộc tính sharedItems theo kiểu dữ liệu của cả cột. */
function sharedAttrs(src: PivotSource, f: number): string {
  let s = false, n = false, d = false, b = false, e = false, m = false, int = true;
  let min = Infinity, max = -Infinity, dmin = Infinity, dmax = -Infinity;
  for (const r of src.records) {
    const pv = r[f];
    switch (pv.t) {
      case "s": s = true; break;
      case "n": {
        n = true;
        const x = pv.v as number;
        if (!Number.isInteger(x)) int = false;
        if (x < min) min = x;
        if (x > max) max = x;
        break;
      }
      case "d": {
        d = true;
        const x = pv.v as number;
        if (x < dmin) dmin = x;
        if (x > dmax) dmax = x;
        break;
      }
      case "b": b = true; break;
      case "e": e = true; break;
      default: m = true;
    }
  }
  const kinds = [s, n, d, b, e].filter(Boolean).length;
  const a: string[] = [];
  if (!s && !m && !b && !e) a.push('containsSemiMixedTypes="0"');
  if (d && !s && !n && !b && !e) a.push('containsNonDate="0"');
  if (d) a.push('containsDate="1"');
  if (!s) a.push('containsString="0"');
  if (kinds > 1) a.push('containsMixedTypes="1"');
  if (n) {
    a.push('containsNumber="1"');
    if (int) a.push('containsInteger="1"');
    a.push(`minValue="${numStr(min)}" maxValue="${numStr(max)}"`);
  }
  if (m) a.push('containsBlank="1"');
  if (src.records.some((r) => r[f].t === "s" && String(r[f].v).length > 255)) a.push('longText="1"');
  if (d) a.push(`minDate="${isoDate(dmin)}" maxDate="${isoDate(dmax)}"`);
  return a.join(" ");
}

interface GroupInfo {
  group: PivotDateGroup;
  /** Khóa nhóm → chỉ số groupItems. */
  index: Map<string, number>;
  xml: string;
}

function groupInfo(src: PivotSource, f: number, group: PivotDateGroup, fieldIndex: number): GroupInfo {
  let dmin = Infinity, dmax = -Infinity;
  for (const r of src.records) {
    const x = r[f].v as number;
    if (x < dmin) dmin = x;
    if (x > dmax) dmax = x;
  }
  const start = new Date(dmin);
  const endMs = Date.UTC(new Date(dmax).getUTCFullYear(), new Date(dmax).getUTCMonth(), new Date(dmax).getUTCDate() + 1);
  const labels: string[] = [];
  const index = new Map<string, number>();
  if (group === "years") {
    for (let y = start.getUTCFullYear(); y <= new Date(dmax).getUTCFullYear(); y++) {
      index.set(`gy:${y}`, labels.length + 1);
      labels.push(String(y));
    }
  } else if (group === "quarters") {
    for (let q = 1; q <= 4; q++) {
      index.set(`gq:${q}`, q);
      labels.push(QUARTER(q));
    }
  } else
    for (let m = 1; m <= 12; m++) {
      index.set(`gm:${m}`, m);
      labels.push(MONTH(m));
    }
  const all = [`<${fmtDateVi(dmin)}`, ...labels, `>${fmtDateVi(endMs)}`];
  const xml = `<fieldGroup base="${fieldIndex}"><rangePr groupBy="${group}" startDate="${isoDate(dmin)}" endDate="${isoDate(endMs)}"/><groupItems count="${all.length}">${all.map((x) => `<s v="${attrEsc(x)}"/>`).join("")}</groupItems></fieldGroup>`;
  return { group, index, xml };
}

/** Định dạng số dựng sẵn ↔ numFmtId (dataField). */
const NUMFMT_ID: Record<string, number> = { "0": 1, "0.00": 2, "#,##0": 3, "#,##0.00": 4, "0%": 9, "0.00%": 10, "dd/mm/yyyy": 14 };
const NUMFMT_OF_ID: Record<number, string> = Object.fromEntries(Object.entries(NUMFMT_ID).map(([f, i]) => [i, f]));

export interface PivotParts {
  tableXml: string;
  cacheXml: string;
  recordsXml: string;
}

/** Dựng ba phần OOXML của một PivotTable từ kết quả đã tính. */
export function pivotPartsXml(p: PivotModel, layout: PivotLayout, src: PivotSource, cacheId: number, sourceSheet: string): PivotParts {
  const F = src.headers.length;
  const axisFields = new Set([...p.rows, ...p.cols, ...p.filters.map((f) => f.field)]);
  const groups = new Map<number, GroupInfo>();
  for (const f of axisFields) {
    const g = p.dateGroups?.[f];
    if (g) groups.set(f, groupInfo(src, f, g, f));
  }
  // sharedItems liệt kê cho trường trục (không nhóm): thứ tự gặp đầu tiên, không phân biệt hoa thường.
  const shared = new Map<number, { keys: Map<string, number>; xml: string[] }>();
  for (const f of axisFields) {
    if (groups.has(f)) continue;
    const keys = new Map<string, number>();
    const xml: string[] = [];
    for (const r of src.records) {
      const it = itemOf(r[f]);
      if (!keys.has(it.key)) {
        keys.set(it.key, xml.length);
        xml.push(pvXml(r[f]));
      }
    }
    shared.set(f, { keys, xml });
  }

  // Cache definition.
  const cacheFields = src.headers
    .map((h, f) => {
      const sh = shared.get(f);
      const attrs = sharedAttrs(src, f);
      const si = sh ? `<sharedItems${attrs ? ` ${attrs}` : ""} count="${sh.xml.length}">${sh.xml.join("")}</sharedItems>` : `<sharedItems${attrs ? ` ${attrs}` : ""}/>`;
      return `<cacheField name="${attrEsc(h)}" numFmtId="${src.records.some((r) => r[f].t === "d") ? 14 : 0}">${si}${groups.get(f)?.xml ?? ""}</cacheField>`;
    })
    .join("") +
    // Trường tính toán: nằm sau các trường dữ liệu, không có bản ghi (databaseField="0"), công thức theo tên trường.
    (p.calcFields ?? [])
      .map((c) => {
        const r = parseCalcFormula(c.formula, src.headers);
        return `<cacheField name="${attrEsc(c.name)}" numFmtId="0" formula="${attrEsc(r.ok ? calcToString(r.node, src.headers) : c.formula)}" databaseField="0"/>`;
      })
      .join("");
  const NC = p.calcFields?.length ?? 0;
  const ref = rangeA1(src.range);
  const cacheXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<pivotCacheDefinition xmlns="${NS_MAIN}" xmlns:r="${NS_R}" r:id="rId1" refreshOnLoad="1" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="${src.records.length}">` +
    `<cacheSource type="worksheet"><worksheetSource ref="${ref}" sheet="${attrEsc(sourceSheet)}"/></cacheSource>` +
    `<cacheFields count="${F + NC}">${cacheFields}</cacheFields></pivotCacheDefinition>`;

  // Records.
  const recParts: string[] = [];
  for (const r of src.records) {
    let row = "<r>";
    for (let f = 0; f < F; f++) {
      const sh = shared.get(f);
      row += sh ? `<x v="${sh.keys.get(itemOf(r[f]).key)}"/>` : pvXml(r[f]);
    }
    recParts.push(row + "</r>");
  }
  const recordsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotCacheRecords xmlns="${NS_MAIN}" xmlns:r="${NS_R}" count="${src.records.length}">${recParts.join("")}</pivotCacheRecords>`;

  // pivotField items: thứ tự hiển thị theo nhãn (layout.items); x = chỉ số sharedItems/groupItems.
  const itemPos = new Map<number, Map<string, number>>();
  const pivotFields = src.headers
    .map((_, f) => {
      const a: string[] = [];
      if (p.rows.includes(f)) a.push('axis="axisRow"');
      else if (p.cols.includes(f)) a.push('axis="axisCol"');
      else if (p.filters.some((x) => x.field === f)) a.push('axis="axisPage"');
      if (p.values.some((v) => v.calc === undefined && v.field === f)) a.push('dataField="1"');
      a.push('compact="0" outline="0" showAll="0"');
      const filt = p.filters.find((x) => x.field === f);
      const list = layout.items.get(f);
      if (!list) return `<pivotField ${a.join(" ")}/>`;
      const eff = filt ? effectiveFilter(filt, list) : null;
      const hide = eff?.keys && !eff.single ? eff.keys : null;
      if (hide) a.push('multipleItemSelectionAllowed="1"');
      if (!p.subtotals) a.push('defaultSubtotal="0"');
      if (p.rows.includes(f) || p.cols.includes(f)) {
        const desc = p.rows.includes(f) && p.sort.by === "value" ? p.sort.dir === "desc" : p.sort.by === "label" && p.sort.dir === "desc";
        a.push(`sortType="${desc ? "descending" : "ascending"}"`);
      }
      const pos = new Map<string, number>();
      const g = groups.get(f);
      let entries: string[];
      if (g) {
        // Mọi mục nhóm (kể cả nhóm trống) theo thứ tự groupItems; mục đầu/cuối là “<” và “>”.
        const total = g.group === "years" ? g.index.size + 2 : g.group === "quarters" ? 6 : 14;
        const keyAt = new Map([...g.index].map(([k, x]) => [x, k]));
        entries = [];
        for (let x = 0; x < total; x++) {
          const k = keyAt.get(x);
          // Bộ lọc nhiều mục trên trường nhóm: ẩn nhóm không chọn (kể cả mục “<”, “>” và nhóm trống).
          entries.push(`<item x="${x}"${hide && (!k || !hide.has(k)) ? ' h="1"' : ""}/>`);
        }
        for (const [k, x] of g.index) pos.set(k, x);
      } else {
        const sh = shared.get(f)!;
        entries = list.map((it, i) => {
          pos.set(it.key, i);
          return `<item x="${sh.keys.get(it.key)}"${hide && !hide.has(it.key) ? ' h="1"' : ""}/>`;
        });
      }
      itemPos.set(f, pos);
      if (p.subtotals) entries.push('<item t="default"/>');
      const sortScope =
        p.rows.includes(f) && p.sort.by === "value"
          ? '<autoSortScope><pivotArea dataOnly="0" outline="0" fieldPosition="0"><references count="1"><reference field="4294967294" count="1" selected="0"><x v="0"/></reference></references></pivotArea></autoSortScope>'
          : "";
      return `<pivotField ${a.join(" ")}><items count="${entries.length}">${entries.join("")}</items>${sortScope}</pivotField>`;
    })
    .join("") +
    (p.calcFields ?? [])
      .map((_, i) => `<pivotField${p.values.some((v) => v.calc === i) ? ' dataField="1"' : ""} compact="0" outline="0" dragToRow="0" dragToCol="0" dragToPage="0" showAll="0" defaultSubtotal="0"/>`)
      .join("");
  const ix = (f: number, k: string) => itemPos.get(f)?.get(k) ?? 0;
  const xEl = (v: number) => (v ? `<x v="${v}"/>` : "<x/>");

  // rowItems.
  const R = p.rows.length;
  let rowItems: string;
  if (R === 0) rowItems = '<rowItems count="1"><i/></rowItems>';
  else {
    const out: string[] = [];
    let prev: number[] = [];
    for (const rl of layout.rowLines) {
      if (rl.kind === "grand") {
        out.push('<i t="grand"><x/></i>');
        continue;
      }
      if (rl.kind === "sub") {
        out.push(`<i t="default"${rl.level ? ` r="${rl.level}"` : ""}>${xEl(ix(p.rows[rl.level], rl.path[rl.level]))}</i>`);
        continue;
      }
      const cur = rl.path.map((k, i) => ix(p.rows[i], k));
      let r = 0;
      while (r < cur.length - 1 && r < prev.length && prev[r] === cur[r]) r++;
      out.push(`<i${r ? ` r="${r}"` : ""}>${cur.slice(r).map(xEl).join("")}</i>`);
      prev = cur;
    }
    rowItems = `<rowItems count="${out.length}">${out.join("")}</rowItems>`;
  }
  const rowFields = R ? `<rowFields count="${R}">${p.rows.map((f) => `<field x="${f}"/>`).join("")}</rowFields>` : "";

  // colItems.
  const V = p.values.length;
  const C = p.cols.length;
  const colFieldIds = [...p.cols, ...(V > 1 ? [-2] : [])];
  const colFields = colFieldIds.length ? `<colFields count="${colFieldIds.length}">${colFieldIds.map((f) => `<field x="${f}"/>`).join("")}</colFields>` : "";
  let colItems: string;
  if (!colFieldIds.length) colItems = '<colItems count="1"><i/></colItems>';
  else {
    const out: string[] = [];
    let prev: number[] = [];
    for (const cl of layout.colLines) {
      const iAttr = cl.vi ? ` i="${cl.vi}"` : "";
      if (cl.kind === "grand") {
        out.push(`<i t="grand"${iAttr}><x/></i>`);
        continue;
      }
      if (cl.kind === "sub") {
        out.push(`<i t="default"${cl.level ? ` r="${cl.level}"` : ""}${iAttr}>${xEl(ix(p.cols[cl.level], cl.path[cl.level]))}</i>`);
        continue;
      }
      const cur = [...cl.path.map((k, i) => ix(p.cols[i], k)), ...(V > 1 ? [cl.vi] : [])];
      let r = 0;
      while (r < cur.length - 1 && r < prev.length && prev[r] === cur[r]) r++;
      out.push(`<i${r ? ` r="${r}"` : ""}${iAttr}>${cur.slice(r).map(xEl).join("")}</i>`);
      prev = cur;
    }
    colItems = `<colItems count="${out.length}">${out.join("")}</colItems>`;
  }

  const pageFields = p.filters.length
    ? `<pageFields count="${p.filters.length}">${p.filters
        .map((f) => {
          const eff = effectiveFilter(f, layout.items.get(f.field) ?? []);
          const single = eff.single ? ` item="${ix(f.field, eff.single)}"` : "";
          return `<pageField fld="${f.field}"${single} hier="-1"/>`;
        })
        .join("")}</pageFields>`
    : "";
  const SUBTOTAL: Record<PivotAgg, string> = { sum: "", count: ' subtotal="count"', average: ' subtotal="average"', min: ' subtotal="min"', max: ' subtotal="max"' };
  const dataFields = `<dataFields count="${V}">${p.values
    .map((v, i) => {
      const id = NUMFMT_ID[v.numFmt ?? defaultNumFmt(src, v)] ?? 0;
      const fld = v.calc !== undefined ? F + v.calc : v.field;
      const agg = v.calc !== undefined ? "" : SUBTOTAL[v.agg];
      const sa = v.showAs;
      let show = ' baseField="0" baseItem="0"';
      if (sa) {
        const bf = sa.baseField ?? 0;
        // baseItem: vị trí mục trong pivotField items; trước/sau là 1048828/1048829 như Excel.
        const bi = sa.baseItem === "prev" ? 1048828 : sa.baseItem === "next" ? 1048829 : sa.baseItem !== undefined ? ix(bf, sa.baseItem) : 0;
        show = ` showDataAs="${sa.type}" baseField="${bf}" baseItem="${bi}"`;
      }
      return `<dataField name="${attrEsc(layout.valueNames[i])}" fld="${fld}"${agg}${show}${id ? ` numFmtId="${id}"` : ""}/>`;
    })
    .join("")}</dataFields>`;

  const T = p.anchor.r + layout.tableRow;
  const loc: Range = { r1: T, c1: p.anchor.c, r2: p.anchor.r + layout.height - 1, c2: p.anchor.c + Math.max(1, layout.rowLabelCols + layout.colLines.length) - 1 };
  const levels = C + (V > 1 ? 1 : 0);
  const firstDataRow = levels === 0 ? 1 : levels + 1;
  const pageAttrs = p.filters.length ? ` rowPageCount="${p.filters.length}" colPageCount="1"` : "";
  const location = `<location ref="${rangeA1(loc)}" firstHeaderRow="1" firstDataRow="${firstDataRow}" firstDataCol="${layout.rowLabelCols}"${pageAttrs}/>`;
  const tableXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<pivotTableDefinition xmlns="${NS_MAIN}" name="${attrEsc(p.name)}" cacheId="${cacheId}" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" dataCaption="Giá trị" grandTotalCaption="${GRAND}" updatedVersion="6" minRefreshableVersion="3" useAutoFormatting="1" itemPrintTitles="1" createdVersion="6" indent="0" compact="0" compactData="0" outline="0" outlineData="0" multipleFieldFilters="0"${p.grandRows ? "" : ' rowGrandTotals="0"'}${p.grandCols ? "" : ' colGrandTotals="0"'}>` +
    location +
    `<pivotFields count="${F + NC}">${pivotFields}</pivotFields>` +
    rowFields +
    rowItems +
    colFields +
    colItems +
    pageFields +
    dataFields +
    `<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/>` +
    // Tùy chọn riêng của TAKI (Excel/LibreOffice bỏ qua phần mở rộng có uri lạ; extLst luôn là phần tử cuối).
    (p.autoRefresh ? `<extLst><ext uri="${TAKI_PIVOT_EXT_URI}" xmlns:taki="${TAKI_PIVOT_NS}"><taki:pivotOptions autoRefresh="1"/></ext></extLst>` : "") +
    `</pivotTableDefinition>`;
  return { tableXml, cacheXml, recordsXml };
}

/**
 * Chốt một lần vẽ: ghi vùng đã vẽ và dựng sẵn phần OOXML từ đúng kết quả đó. Khi lưu, tệp chứa PivotTable khớp
 * với ô trên sheet (không tính lại từ nguồn đã đổi sau lần vẽ — tránh đè lên ô người dùng mà không hỏi).
 */
export function finishPivot(p: PivotModel, layout: PivotLayout, src: PivotSource): void {
  p.extent = pivotExtent(p, layout);
  const parts = pivotPartsXml(p, layout, src, 0, src.sheet.name);
  p.src = { tableXml: parts.tableXml, cacheXml: parts.cacheXml, recordsXml: parts.recordsXml, cacheKey: `new:${p.id}`, cacheId: -1 };
  p.foreign = undefined;
  p.readOnly = undefined;
}

/* ---------- Chèn vào gói ---------- */

function insertPivotCaches(wbXml: string, entries: { cacheId: number; rid: string }[]): string {
  let xml = wbXml.replace(/<pivotCaches>[\s\S]*?<\/pivotCaches>/, "").replace(/<pivotCaches\/>/, "");
  if (!entries.length) return xml;
  if (!/xmlns:r="/.test(xml.slice(0, 1500))) xml = xml.replace(/<workbook\b/, `<workbook xmlns:r="${NS_R}"`);
  const el = `<pivotCaches>${entries.map((e) => `<pivotCache cacheId="${e.cacheId}" r:id="${e.rid}"/>`).join("")}</pivotCaches>`;
  const m = /<(smartTagPr|smartTagTypes|webPublishing|fileRecoveryPr|webPublishObjects|extLst)\b/.exec(xml);
  return m ? xml.slice(0, m.index) + el + xml.slice(m.index) : xml.replace("</workbook>", `${el}</workbook>`);
}

/**
 * Ghi PivotTable của model vào gói XLSX (ExcelJS không ghi). PivotTable từ tệp không sửa: ghi nguyên văn
 * (cache dùng chung giữ chung). Nguồn trỏ tới sheet không còn → bỏ phần pivot, giữ ô kết quả.
 */
export async function injectPivots(bytes: Uint8Array, model: WorkbookModel): Promise<Uint8Array> {
  const hosts = model.sheets.filter((s) => s.pivots?.length);
  if (!hosts.length) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  for (const n of Object.keys(zip.files)) if (/^xl\/(pivotTables|pivotCache)\//.test(n)) zip.remove(n);
  let ct = (await zip.file("[Content_Types].xml")!.async("string")).replace(/<Override PartName="\/xl\/(?:pivotTables|pivotCache)\/[^"]+"[^>]*\/>/g, "");
  const paths = await sheetPathsOf(zip);
  const wbRelsPath = "xl/_rels/workbook.xml.rels";
  const wbRels = parseRels(await zip.file(wbRelsPath)?.async("string")).filter((r) => r.type !== REL_PCD);
  const usedIds = new Set<number>();
  for (const s of hosts) for (const p of s.pivots!) if (p.src && p.src.cacheId >= 0) usedIds.add(p.src.cacheId);
  let nextCacheId = Math.max(0, ...usedIds) + 1;
  const caches: { cacheId: number; rid: string }[] = [];
  const cacheByKey = new Map<string, { cacheId: number; path: string }>();
  let cacheNo = 0;
  let tableNo = 0;
  const sheetNames = new Set(model.sheets.map((s) => s.name.toLowerCase()));

  const writeCache = (cacheXml: string, recordsXml: string | undefined, cacheId: number): string => {
    cacheNo++;
    const cPath = `xl/pivotCache/pivotCacheDefinition${cacheNo}.xml`;
    const rels: Rel[] = [];
    let xml = cacheXml;
    if (recordsXml) {
      const rid = /\sr:id="([^"]+)"/.exec(cacheXml.slice(0, cacheXml.indexOf(">", cacheXml.indexOf("<pivotCacheDefinition")) + 1))?.[1] ?? "rId1";
      if (!/\sr:id="/.test(cacheXml.slice(0, cacheXml.indexOf(">", cacheXml.indexOf("<pivotCacheDefinition")) + 1))) xml = xml.replace(/<pivotCacheDefinition\b/, `<pivotCacheDefinition r:id="${rid}"`);
      rels.push({ id: rid, type: REL_PCR, target: `pivotCacheRecords${cacheNo}.xml` });
      zip.file(`xl/pivotCache/pivotCacheRecords${cacheNo}.xml`, recordsXml);
      ct = addOverride(ct, `xl/pivotCache/pivotCacheRecords${cacheNo}.xml`, CT_PCR);
    } else xml = xml.replace(/(<pivotCacheDefinition\b[^>]*?)\s+r:id="[^"]*"/, "$1");
    zip.file(cPath, xml);
    if (rels.length) zip.file(relsPath(cPath), relsXml(rels));
    ct = addOverride(ct, cPath, CT_PCD);
    const rid = nextRid(wbRels);
    wbRels.push({ id: rid, type: REL_PCD, target: `pivotCache/pivotCacheDefinition${cacheNo}.xml` });
    caches.push({ cacheId, rid });
    return cPath;
  };

  for (const sheet of hosts) {
    const sPath = paths.get(sheet.name);
    if (!sPath) continue;
    const sRelsPath = relsPath(sPath);
    const sRels = parseRels(await zip.file(sRelsPath)?.async("string")).filter((r) => r.type !== REL_PT);
    for (const p of sheet.pivots!) {
      const srcRef = parseSourceRef(p.source, sheet.name);
      const internal = !!srcRef;
      if (internal && !sheetNames.has(srcRef!.sheet.toLowerCase())) continue;
      let src = p.src;
      if (!src) {
        // Chưa chốt lần vẽ (định nghĩa dựng bằng mã): chỉ ghi khi kết quả tính lại trùng đúng vùng đang có trên sheet.
        if (p.readOnly) continue;
        const res = computePivot(model, p, sheet.name);
        if (!res.ok) continue;
        const ext = pivotExtent(p, res.layout);
        if (!p.extent || rangeA1(ext) !== rangeA1(p.extent)) continue;
        const parts = pivotPartsXml(p, res.layout, res.src, 0, res.src.sheet.name);
        src = { tableXml: parts.tableXml, cacheXml: parts.cacheXml, recordsXml: parts.recordsXml, cacheKey: `new:${p.id}`, cacheId: -1 };
      }
      let cPath: string;
      let cacheId: number;
      const seen = cacheByKey.get(src.cacheKey);
      if (seen) ({ path: cPath, cacheId } = seen);
      else {
        cacheId = src.cacheId >= 0 ? src.cacheId : nextCacheId++;
        let cxml = src.cacheXml;
        if (/<worksheetSource\b/.test(cxml) && !/\srefreshOnLoad="/.test(cxml.slice(0, 2000))) cxml = cxml.replace(/<pivotCacheDefinition\b/, '<pivotCacheDefinition refreshOnLoad="1"');
        cPath = writeCache(cxml, src.recordsXml, cacheId);
        cacheByKey.set(src.cacheKey, { cacheId, path: cPath });
      }
      const tableXml = src.tableXml.replace(/(<pivotTableDefinition\b[^>]*?\scacheId=")\d+(")/, `$1${cacheId}$2`);
      tableNo++;
      const tPath = `xl/pivotTables/pivotTable${tableNo}.xml`;
      zip.file(tPath, tableXml);
      zip.file(relsPath(tPath), relsXml([{ id: "rId1", type: REL_PCD, target: `../pivotCache/${cPath.split("/").pop()}` }]));
      ct = addOverride(ct, tPath, CT_PT);
      sRels.push({ id: nextRid(sRels), type: REL_PT, target: `../pivotTables/pivotTable${tableNo}.xml` });
    }
    if (sRels.length) zip.file(sRelsPath, relsXml(sRels));
  }
  zip.file(wbRelsPath, relsXml(wbRels));
  const wbXml = (await zip.file("xl/workbook.xml")!.async("string")) ?? "";
  zip.file("xl/workbook.xml", insertPivotCaches(wbXml, caches));
  zip.file("[Content_Types].xml", ct);
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

/* ---------- Đọc PivotTable có sẵn ---------- */

function parseRef(ref: string): Range | null {
  const parts = ref.replace(/\$/g, "").split(":");
  const one = (s: string) => {
    const m = /^([A-Za-z]{1,3})(\d+)$/.exec(s);
    if (!m) return null;
    let c = 0;
    for (const ch of m[1].toUpperCase()) c = c * 26 + ch.charCodeAt(0) - 64;
    return [Number(m[2]) - 1, c - 1] as const;
  };
  const a = one(parts[0]);
  const b = parts[1] ? one(parts[1]) : a;
  if (!a || !b) return null;
  return { r1: Math.min(a[0], b[0]), c1: Math.min(a[1], b[1]), r2: Math.max(a[0], b[0]), c2: Math.max(a[1], b[1]) };
}

function sharedValues(cacheField: string): Pv[] {
  const si = /<sharedItems\b[^>]*>([\s\S]*?)<\/sharedItems>/.exec(cacheField)?.[1] ?? "";
  const out: Pv[] = [];
  for (const m of si.matchAll(/<(s|n|d|b|e|m)\b([^>]*?)\/>/g)) {
    const v = attrOf(m[2], "v");
    if (m[1] === "m") out.push({ t: "m", v: null });
    else if (m[1] === "n") out.push({ t: "n", v: Number(v) });
    else if (m[1] === "d") out.push({ t: "d", v: Date.parse(`${v}Z`) });
    else if (m[1] === "b") out.push({ t: "b", v: v === "1" || v === "true" });
    else out.push({ t: m[1] as PvT, v: v ?? "" });
  }
  return out;
}

/** Khung (kể cả vùng bộ lọc phía trên) và anchor của PivotTable gốc. */
function frameOf(tableXml: string): { anchor: { r: number; c: number }; extent: Range } | null {
  const loc = /<location\b[^>]*\/?>/.exec(tableXml)?.[0];
  const ref = loc && attrOf(loc, "ref");
  const rg = ref ? parseRef(ref) : null;
  if (!rg) return null;
  const pages = Number(attrOf(loc!, "rowPageCount") ?? 0) || 0;
  const r1 = Math.max(0, rg.r1 - (pages ? pages + 1 : 0));
  return { anchor: { r: r1, c: rg.c1 }, extent: { r1, c1: rg.c1, r2: rg.r2, c2: Math.max(rg.c2, pages ? rg.c1 + 1 : rg.c2) } };
}

/** Phân tích định nghĩa gốc thành PivotModel sửa được; trả lý do nếu ngoài phạm vi hỗ trợ. */
/** Phần mở rộng TAKI trong pivotTableDefinition (tùy chọn chỉ ứng dụng này dùng). */
export const TAKI_PIVOT_EXT_URI = "{6B1E7C3A-2D4F-4A8B-9C5E-7F0A1B2C3D4E}";
export const TAKI_PIVOT_NS = "urn:taki-office:pivot:1";

export function parsePivotDefinition(tableXml: string, cacheXml: string, sheetName: string): { model: Omit<PivotModel, "id" | "src">; reason?: string } {
  const frame = frameOf(tableXml) ?? { anchor: { r: 0, c: 0 }, extent: { r1: 0, c1: 0, r2: 0, c2: 0 } };
  const root = /<pivotTableDefinition\b[^>]*>/.exec(tableXml)?.[0] ?? "";
  const base: Omit<PivotModel, "id" | "src"> = {
    name: attrOf(root, "name") ?? "PivotTable",
    source: "",
    anchor: frame.anchor,
    extent: frame.extent,
    rows: [],
    cols: [],
    values: [],
    filters: [],
    subtotals: true,
    grandRows: attrOf(root, "rowGrandTotals") !== "0",
    grandCols: attrOf(root, "colGrandTotals") !== "0",
    sort: { by: "label", dir: "asc" },
  };
  const fail = (reason: string) => ({ model: base, reason });
  const ws = /<worksheetSource\b[^>]*\/?>/.exec(cacheXml)?.[0];
  if (!ws || !/<cacheSource\b[^>]*type="worksheet"/.test(cacheXml)) return fail("nguồn không phải vùng trong workbook");
  const wsRef = attrOf(ws, "ref");
  const wsSheet = attrOf(ws, "sheet");
  if (!wsRef || attrOf(ws, "r:id")) return fail("nguồn là tên vùng hoặc tệp ngoài");
  base.source = `${quoteSheet(wsSheet ?? sheetName)}!${wsRef}`;
  if (/<calculatedItems\b|<calculatedMembers\b|<cacheHierarchies\b/.test(tableXml + cacheXml)) return fail("có mục tính toán hoặc nguồn OLAP");
  if (/<filters\b/.test(tableXml)) return fail("có bộ lọc nhãn/giá trị/top 10");
  // Bố cục/định dạng TAKI không tái tạo: giữ nguyên văn, chỉ dựng lại khi người dùng sửa định nghĩa.
  const foreign: string[] = [];
  if (attrOf(root, "compact") !== "0" || attrOf(root, "outline") !== "0") foreign.push("bố cục dạng gọn/phác thảo");
  if (/<formats\b|<conditionalFormats\b/.test(tableXml)) foreign.push("định dạng riêng trong PivotTable");
  if (/<chartFormats\b/.test(tableXml)) foreign.push("có PivotChart");
  const style = attrOf(/<pivotTableStyleInfo\b[^>]*>/.exec(tableXml)?.[0] ?? "", "name");
  if (style && style !== "PivotStyleLight16") foreign.push(`kiểu ${style}`);
  const cacheFields = [...cacheXml.matchAll(/<cacheField\b(?:[^>]*?\/>|[^>]*>[\s\S]*?<\/cacheField>)/g)].map((m) => m[0]);
  // Trường tính toán (cacheField có formula, databaseField="0") — Excel đặt sau các trường dữ liệu.
  const isCalc = (cf: string) => /\sformula="/.test(cf.slice(0, cf.indexOf(">") + 1));
  const dbCount = cacheFields.findIndex(isCalc) < 0 ? cacheFields.length : cacheFields.findIndex(isCalc);
  if (cacheFields.slice(dbCount).some((cf) => !isCalc(cf))) return fail("trường tính toán xen giữa trường dữ liệu");
  const calcFields = cacheFields.slice(dbCount).map((cf) => {
    const tag = cf.slice(0, cf.indexOf(">") + 1);
    return { name: attrOf(tag, "name") ?? "", formula: attrOf(tag, "formula") ?? "" };
  });
  if (calcFields.length) base.calcFields = calcFields;
  {
    // Trường tính toán dùng hàm, hoặc tham chiếu trường tính toán khác: TAKI chưa tính được → chỉ xem (giữ nguyên).
    const dbNames = cacheFields.slice(0, dbCount).map((cf) => attrOf(cf.slice(0, cf.indexOf(">") + 1), "name") ?? "");
    const bad = calcFields.find((c) => !parseCalcFormula(c.formula, dbNames).ok);
    if (bad) return fail(`trường tính toán “${bad.name}” dùng hàm hoặc trường tính toán khác`);
  }
  const dateGroups: Record<number, PivotDateGroup> = {};
  for (const [i, cf] of cacheFields.entries()) {
    if (!/<fieldGroup\b/.test(cf)) continue;
    const fg = /<fieldGroup\b[^>]*>/.exec(cf)![0];
    const g = /<rangePr\b[^>]*groupBy="(\w+)"/.exec(cf)?.[1];
    if (attrOf(fg, "par") !== undefined || attrOf(fg, "base") !== String(i) || !g || !["years", "quarters", "months"].includes(g)) return fail("có nhóm mục chưa hỗ trợ");
    dateGroups[i] = g as PivotDateGroup;
  }
  if (Object.keys(dateGroups).length) base.dateGroups = dateGroups;
  const fieldIds = (tag: string) => [...(new RegExp(`<${tag}\\b[^>]*>([\\s\\S]*?)<\\/${tag}>`).exec(tableXml)?.[1] ?? "").matchAll(/<field\b[^>]*\bx="(-?\d+)"/g)].map((m) => Number(m[1]));
  const rows = fieldIds("rowFields");
  const cols = fieldIds("colFields");
  if (rows.includes(-2)) return fail("trường Giá trị nằm ở Hàng");
  base.rows = rows;
  base.cols = cols.filter((x) => x !== -2);
  const dfs = [...tableXml.matchAll(/<dataField\b[^>]*\/?>/g)].map((m) => m[0]);
  const pfs = [...tableXml.matchAll(/<pivotField\b(?:[^>]*?\/>|[^>]*>[\s\S]*?<\/pivotField>)/g)].map((m) => m[0]);
  /** Khóa mục tại vị trí `pos` trong pivotField items của trường fld (không nhóm). */
  const itemKeyAt = (fld: number, pos: number): string | null => {
    const its = [...(pfs[fld] ?? "").matchAll(/<item\b[^>]*\/?>/g)].map((x) => x[0]).filter((t) => !/\st="/.test(t));
    const t = its[pos];
    if (!t) return null;
    const pv = sharedValues(cacheFields[fld] ?? "")[Number(attrOf(t, "x"))];
    return pv ? itemOf(pv).key : null;
  };
  const SHOWAS = new Set(["percentOfTotal", "percentOfRow", "percentOfCol", "difference", "percentDiff", "runTotal"]);
  for (const d of dfs) {
    const sd = attrOf(d, "showDataAs");
    const sub = attrOf(d, "subtotal") ?? "sum";
    if (!["sum", "count", "average", "min", "max"].includes(sub)) return fail(`hàm tổng hợp ${sub}`);
    const nf = Number(attrOf(d, "numFmtId") ?? 0);
    if (nf && !NUMFMT_OF_ID[nf]) foreign.push("định dạng số riêng của giá trị");
    const fld = Number(attrOf(d, "fld"));
    const vf: PivotValueField = { field: fld, agg: sub as PivotAgg, name: attrOf(d, "name"), ...(NUMFMT_OF_ID[nf] ? { numFmt: NUMFMT_OF_ID[nf] } : {}) };
    if (fld >= dbCount) {
      if (sub !== "sum") return fail("trường tính toán tổng hợp khác Tổng");
      vf.field = 0;
      vf.calc = fld - dbCount;
      vf.agg = "sum";
    }
    if (sd && sd !== "normal") {
      if (!SHOWAS.has(sd)) return fail(`giá trị hiển thị dạng ${sd}`);
      const showAs: PivotShowAs = { type: sd as PivotShowAsType };
      if (sd === "difference" || sd === "percentDiff" || sd === "runTotal") {
        const bf = Number(attrOf(d, "baseField") ?? 0);
        if (dateGroups[bf]) return fail("giá trị dạng chênh lệch/cộng dồn theo trường nhóm ngày");
        showAs.baseField = bf;
        if (sd !== "runTotal") {
          const bi = Number(attrOf(d, "baseItem") ?? 0);
          if (bi === 1048828) showAs.baseItem = "prev";
          else if (bi === 1048829) showAs.baseItem = "next";
          else {
            const k = itemKeyAt(bf, bi);
            if (!k) return fail("mục gốc của chênh lệch không đọc được");
            showAs.baseItem = k;
          }
        }
      }
      vf.showAs = showAs;
    }
    base.values.push(vf);
  }
  for (const m of tableXml.matchAll(/<pageField\b[^>]*\/?>/g)) {
    const fld = Number(attrOf(m[0], "fld"));
    const sv = sharedValues(cacheFields[fld] ?? "");
    const pf = pfs[fld] ?? "";
    const its = [...pf.matchAll(/<item\b[^>]*\/?>/g)].map((x) => x[0]).filter((t) => !/\st="/.test(t));
    const g = dateGroups[fld];
    // groupItems: chỉ số → khóa nhóm (mục đầu “<…” và cuối “>…” không có khóa).
    const gLabels = g ? [...(/<groupItems\b[^>]*>([\s\S]*?)<\/groupItems>/.exec(cacheFields[fld] ?? "")?.[1] ?? "").matchAll(/<s\b[^>]*\bv="([^"]*)"/g)].map((x) => x[1]) : [];
    const keyOfItem = (x: number) => {
      if (g) {
        if (x <= 0 || x >= gLabels.length - 1) return null;
        return g === "years" ? `gy:${gLabels[x]}` : g === "quarters" ? `gq:${x}` : `gm:${x}`;
      }
      const pv = sv[x];
      return pv ? itemOf(pv).key : null;
    };
    const filt: PivotFilterField = { field: fld, include: null };
    const item = attrOf(m[0], "item");
    if (item !== undefined) {
      const t = its[Number(item)];
      const k = t ? keyOfItem(Number(attrOf(t, "x"))) : null;
      if (k) filt.include = [k];
    } else if (its.some((t) => attrOf(t, "h") === "1")) {
      const ex = its.filter((t) => attrOf(t, "h") === "1").map((t) => keyOfItem(Number(attrOf(t, "x")))).filter((k): k is string => !!k);
      if (ex.length) filt.exclude = ex;
    }
    base.filters.push(filt);
  }
  // Mục ẩn trên trường hàng/cột (lọc nhãn) chưa hỗ trợ.
  for (const f of [...base.rows, ...base.cols]) if (/\sh="1"/.test(pfs[f] ?? "")) return fail("có mục ẩn trong Hàng/Cột");
  if ([...base.rows, ...base.cols].some((f) => /defaultSubtotal="0"/.test(pfs[f] ?? ""))) base.subtotals = false;
  const firstRow = pfs[base.rows[0]] ?? "";
  if (/<autoSortScope\b/.test(firstRow)) base.sort = { by: "value", dir: attrOf(/<pivotField\b[^>]*>/.exec(firstRow)?.[0] ?? "", "sortType") === "ascending" ? "asc" : "desc" };
  else if (attrOf(/<pivotField\b[^>]*>/.exec(firstRow)?.[0] ?? "", "sortType") === "descending") base.sort = { by: "label", dir: "desc" };
  if (!base.values.length) return fail("không có trường giá trị");
  if (foreign.length) base.foreign = [...new Set(foreign)].join(", ");
  if (tableXml.includes(TAKI_PIVOT_EXT_URI) && /<[\w]+:pivotOptions\b[^>]*\sautoRefresh="1"/.test(tableXml)) base.autoRefresh = true;
  return { model: base };
}

/** Đọc mọi PivotTable trong gói: theo tên sheet chứa. */
export async function readPivots(bytes: Uint8Array): Promise<Map<string, PivotModel[]>> {
  const out = new Map<string, PivotModel[]>();
  const zip = await JSZip.loadAsync(bytes);
  if (!Object.keys(zip.files).some((n) => n.startsWith("xl/pivotTables/"))) return out;
  const wbXml = (await zip.file("xl/workbook.xml")?.async("string")) ?? "";
  const wbRels = parseRels(await zip.file("xl/_rels/workbook.xml.rels")?.async("string"));
  const cacheIdOf = new Map<string, number>();
  for (const m of wbXml.matchAll(/<pivotCache\b[^>]*\/?>/g)) {
    const rid = /\sr:id="([^"]+)"/.exec(m[0])?.[1];
    const rel = wbRels.find((r) => r.id === rid);
    if (rel) cacheIdOf.set(resolvePath("xl/workbook.xml", rel.target), Number(attrOf(m[0], "cacheId")));
  }
  const paths = await sheetPathsOf(zip);
  for (const [name, sPath] of paths) {
    const sRels = parseRels(await zip.file(relsPath(sPath))?.async("string"));
    for (const rel of sRels.filter((r) => r.type === REL_PT)) {
      const tPath = resolvePath(sPath, rel.target);
      const tableXml = await zip.file(tPath)?.async("string");
      if (!tableXml) continue;
      const tRels = parseRels(await zip.file(relsPath(tPath))?.async("string"));
      const cRel = tRels.find((r) => r.type === REL_PCD);
      if (!cRel) continue;
      const cPath = resolvePath(tPath, cRel.target);
      const cacheXml = await zip.file(cPath)?.async("string");
      if (!cacheXml) continue;
      const cRels = parseRels(await zip.file(relsPath(cPath))?.async("string"));
      const recRel = cRels.find((r) => r.type === REL_PCR);
      const recordsXml = recRel ? await zip.file(resolvePath(cPath, recRel.target))?.async("string") : undefined;
      const cacheId = cacheIdOf.get(cPath) ?? Number(attrOf(/<pivotTableDefinition\b[^>]*>/.exec(tableXml)?.[0] ?? "", "cacheId") ?? 0);
      const parsed = parsePivotDefinition(tableXml, cacheXml, name);
      const pm: PivotModel = { ...parsed.model, id: newPivotId(), src: { tableXml, cacheXml, recordsXml, cacheKey: cPath, cacheId } };
      if (parsed.reason) pm.readOnly = parsed.reason;
      const list = out.get(name) ?? [];
      list.push(pm);
      out.set(name, list);
    }
  }
  return out;
}

/**
 * Trong tệp, chỉ số trường của PivotTable là chỉ số **cacheField**, không phải cột nguồn. Hai thứ trùng nhau
 * khi cache vừa dựng; nhưng nếu nguồn đã chèn/xóa cột mà chưa làm mới (Excel/LibreOffice khớp trường theo tên),
 * cache giữ danh sách trường cũ. Sau khi nạp, đổi chỉ số cache → cột nguồn hiện tại theo **tên tiêu đề**.
 * Trường không còn trong tiêu đề → PivotTable chỉ xem (giữ nguyên văn).
 */
export function alignPivotFieldsToHeaders(model: WorkbookModel, host: SheetModel, p: PivotModel): void {
  if (p.readOnly || !p.src?.cacheXml) return;
  // Chỉ trường dữ liệu (trường tính toán tham chiếu theo tên, không theo cột).
  const names = [...p.src.cacheXml.matchAll(/<cacheField\b[^>]*>/g)].filter((m) => !/\sformula="/.test(m[0])).map((m) => attrOf(m[0], "name") ?? "");
  const ref = parseSourceRef(p.source, host.name);
  if (!ref || !names.length) return;
  const srcSheet = model.sheets.find((x) => x.name.toLowerCase() === ref.sheet.toLowerCase());
  if (!srcSheet) return;
  const headers: string[] = [];
  for (let c = ref.range.c1; c <= ref.range.c2; c++) {
    const v = srcSheet.cells.get(key(ref.range.r1, c))?.v;
    headers.push(v === null || v === undefined ? "" : String(v));
  }
  if (headers.length === names.length && headers.every((h, i) => h === names[i])) return;
  const norm = (x: string) => x.normalize("NFC").trim().toLocaleLowerCase("vi");
  const byName = new Map<string, number>();
  headers.forEach((h, i) => { if (h && !byName.has(h)) byName.set(h, i); });
  const byNorm = new Map<string, number>();
  headers.forEach((h, i) => { const k = norm(h); if (k && !byNorm.has(k)) byNorm.set(k, i); });
  const missing: string[] = [];
  const map = (f: number): number => {
    const n = names[f];
    const i = n === undefined ? undefined : byName.get(n) ?? byNorm.get(norm(n));
    if (i === undefined) {
      missing.push(n ?? `#${f}`);
      return -1;
    }
    return i;
  };
  const rows = p.rows.map(map);
  const cols = p.cols.map(map);
  const values = p.values.map((v) => {
    const out: PivotValueField = v.calc !== undefined ? { ...v } : { ...v, field: map(v.field) };
    if (v.showAs?.baseField !== undefined) out.showAs = { ...v.showAs, baseField: map(v.showAs.baseField) };
    return out;
  });
  const filters = p.filters.map((x) => ({ ...x, field: map(x.field) }));
  const dateGroups: NonNullable<PivotModel["dateGroups"]> = {};
  for (const [f, g] of Object.entries(p.dateGroups ?? {})) {
    const i = map(Number(f));
    if (i >= 0 && g) dateGroups[i] = g;
  }
  if (missing.length) {
    p.readOnly = `trường nguồn không còn: ${[...new Set(missing)].join(", ")}`;
    return;
  }
  p.rows = rows;
  p.cols = cols;
  p.values = values;
  p.filters = filters;
  p.dateGroups = Object.keys(dateGroups).length ? dateGroups : undefined;
}

/* ---------- Biến đổi phần gốc theo thao tác cấu trúc ---------- */

/** Áp phép biến đổi lên vùng location (sheet chứa) trong XML pivotTable gốc. */
export function transformPivotLocation(xml: string, fn: (ref: string) => string): string {
  return xml.replace(/(<location\b[^>]*\sref=")([^"]+)(")/, (_, a: string, ref: string, b: string) => `${a}${fn(ref)}${b}`);
}
/** Áp phép biến đổi lên nguồn (worksheetSource) trong XML cache gốc. fn nhận/trả "Sheet!A1:B2". */
export function transformPivotSource(xml: string, fn: (sheet: string, ref: string) => { sheet: string; ref: string }): string {
  return xml.replace(/<worksheetSource\b[^>]*\/?>/, (tag) => {
    const ref = attrOf(tag, "ref");
    const sheet = attrOf(tag, "sheet");
    if (!ref || sheet === undefined) return tag;
    const n = fn(sheet, ref);
    return tag.replace(/\sref="[^"]*"/, ` ref="${xmlEsc(n.ref)}"`).replace(/\ssheet="[^"]*"/, ` sheet="${xmlEsc(n.sheet)}"`);
  });
}

