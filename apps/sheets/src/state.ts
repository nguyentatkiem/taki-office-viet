import {
  colName,
  DEFAULT_COL_PX,
  DEFAULT_ROW_PX,
  key,
  parseRangeA1,
  snapshotSheet,
  clonePivot,
  type CellModel,
  type PivotModel,
  type Range,
  type SheetModel,
  type WorkbookModel,
} from "@taki/xlsx-gateway";
import { vnIncludes } from "@taki/vn-tools";
import { formatValue } from "@taki/xlsx-gateway";

export interface Selection {
  /** Ô hiện hành. */
  r: number;
  c: number;
  /** Vùng chọn (đã chuẩn hóa). */
  range: Range;
}

export interface Editing {
  r: number;
  c: number;
  text: string;
  /** enter: gõ đè (mũi tên chốt và di chuyển) · edit: F2/nhấp đúp (mũi tên di chuyển con trỏ). */
  mode: "enter" | "edit";
  source: "cell" | "bar";
}

export type CellChange = { sheet: number; k: string; before?: CellModel; after?: CellModel };
export interface WbSnap {
  sheets: SheetModel[];
  activeSheet: number;
  names?: Record<string, string>;
  nameDisplay?: Record<string, string>;
}
/** Trạng thái PivotTable của một sheet trước/sau (tự làm mới đi kèm một bước sửa ô). */
export interface PivotMeta {
  sheet: number;
  before?: PivotModel[];
  after?: PivotModel[];
}
export type HistoryEntry =
  | { kind: "cells"; label: string; changes: CellChange[]; pivots?: PivotMeta[] }
  | { kind: "wb"; label: string; before: WbSnap; after: WbSnap };

export function snapWorkbook(m: WorkbookModel): WbSnap {
  return { sheets: m.sheets.map(snapshotSheet), activeSheet: m.activeSheet, names: m.names ? { ...m.names } : undefined, nameDisplay: m.nameDisplay ? { ...m.nameDisplay } : undefined };
}
export function restoreWorkbook(m: WorkbookModel, s: WbSnap) {
  m.sheets = s.sheets.map(snapshotSheet);
  m.activeSheet = s.activeSheet;
  if (JSON.stringify(m.names ?? {}) !== JSON.stringify(s.names ?? {})) {
    m.names = s.names ? { ...s.names } : undefined;
    m.nameDisplay = s.nameDisplay ? { ...s.nameDisplay } : undefined;
    m.namesChanged = true;
  }
}

/** Áp trạng thái PivotTable đã ghi trong một bước hoàn tác. */
export function applyPivotMeta(m: WorkbookModel, metas: PivotMeta[] | undefined, dir: "forward" | "back") {
  for (const x of metas ?? []) {
    const sheet = m.sheets[x.sheet];
    if (!sheet) continue;
    const v = dir === "forward" ? x.after : x.before;
    sheet.pivots = v?.length ? v.map(clonePivot) : undefined;
  }
}

/** Áp một nhóm thay đổi ô (một bước hoàn tác). */
export function applyChanges(m: WorkbookModel, changes: CellChange[], dir: "forward" | "back") {
  const list = dir === "forward" ? changes : [...changes].reverse();
  for (const ch of list) {
    const sheet = m.sheets[ch.sheet];
    if (!sheet) continue;
    const v = dir === "forward" ? ch.after : ch.before;
    if (v) sheet.cells.set(ch.k, { ...v, style: v.style ? { ...v.style } : undefined, styleChanged: true });
    else sheet.cells.delete(ch.k);
  }
}

/* ---------- Bộ lọc ---------- */

export interface ColumnFilter {
  /** Giá trị hiển thị được giữ (null = tất cả). */
  values: Set<string> | null;
  contains: string;
}
export interface FilterState {
  /** Hàng tiêu đề (0-based) và vùng cột. */
  headerRow: number;
  c1: number;
  c2: number;
  cols: Record<number, ColumnFilter>;
}

export function isFilterActive(f: FilterState | undefined): boolean {
  return !!f && Object.values(f.cols).some((x) => x.values !== null || x.contains.trim() !== "");
}

export function rowPasses(sheet: SheetModel, r: number, f: FilterState): boolean {
  for (const [cs, cond] of Object.entries(f.cols)) {
    const text = formatValue(sheet.cells.get(key(r, Number(cs))));
    if (cond.values && !cond.values.has(text)) return false;
    if (cond.contains.trim() && !vnIncludes(text, cond.contains)) return false;
  }
  return true;
}

/** Hàng dữ liệu cuối trong vùng cột của bộ lọc. */
export function filterLastRow(sheet: SheetModel, f: FilterState): number {
  let last = f.headerRow;
  for (const k of sheet.cells.keys()) {
    const i = k.indexOf(",");
    const r = Number(k.slice(0, i));
    const c = Number(k.slice(i + 1));
    if (c >= f.c1 && c <= f.c2 && r > last) {
      const v = sheet.cells.get(k)?.v;
      if (v !== null && v !== undefined && v !== "") last = r;
    }
  }
  return last;
}

/** Trạng thái lọc đọc từ AutoFilter trong tệp. */
export function filterFromSheet(sheet: SheetModel): FilterState | undefined {
  if (!sheet.autoFilter) return undefined;
  const rg = parseRangeA1(sheet.autoFilter.replace(/\$/g, ""));
  if (!rg) return undefined;
  const cols: Record<number, ColumnFilter> = {};
  for (const [c, fc] of Object.entries(sheet.filterCols ?? {})) cols[Number(c)] = { values: fc.values ? new Set(fc.values) : null, contains: fc.contains ?? "" };
  return { headerRow: rg.r1, c1: rg.c1, c2: rg.c2, cols };
}

/** Ghi trạng thái lọc vào model (để lưu thành AutoFilter). Trả về true nếu có thay đổi thật. */
export function syncFilterToSheet(sheet: SheetModel, f: FilterState | undefined): boolean {
  let ref: string | undefined;
  let cols: SheetModel["filterCols"];
  let hidden: number[] | undefined;
  if (f) {
    const last = filterLastRow(sheet, f);
    ref = `${colName(f.c1)}${f.headerRow + 1}:${colName(f.c2)}${Math.max(last, f.headerRow + 1) + 1}`;
    const entries = Object.entries(f.cols).filter(([, x]) => x.values !== null || x.contains.trim() !== "");
    if (entries.length) {
      cols = {};
      for (const [c, x] of entries) cols[Number(c)] = { values: x.values ? [...x.values].sort() : null, contains: x.contains.trim() || undefined };
      hidden = [];
      for (let r = f.headerRow + 1; r <= last; r++) if (!rowPasses(sheet, r, f)) hidden.push(r);
    }
  }
  const sig = (a?: string, b?: unknown, h?: number[]) => JSON.stringify([a ?? null, b ?? null, h ?? []]);
  const before = sig(sheet.autoFilter?.replace(/\$/g, ""), sheet.filterCols, sheet.filterHidden);
  const after = sig(ref, cols, hidden);
  if (before === after) return false;
  sheet.autoFilter = ref;
  sheet.filterCols = cols;
  sheet.filterHidden = hidden;
  sheet.autoFilterChanged = true;
  return true;
}

/* ---------- Bố cục lưới ---------- */

export interface Layout {
  /** Hàng hiển thị (thứ tự thị giác → chỉ số thật). */
  rowMap: Int32Array;
  /** chỉ số thật → thị giác (-1 nếu ẩn). */
  rowVis: Int32Array;
  rowTops: Float64Array;
  colLefts: Float64Array;
  zoom: number;
  totalH: number;
  totalW: number;
  frozenRows: number; // số hàng thị giác bị cố định
  frozenCols: number;
  frozenH: number;
  frozenW: number;
  /** Số dòng dữ liệu sau lọc / tổng (để hiện "Đã lọc"). */
  filtered?: { shown: number; total: number };
}

export function computeLayout(sheet: SheetModel, zoom: number, filter: FilterState | undefined): Layout {
  const n = sheet.rowCount;
  const rowVis = new Int32Array(n).fill(-1);
  const map: number[] = [];
  const active = isFilterActive(filter);
  let shown = 0;
  let total = 0;
  let lastData = filter?.headerRow ?? 0;
  if (active && filter) {
    for (const k of sheet.cells.keys()) {
      const r = Number(k.slice(0, k.indexOf(",")));
      const c = Number(k.slice(k.indexOf(",") + 1));
      if (c >= filter.c1 && c <= filter.c2 && r > lastData) lastData = r;
    }
  }
  for (let r = 0; r < n; r++) {
    if (active && filter && r > filter.headerRow && r <= lastData) {
      total++;
      if (!rowPasses(sheet, r, filter)) continue;
      shown++;
    }
    rowVis[r] = map.length;
    map.push(r);
  }
  const rowMap = Int32Array.from(map);
  const rowTops = new Float64Array(rowMap.length + 1);
  for (let i = 0; i < rowMap.length; i++) rowTops[i + 1] = rowTops[i] + (sheet.rowHeights[rowMap[i]] ?? DEFAULT_ROW_PX) * zoom;
  const colLefts = new Float64Array(sheet.colCount + 1);
  for (let c = 0; c < sheet.colCount; c++) colLefts[c + 1] = colLefts[c] + (sheet.colWidths[c] ?? DEFAULT_COL_PX) * zoom;
  let frozenRows = 0;
  for (let r = 0; r < sheet.frozen.rows && r < n; r++) if (rowVis[r] >= 0) frozenRows = rowVis[r] + 1;
  const frozenCols = Math.min(sheet.frozen.cols, sheet.colCount);
  return {
    rowMap,
    rowVis,
    rowTops,
    colLefts,
    zoom,
    totalH: rowTops[rowMap.length],
    totalW: colLefts[sheet.colCount],
    frozenRows,
    frozenCols,
    frozenH: rowTops[frozenRows],
    frozenW: colLefts[frozenCols],
    filtered: active ? { shown, total } : undefined,
  };
}

/** Tìm chỉ số i lớn nhất sao cho arr[i] <= x. */
export function bsearch(arr: Float64Array, x: number): number {
  let lo = 0;
  let hi = arr.length - 2;
  if (hi < 0) return 0;
  while (lo < hi) {
    const mid = (lo + hi + 1) >> 1;
    if (arr[mid] <= x) lo = mid;
    else hi = mid - 1;
  }
  return lo;
}

export function rangeOf(sel: Selection): Range {
  return sel.range;
}

export function single(r: number, c: number): Selection {
  return { r, c, range: { r1: r, c1: c, r2: r, c2: c } };
}

export function parseMerges(sheet: SheetModel) {
  const masters = new Map<string, Range>();
  const slaves = new Map<string, string>();
  for (const m of sheet.merges) {
    const rg = parseRangeA1(m);
    if (!rg) continue;
    masters.set(key(rg.r1, rg.c1), rg);
    for (let r = rg.r1; r <= rg.r2; r++) for (let c = rg.c1; c <= rg.c2; c++) if (r !== rg.r1 || c !== rg.c1) slaves.set(key(r, c), key(rg.r1, rg.c1));
  }
  return { masters, slaves };
}

/** Thông điệp cho cảnh báo của gateway. */
export const WARNING_TEXT: Record<string, string> = {
  chartsMayBeLost: "Tệp có biểu đồ không đọc được. Biểu đồ đó có thể không được giữ khi lưu đè — nên dùng Lưu bản sao.",
  chartsReadOnly: "Một số biểu đồ dùng nguồn dữ liệu phức tạp: được hiển thị và giữ nguyên khi lưu nhưng chỉ di chuyển/đổi kích thước được, chưa sửa được dữ liệu.",
  pivotsMayBeLost: "Tệp có PivotTable không đọc được. PivotTable đó có thể mất khi lưu — nên dùng Lưu bản sao.",
  pivotsReadOnly: "Tệp có PivotTable dùng tính năng chưa hỗ trợ (trường tính toán, nguồn ngoài…): được giữ nguyên khi lưu, ô kết quả chỉ xem, Excel làm mới khi mở.",
  externalLinks: "Tệp có liên kết tới workbook khác. Liên kết ngoài không tự cập nhật; công thức hiển thị giá trị đã lưu.",
  macrosDropped: "Tệp có macro VBA. Macro không được chạy và sẽ không được giữ khi lưu.",
  commentsMayBeLost: "Tệp có ghi chú ô (comment/note). Ghi chú chưa được hỗ trợ và sẽ mất khi lưu đè — nên dùng Lưu bản sao.",
  drawingsMayBeLost: "Tệp có hình vẽ/ảnh. Một số đối tượng đồ họa có thể không được giữ khi lưu.",
  slicersMayBeLost: "Tệp có slicer/timeline, chưa được hỗ trợ.",
  conditionalFormatsMayChange: "Tệp có định dạng có điều kiện loại chưa hỗ trợ (thanh dữ liệu, bộ biểu tượng…): được giữ khi có thể nhưng chưa hiển thị.",
  sparklinesMayBeLost: "Tệp có sparkline, có thể không được giữ khi lưu.",
  staleFormulas: "Một số công thức dùng hàm chưa hỗ trợ — đang hiển thị giá trị đã lưu trong tệp (đánh dấu ◤ \"chưa tính lại\").",
  circularReferences: "Có tham chiếu vòng — các ô liên quan hiển thị #REF!.",
};
