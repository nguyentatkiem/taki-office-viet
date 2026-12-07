import { barBackground, iconSvg } from "./cfIcons";
import { forwardRef, useCallback, useEffect, useImperativeHandle, useMemo, useRef, useState } from "react";
import { Banner, Button, Field, FindBar, Modal, ToolButton, escapeHtml, isComposing, mod, printDocument, type EditorHandle, type EditorProps } from "@taki/ui";
import { parseNumber, vnFindAll, vnIncludes } from "@taki/vn-tools";
import {
  a1,
  cloneSheet,
  colName,
  csvToModel,
  DEFAULT_COL_PX,
  DEFAULT_ROW_PX,
  deleteCols,
  deleteRows,
  editText,
  formatValue,
  insertCols,
  insertRows,
  key,
  loadXlsx,
  modelSheetToCsv,
  newSheet,
  newWorkbook,
  normRange,
  offsetFormula,
  parseInput,
  parseKey,
  parseRangeA1,
  rangeA1,
  recalc,
  renameSheet,
  saveXlsx,
  sortRange,
  uniqueSheetName,
  usedExtent,
  validSheetName,
  type CellModel,
  type CellStyle,
  type Range,
  type SheetModel,
  type WorkbookModel,
  cloneWorkbook,
  applyBorders,
  cfEvaluator,
  chartData,
  chartSvg,
  dependents,
  deleteDefinedName,
  errorCells,
  errorRows,
  externalRefCells,
  formatAsTable,
  joinColumns,
  listOptions,
  newChart,
  parseSourceRef,
  pivotCutBy,
  pivotInRange,
  precedents,
  removeDuplicates,
  ruleAt,
  subtractRef,
  setDefinedName,
  textToColumns,
  trimNormalize,
  validateCell,
  type BorderMode,
  type CellEdit,
  type ChartModel,
  type ChartType,
  type ErrorRow,
  PIVOT_ERROR_TEXT,
  clonePivot,
  computePivot,
  finishPivot,
  newPivotId,
  pivotAt,
  quoteSheet,
  renderPivot,
  uniquePivotName,
  type PivotModel,
} from "@taki/xlsx-gateway";
import { PivotDialog, type PivotPlace } from "./PivotDialog";
import { AnalysisPanel, type AnalysisTab } from "./AnalysisPanel";
import { AiBatchSheet, sheetBatchRows } from "./AiBatchSheet";
import { CondFormatDialog, ErrorRowsDialog, JoinColumnsDialog, NamesDialog, RemoveDupsDialog, TableStyleDialog, TextToColumnsDialog, TraceDialog, ValidationDialog } from "./P1Dialogs";
import { CsvImportDialog, ImportSummary, type CsvImportDone } from "./CsvImport";
import { FilterMenu } from "./FilterMenu";
import { Grid } from "./Grid";
import { FORMAT_OPTIONS, Ribbon, type Act, type RibbonTab } from "./Ribbon";
import {
  applyChanges,
  applyPivotMeta,
  computeLayout,
  filterFromSheet,
  syncFilterToSheet,
  parseMerges,
  restoreWorkbook,
  single,
  snapWorkbook,
  WARNING_TEXT,
  type CellChange,
  type ColumnFilter,
  type Editing,
  type FilterState,
  type HistoryEntry,
  type PivotMeta,
  type Selection,
} from "./state";

const MAX_ROWS = 1048576;
const MAX_COLS = 16384;
/** Thanh trạng thái: tối đa 2 chữ số thập phân như Excel hiển thị (giá trị trong ô không bị làm tròn). */
const nfStatus = new Intl.NumberFormat("vi-VN", { maximumFractionDigits: 2 });

type Dialog =
  | null
  | { kind: "csv"; bytes: Uint8Array | null; name: string; mode: "open" | "insert" }
  | { kind: "summary"; result: CsvImportDone["outcome"]["result"] }
  | { kind: "sort"; range: Range; header: boolean; col: number; dir: "asc" | "desc" }
  | { kind: "size"; what: "col" | "row"; value: number }
  | { kind: "rename"; index: number; name: string }
  | { kind: "cf" | "dv" | "names" | "trace" }
  | { kind: "t2c"; col: number; rows: [number, number] }
  | { kind: "dups" | "join" | "table"; range: Range }
  | { kind: "errors"; rows: ErrorRow[]; range: Range; header: boolean }
  | { kind: "pivot"; draft: PivotModel; edit?: { sheet: number; id: string }; placeRef: string };

interface Clip {
  text: string;
  cells: (CellModel | undefined)[][];
  origin: { r: number; c: number };
  sheet: number;
  cut: boolean;
}

function fmtKey(numFmt: string | undefined): string {
  if (!numFmt) return "general";
  return FORMAT_OPTIONS.find((o) => o.fmt === numFmt)?.key ?? "custom";
}

function tsvParse(text: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let f = "";
  let q = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (q) {
      if (ch === '"' && text[i + 1] === '"') { f += '"'; i++; }
      else if (ch === '"') q = false;
      else f += ch;
    } else if (ch === '"' && f === "") q = true;
    else if (ch === "\t") { row.push(f); f = ""; }
    else if (ch === "\n" || ch === "\r") {
      if (ch === "\r" && text[i + 1] === "\n") i++;
      row.push(f); rows.push(row); row = []; f = "";
    } else f += ch;
  }
  if (f !== "" || row.length) { row.push(f); rows.push(row); }
  return rows;
}
const tsvCell = (s: string) => (/[\t\n\r"]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s);

/** Nguồn lớn hơn mức này: tự làm mới chỉ chạy khi sửa trực tiếp ô nguồn (không theo công thức). */
const AUTO_PIVOT_INDIRECT_MAX = 200_000;
function hasFormulaIn(sheet: { cells: Map<string, { f?: string }> }, rg: { r1: number; c1: number; r2: number; c2: number }): boolean {
  for (const [k, c] of sheet.cells) {
    if (!c.f) continue;
    const [r, cc] = parseKey(k);
    if (r >= rg.r1 && r <= rg.r2 && cc >= rg.c1 && cc <= rg.c2) return true;
  }
  return false;
}

/** Khóa so sánh định nghĩa PivotTable (bỏ các trường tạm: id, phần đã dựng, vùng, cờ). Nguồn chuẩn hóa kèm sheet. */
function pivotDefKey(p: PivotModel, hostName: string): string {
  const ref = parseSourceRef(p.source, hostName);
  const source = ref ? `${ref.sheet.toLowerCase()}!${rangeA1(ref.range)}` : p.source;
  const { name, rows, cols, values, filters, subtotals, grandRows, grandCols, sort, dateGroups, autoRefresh } = p;
  return JSON.stringify({ name, source, rows, cols, values, filters, subtotals, grandRows, grandCols, sort, dateGroups: dateGroups ?? null, autoRefresh: !!autoRefresh });
}

export const SheetEditor = forwardRef<EditorHandle, EditorProps>(function SheetEditor({ doc, host, active }, ref) {
  const modelRef = useRef<WorkbookModel>(newWorkbook());
  /** Bytes XLSX gốc: mỗi lần lưu dựng lại từ đây + toàn bộ thay đổi trong model (lưu không làm đổi model/hoàn tác). */
  const origBytesRef = useRef<Uint8Array | null>(null);
  const [ver, setVer] = useState(0);
  const bump = useCallback(() => setVer((v) => v + 1), []);
  const [loading, setLoading] = useState(true);
  const [loadError, setLoadError] = useState<string | null>(null);
  const [warnings, setWarnings] = useState<string[]>([]);
  const [sel, setSel] = useState<Selection>(single(0, 0));
  const [editing, setEditing] = useState<Editing | null>(null);
  const [scrollTarget, setScrollTarget] = useState<{ r: number; c: number; n: number } | null>(null);
  const [filters, setFilters] = useState<Record<number, FilterState>>({});
  const [filterMenu, setFilterMenu] = useState<{ c: number; rect: DOMRect } | null>(null);
  const [zoom, setZoom] = useState(1);
  const [showGrid, setShowGrid] = useState(true);
  const [showBar, setShowBar] = useState(true);
  const [tab, setTab] = useState<RibbonTab>("home");
  const [dialog, setDialog] = useState<Dialog>(null);
  const [find, setFind] = useState<{ replace: boolean; q: string; idx: number } | null>(null);
  const [painter, setPainter] = useState<{ style?: CellStyle; numFmt?: string } | null>(null);
  const [landscape, setLandscape] = useState<boolean | null>(null);
  const [printArea, setPrintArea] = useState<"sheet" | "selection">("sheet");
  const [ctx, setCtx] = useState<{ x: number; y: number } | null>(null);
  const [nameBox, setNameBox] = useState<string | null>(null);
  const [analysis, setAnalysis] = useState<{ open: boolean; tab: AnalysisTab }>({ open: false, tab: "chart" });
  const [selChart, setSelChart] = useState<string | null>(null);
  /** AG-07: vùng nguồn của lượt AI hàng loạt đang mở (cố định lúc mở). */
  // Trang giữ theo TÊN (không theo chỉ số: chèn/xóa/đổi thứ tự trang không làm ghi nhầm trang; đổi tên → đóng bảng).
  const [aiBatch, setAiBatch] = useState<{ sheet: string; range: Range; hidden: Set<number> } | null>(null);
  const [dvMenu, setDvMenu] = useState<{ rect: DOMRect; options: string[] } | null>(null);
  /** Bộ lọc đã đồng bộ vào model (để chỉ ghi AutoFilter khi người dùng thật sự đổi). */
  const syncedFilters = useRef<Record<number, FilterState | undefined>>({});
  const svgCache = useRef<{ ver: number; map: Map<string, string> }>({ ver: -1, map: new Map() });
  const undo = useRef<HistoryEntry[]>([]);
  const redo = useRef<HistoryEntry[]>([]);
  const clip = useRef<Clip | null>(null);
  const sinkRef = useRef<HTMLTextAreaElement>(null);
  const pickStart = useRef<number | null>(null);
  const csvFileInput = useRef<HTMLInputElement>(null);

  const model = modelRef.current;
  const si = Math.min(model.activeSheet, model.sheets.length - 1);
  const sheet = model.sheets[si];
  const readOnly = doc.readOnly || sheet.protected;
  const filter = filters[si];
  const layout = useMemo(() => computeLayout(sheet, zoom, filter), [sheet, zoom, filter, ver]); // eslint-disable-line react-hooks/exhaustive-deps
  const aiBatchSheet = aiBatch ? model.sheets.find((s) => s.name === aiBatch.sheet) : undefined;
  const aiBatchSkip = useCallback((r: number) => !!aiBatch?.hidden.has(r), [aiBatch]);
  const activeCell = sheet.cells.get(key(sel.r, sel.c));

  /* ---------- Tải tài liệu ---------- */
  useEffect(() => {
    let alive = true;
    (async () => {
      try {
        if (!doc.bytes) {
          modelRef.current = newWorkbook();
        } else if (doc.format === "csv" || doc.format === "tsv") {
          setDialog({ kind: "csv", bytes: doc.bytes, name: doc.displayName, mode: "open" });
          modelRef.current = newWorkbook();
        } else {
          const r = await loadXlsx(doc.bytes);
          if (!alive) return;
          modelRef.current = r.model;
          origBytesRef.current = doc.bytes.slice();
          setWarnings(r.warnings);
          loadFilters(r.model);
        }
      } catch (e) {
        setLoadError((e as Error).message || "Không đọc được bảng tính");
      } finally {
        if (alive) {
          setLoading(false);
          bump();
        }
      }
    })();
    return () => {
      alive = false;
    };
  }, []); // eslint-disable-line react-hooks/exhaustive-deps

  useEffect(() => {
    if (active && !dialog) sinkRef.current?.focus();
  }, [active, dialog, si]);

  /** Đọc trạng thái lọc từ model (AutoFilter trong tệp / sau hoàn tác) mà không đánh dấu thay đổi. */
  function loadFilters(m: WorkbookModel) {
    const f: Record<number, FilterState> = {};
    m.sheets.forEach((s, i) => {
      const x = filterFromSheet(s);
      if (x) f[i] = x;
    });
    syncedFilters.current = f;
    setFilters(f);
  }
  useEffect(() => {
    if (filters === syncedFilters.current) return;
    const prev = syncedFilters.current;
    syncedFilters.current = filters;
    let changed = false;
    const m = modelRef.current;
    const idx = new Set([...Object.keys(prev), ...Object.keys(filters)].map(Number));
    for (const i of idx) {
      if (prev[i] === filters[i] || !m.sheets[i]) continue;
      if (syncFilterToSheet(m.sheets[i], filters[i] ?? undefined)) changed = true;
    }
    if (changed && !doc.readOnly) host.changed();
  }, [filters]); // eslint-disable-line react-hooks/exhaustive-deps

  /* ---------- Lịch sử ---------- */
  const push = (e: HistoryEntry) => {
    undo.current.push(e);
    if (undo.current.length > 200) undo.current.shift();
    redo.current = [];
  };
  const afterMutation = () => {
    recalc(modelRef.current);
    host.changed();
    bump();
  };
  const guard = (): boolean => {
    if (readOnly) {
      host.notify(sheet.protected ? "Trang tính đang được bảo vệ — chỉ xem." : "Tài liệu đang ở chế độ chỉ xem.", "warning");
      return false;
    }
    return true;
  };
  const commitCells = (label: string, changes: CellChange[], internal = false) => {
    let list = changes;
    if (!internal) {
      // Ô trong PivotTable chỉ đổi qua Sửa/Làm mới PivotTable (như Excel).
      const m0 = modelRef.current;
      const kept = list.filter((c) => {
        const [r, cc] = parseKey(c.k);
        return !pivotAt(m0.sheets[c.sheet], r, cc);
      });
      if (kept.length !== list.length) host.notify("Không sửa trực tiếp được ô trong PivotTable — dùng Sửa PivotTable hoặc Làm mới.", "warning");
      list = kept;
    }
    const real = list.filter((c) => JSON.stringify(c.before ?? null) !== JSON.stringify(c.after ?? null) || c.before?.v instanceof Date || c.after?.v instanceof Date);
    if (!real.length) return;
    const m = modelRef.current;
    applyChanges(m, real, "forward");
    // Tự làm mới PivotTable có nguồn chứa ô vừa sửa.
    const metas: PivotMeta[] = [];
    if (!internal) {
      recalc(m);
      const touched = new Map<string, [number, number][]>();
      for (const c of real) {
        const nm = m.sheets[c.sheet]?.name.toLowerCase();
        if (nm) (touched.get(nm) ?? touched.set(nm, []).get(nm)!).push(parseKey(c.k));
      }
      m.sheets.forEach((hs, hi) => {
        const auto = (hs.pivots ?? []).filter((pv) => pv.autoRefresh && !pv.readOnly && !pv.foreign);
        if (!auto.length) return;
        const before = hs.pivots!.map(clonePivot);
        let any = false;
        for (const pv of auto) {
          const ref = parseSourceRef(pv.source, hs.name);
          if (!ref) continue;
          const cells = touched.get(ref.sheet.toLowerCase());
          const direct = !!cells?.some(([r, c]) => r >= ref.range.r1 && r <= ref.range.r2 && c >= ref.range.c1 && c <= ref.range.c2);
          // Gián tiếp: nguồn có công thức (giá trị có thể đổi sau khi tính lại). Bỏ qua với nguồn rất lớn
          // để mỗi lần gõ không phải tính lại cả PivotTable — khi đó dùng Làm mới (ghi trong chú thích tùy chọn).
          const srcSheet = m.sheets.find((x) => x.name.toLowerCase() === ref.sheet.toLowerCase());
          const area = (ref.range.r2 - ref.range.r1 + 1) * (ref.range.c2 - ref.range.c1 + 1);
          const indirect = !direct && !!srcSheet && area <= AUTO_PIVOT_INDIRECT_MAX && hasFormulaIn(srcSheet, ref.range);
          if (!direct && !indirect) continue;
          const res = computePivot(m, pv, hs.name);
          if (!res.ok) continue;
          const rr = renderPivot(hs, pv, res.layout);
          if (rr.overlap.length) {
            host.notify(`Không tự làm mới PivotTable “${pv.name}”: kết quả mới sẽ đè lên dữ liệu tại ${rr.overlap.slice(0, 3).join(", ")}.`, "warning");
            continue;
          }
          if (!rr.changes.length && !direct) continue;
          const extra = rr.changes.map((x) => ({ sheet: hi, ...x }));
          applyChanges(m, extra, "forward");
          real.push(...extra);
          finishPivot(pv, res.layout, res.src);
          any = true;
        }
        if (any) metas.push({ sheet: hi, before, after: hs.pivots!.map(clonePivot) });
      });
    }
    push({ kind: "cells", label, changes: real, pivots: metas.length ? metas : undefined });
    afterMutation();
  };
  const structural = (label: string, fn: () => void | false) => {
    const before = snapWorkbook(modelRef.current);
    if (fn() === false) return;
    const after = snapWorkbook(modelRef.current);
    push({ kind: "wb", label, before, after });
    // Bộ lọc theo chỉ số sheet: đọc lại từ model (thêm/xóa/di chuyển sheet làm lệch chỉ số) mà không ghi ngược.
    loadFilters(modelRef.current);
    afterMutation();
  };
  const doUndo = () => {
    const e = undo.current.pop();
    if (!e) return;
    if (e.kind === "cells") {
      applyChanges(modelRef.current, e.changes, "back");
      applyPivotMeta(modelRef.current, e.pivots, "back");
    } else {
      restoreWorkbook(modelRef.current, e.before);
      loadFilters(modelRef.current);
    }
    redo.current.push(e);
    afterMutation();
  };
  const doRedo = () => {
    const e = redo.current.pop();
    if (!e) return;
    if (e.kind === "cells") {
      applyChanges(modelRef.current, e.changes, "forward");
      applyPivotMeta(modelRef.current, e.pivots, "forward");
    } else {
      restoreWorkbook(modelRef.current, e.after);
      loadFilters(modelRef.current);
    }
    undo.current.push(e);
    afterMutation();
  };

  /* ---------- Chọn & cuộn ---------- */
  const select = (s: Selection, scroll = true) => {
    const r = Math.max(0, Math.min(s.r, MAX_ROWS - 1));
    const c = Math.max(0, Math.min(s.c, MAX_COLS - 1));
    const sh = modelRef.current.sheets[si];
    let grew = false;
    if (r >= sh.rowCount - 5) { sh.rowCount = Math.min(MAX_ROWS, r + 100); grew = true; }
    if (c >= sh.colCount - 2) { sh.colCount = Math.min(MAX_COLS, c + 10); grew = true; }
    if (grew) bump();
    setSel({ r, c, range: normRange(s.range) });
    if (scroll) setScrollTarget((t) => ({ r, c, n: (t?.n ?? 0) + 1 }));
  };

  const visibleStep = (r: number, dir: 1 | -1): number => {
    let n = r + dir;
    while (n >= 0 && n < sheet.rowCount && layout.rowVis[n] === -1) n += dir;
    return Math.max(0, Math.min(n, MAX_ROWS - 1));
  };

  const hasValue = (r: number, c: number) => {
    const v = sheet.cells.get(key(r, c))?.v;
    return v !== null && v !== undefined && v !== "";
  };
  /** Ctrl+mũi tên: nhảy tới mép vùng dữ liệu. */
  const jump = (r: number, c: number, dr: number, dc: number): [number, number] => {
    const ext = usedExtent(sheet);
    const maxR = Math.max(ext.rows, 1) - 1;
    const maxC = Math.max(ext.cols, 1) - 1;
    const inb = (rr: number, cc: number) => rr >= 0 && cc >= 0 && rr <= Math.max(maxR, r) && cc <= Math.max(maxC, c);
    let nr = r + dr, nc = c + dc;
    if (!inb(nr, nc)) return [Math.max(0, Math.min(nr, dr > 0 ? Math.max(maxR, r) : r)), Math.max(0, Math.min(nc, dc > 0 ? Math.max(maxC, c) : c))];
    const startFilled = hasValue(r, c) && hasValue(nr, nc);
    if (startFilled) {
      while (inb(nr + dr, nc + dc) && hasValue(nr + dr, nc + dc)) { nr += dr; nc += dc; }
      return [nr, nc];
    }
    while (inb(nr, nc) && !hasValue(nr, nc)) { nr += dr; nc += dc; }
    if (!inb(nr, nc)) return [dr ? (dr > 0 ? Math.max(maxR, r) : 0) : r, dc ? (dc > 0 ? Math.max(maxC, c) : 0) : c];
    return [nr, nc];
  };

  const currentRegion = (r: Range): Range => {
    let { r1, c1, r2, c2 } = r;
    for (let iter = 0; iter < 200; iter++) {
      let grown = false;
      const rowHas = (rr: number, a: number, b: number) => { for (let c = a; c <= b; c++) if (hasValue(rr, c)) return true; return false; };
      const colHas = (cc: number, a: number, b: number) => { for (let rr = a; rr <= b; rr++) if (hasValue(rr, cc)) return true; return false; };
      if (r1 > 0 && rowHas(r1 - 1, Math.max(0, c1 - 1), c2 + 1)) { r1--; grown = true; }
      if (rowHas(r2 + 1, Math.max(0, c1 - 1), c2 + 1)) { r2++; grown = true; }
      if (c1 > 0 && colHas(c1 - 1, Math.max(0, r1 - 1), r2 + 1)) { c1--; grown = true; }
      if (colHas(c2 + 1, Math.max(0, r1 - 1), r2 + 1)) { c2++; grown = true; }
      if (!grown) break;
    }
    return { r1, c1, r2, c2 };
  };

  /* ---------- Sửa ô ---------- */
  const startEdit = (mode: Editing["mode"], text?: string, source: Editing["source"] = "cell") => {
    if (!guard()) return;
    if (pivotAt(sheet, sel.r, sel.c)) {
      host.notify("Ô thuộc PivotTable — dùng Chèn → PivotTable để sửa, hoặc Dữ liệu → Làm mới PivotTable.", "info");
      return;
    }
    const m = parseMerges(sheet).slaves.get(key(sel.r, sel.c));
    const [r, c] = m ? parseKey(m) : [sel.r, sel.c];
    setEditing({ r, c, text: text ?? editText(sheet.cells.get(key(r, c))), mode, source });
    pickStart.current = null;
  };

  /** Ghi ô đang sửa; trả false khi giá trị bị xác thực dữ liệu từ chối (ô vẫn ở chế độ sửa). */
  const commitEdit = (move?: { dr: number; dc: number }): boolean => {
    const e = editing;
    if (!e) return true;
    setEditing(null);
    pickStart.current = null;
    const k = key(e.r, e.c);
    const before = sheet.cells.get(k);
    if (e.text !== editText(before)) {
      let after = parseInput(e.text, before) ?? undefined;
      if (after?.f) {
        const f = after.f;
        // Tự đóng ngoặc thiếu.
        const open = (f.match(/\(/g) ?? []).length - (f.match(/\)/g) ?? []).length;
        if (open > 0) after = { ...after, f: f + ")".repeat(open) };
      }
      const rule = ruleAt(sheet, e.r, e.c);
      const err = rule && rule.showErrorMessage !== false ? validateCell(rule, after, modelRef.current, sheet) : null;
      if (err) {
        host.notify(`${rule?.errorTitle ? `${rule.errorTitle}: ` : ""}${err}`, "error");
        setEditing(e);
        return false;
      }
      commitCells(`Sửa ${a1(e.r, e.c)}`, [{ sheet: si, k, before, after }]);
    }
    if (move) {
      const nr = move.dr ? (move.dr > 0 ? visibleStep(e.r, 1) : visibleStep(e.r, -1)) : e.r;
      select(single(nr, Math.max(0, e.c + move.dc)));
    }
    requestAnimationFrame(() => sinkRef.current?.focus());
    return true;
  };
  const cancelEdit = () => {
    setEditing(null);
    pickStart.current = null;
    sinkRef.current?.focus();
  };

  const onRefPick = (rg: Range): boolean => {
    if (!editing) return false;
    const t = editing.text;
    if (pickStart.current === null) {
      if (!/[=(,;+\-*/^&<>:]$/.test(t)) return false;
      pickStart.current = t.length;
    }
    const ref = rangeA1(rg);
    setEditing({ ...editing, text: t.slice(0, pickStart.current) + ref });
    return true;
  };

  /* ---------- Thao tác vùng ---------- */
  const rangeCells = (rg: Range, fn: (r: number, c: number) => void) => {
    const area = (rg.r2 - rg.r1 + 1) * (rg.c2 - rg.c1 + 1);
    if (area > sheet.cells.size * 2 && area > 5000) {
      for (const k of [...sheet.cells.keys()]) {
        const [r, c] = parseKey(k);
        if (r >= rg.r1 && r <= rg.r2 && c >= rg.c1 && c <= rg.c2) fn(r, c);
      }
    } else for (let r = rg.r1; r <= rg.r2; r++) for (let c = rg.c1; c <= rg.c2; c++) fn(r, c);
  };

  const clearRange = (rg: Range, label = "Xóa nội dung") => {
    if (!guard()) return;
    const ch: CellChange[] = [];
    rangeCells(rg, (r, c) => {
      const k = key(r, c);
      const b = sheet.cells.get(k);
      if (!b || b.v === null && !b.f) return;
      const after = b.style || b.numFmt ? { ...b, v: null, f: undefined, cached: undefined, t: "s" as const, stale: false } : undefined;
      ch.push({ sheet: si, k, before: b, after });
    });
    commitCells(label, ch);
  };

  /** Áp style/numFmt cho mọi ô trong vùng (giới hạn ô có dữ liệu nếu vùng quá lớn). */
  const styleRange = (label: string, fn: (c: CellModel) => CellModel) => {
    if (!guard()) return;
    const ch: CellChange[] = [];
    const rg = sel.range;
    const area = (rg.r2 - rg.r1 + 1) * (rg.c2 - rg.c1 + 1);
    const visit = (r: number, c: number) => {
      const k = key(r, c);
      const b = sheet.cells.get(k);
      const base: CellModel = b ?? { v: null, t: "s" };
      const a = fn({ ...base, style: { ...(base.style ?? {}) } });
      ch.push({ sheet: si, k, before: b, after: { ...a, styleChanged: true } });
    };
    if (area > 20000) rangeCells(rg, visit);
    else for (let r = rg.r1; r <= rg.r2; r++) for (let c = rg.c1; c <= rg.c2; c++) visit(r, c);
    commitCells(label, ch);
  };
  const toggleStyle = (prop: "bold" | "italic" | "underline" | "wrap", label: string) => {
    const on = !activeCell?.style?.[prop];
    styleRange(label, (c) => ({ ...c, style: { ...c.style, [prop]: on || undefined } }));
  };
  const setNumFmt = (fmt: string | undefined, label = "Định dạng số") => styleRange(label, (c) => ({ ...c, numFmt: fmt }));
  const changeDecimals = (delta: 1 | -1) => {
    const cur = activeCell?.numFmt ?? (typeof activeCell?.v === "number" && !Number.isInteger(activeCell.v) ? "0.00" : "0");
    const m = /^([^.]*?)(0+|#+)?(\.(0+))?(.*)$/.exec(cur.replace(/"[^"]*"/, (q) => q));
    const dec = (/\.(0+)/.exec(cur)?.[1].length ?? 0) + delta;
    if (dec < 0) return;
    let fmt: string;
    if (/\.(0+)/.test(cur)) fmt = cur.replace(/\.(0+)/, dec ? "." + "0".repeat(dec) : "");
    else fmt = cur.replace(/(0|#)(?!.*[0#])/, `$1${dec ? "." + "0".repeat(dec) : ""}`);
    void m;
    setNumFmt(fmt, "Đổi số thập phân");
  };

  const convertType = (to: "text" | "number") =>
    styleRange(to === "text" ? "Chuyển sang văn bản" : "Chuyển sang số", (c) => {
      if (c.f || c.v === null) return c;
      if (to === "text") return { ...c, v: formatValue(c), t: "s", numFmt: "@" };
      if (typeof c.v === "string") {
        const n = parseNumber(c.v, "vi");
        if (n.ok) return { ...c, v: n.value, t: "n", numFmt: c.numFmt === "@" ? undefined : c.numFmt };
      }
      return c;
    });

  /* ---------- Clipboard ---------- */
  const buildClip = (cut: boolean): Clip => {
    const rg = sel.range;
    const ext = usedExtent(sheet);
    const r2 = Math.min(rg.r2, Math.max(ext.rows - 1, rg.r1));
    const c2 = Math.min(rg.c2, Math.max(ext.cols - 1, rg.c1));
    const cells: (CellModel | undefined)[][] = [];
    const lines: string[] = [];
    for (let r = rg.r1; r <= r2; r++) {
      if (layout.rowVis[r] === -1) continue;
      const row: (CellModel | undefined)[] = [];
      const txt: string[] = [];
      for (let c = rg.c1; c <= c2; c++) {
        const cell = sheet.cells.get(key(r, c));
        row.push(cell ? { ...cell, style: cell.style ? { ...cell.style } : undefined } : undefined);
        txt.push(tsvCell(formatValue(cell)));
      }
      cells.push(row);
      lines.push(txt.join("\t"));
    }
    return { text: lines.join("\r\n"), cells, origin: { r: rg.r1, c: rg.c1 }, sheet: si, cut };
  };

  const pasteText = (text: string) => {
    if (!guard()) return;
    const internal = clip.current && clip.current.text.replace(/\r\n/g, "\n") === text.replace(/\r\n/g, "\n").replace(/\n$/, "") ? clip.current : null;
    const ch: CellChange[] = [];
    const r0 = sel.range.r1;
    const c0 = sel.range.c1;
    const touched = new Set<string>();
    const put = (r: number, c: number, after: CellModel | undefined) => {
      const k = key(r, c);
      touched.add(k);
      ch.push({ sheet: si, k, before: sheet.cells.get(k), after });
    };
    let rows = 0, cols = 0;
    if (internal) {
      const dr = r0 - internal.origin.r;
      const dc = c0 - internal.origin.c;
      // Dán lặp vào vùng chọn lớn hơn bội số (như Excel) nếu vừa khít.
      const h = internal.cells.length, w = internal.cells[0]?.length ?? 0;
      const selH = sel.range.r2 - sel.range.r1 + 1, selW = sel.range.c2 - sel.range.c1 + 1;
      const repR = selH % h === 0 && selH > h ? selH / h : 1;
      const repC = selW % w === 0 && selW > w ? selW / w : 1;
      for (let rr = 0; rr < repR; rr++) for (let cc = 0; cc < repC; cc++)
        internal.cells.forEach((row, i) => row.forEach((cell, j) => {
          const r = r0 + rr * h + i, c = c0 + cc * w + j;
          put(r, c, cell ? { ...cell, f: cell.f ? (internal.cut ? cell.f : offsetFormula(cell.f, dr + rr * h, dc + cc * w)) : undefined, styleChanged: true } : undefined);
        }));
      rows = h * repR; cols = w * repC;
      if (internal.cut) {
        // Cắt rồi dán (cùng hoặc khác sheet): xóa ô nguồn trên đúng sheet nguồn, một lần duy nhất.
        const srcSheet = modelRef.current.sheets[internal.sheet];
        if (srcSheet) {
          internal.cells.forEach((row, i) => row.forEach((_, j) => {
            const k = key(internal.origin.r + i, internal.origin.c + j);
            if (internal.sheet === si && touched.has(k)) return;
            ch.push({ sheet: internal.sheet, k, before: srcSheet.cells.get(k), after: undefined });
          }));
        }
        clip.current = null;
      }
    } else {
      const grid = tsvParse(text.replace(/\r?\n$/, ""));
      grid.forEach((row, i) => row.forEach((v, j) => {
        const k = key(r0 + i, c0 + j);
        put(r0 + i, c0 + j, parseInput(v, sheet.cells.get(k)) ?? undefined);
      }));
      rows = grid.length; cols = Math.max(0, ...grid.map((r) => r.length));
    }
    commitCells(`Dán ${rows}×${cols} ô`, ch);
    if (rows && cols) select({ r: r0, c: c0, range: { r1: r0, c1: c0, r2: r0 + rows - 1, c2: c0 + cols - 1 } }, false);
  };

  const fill = (target: Range, srcRange: Range = sel.range) => {
    if (!guard()) return;
    const ch: CellChange[] = [];
    const down = target.r2 > srcRange.r2;
    if (down) {
      for (let c = srcRange.c1; c <= srcRange.c2; c++) {
        const src: (CellModel | undefined)[] = [];
        for (let r = srcRange.r1; r <= srcRange.r2; r++) src.push(sheet.cells.get(key(r, c)));
        const nums = src.map((x) => (x && !x.f && typeof x.v === "number" ? x.v : null));
        const step = src.length >= 2 && nums.every((n) => n !== null) ? (nums[1]! - nums[0]!) : null;
        const isSeries = step !== null && nums.every((n, i) => i === 0 || Math.abs(n! - nums[i - 1]! - step) < 1e-9);
        for (let r = srcRange.r2 + 1; r <= target.r2; r++) {
          const i = (r - srcRange.r1) % src.length;
          const s = src[i];
          const k = key(r, c);
          let after: CellModel | undefined = s ? { ...s, style: s.style ? { ...s.style } : undefined, styleChanged: true } : undefined;
          if (after && s?.f) after.f = offsetFormula(s.f, r - (srcRange.r1 + i), 0);
          if (after && isSeries) after = { ...after, v: nums[nums.length - 1]! + step! * (r - srcRange.r2), t: "n" };
          ch.push({ sheet: si, k, before: sheet.cells.get(k), after });
        }
      }
    } else {
      for (let r = srcRange.r1; r <= srcRange.r2; r++) {
        const src: (CellModel | undefined)[] = [];
        for (let c = srcRange.c1; c <= srcRange.c2; c++) src.push(sheet.cells.get(key(r, c)));
        for (let c = srcRange.c2 + 1; c <= target.c2; c++) {
          const i = (c - srcRange.c1) % src.length;
          const s = src[i];
          const k = key(r, c);
          const after: CellModel | undefined = s ? { ...s, f: s.f ? offsetFormula(s.f, 0, c - (srcRange.c1 + i)) : undefined, styleChanged: true } : undefined;
          ch.push({ sheet: si, k, before: sheet.cells.get(k), after });
        }
      }
    }
    commitCells("Điền", ch);
    select({ r: sel.r, c: sel.c, range: normRange({ r1: srcRange.r1, c1: srcRange.c1, r2: target.r2, c2: target.c2 }) }, false);
  };

  /* ---------- Cấu trúc ---------- */
  const insDel = (what: "insRowAbove" | "insRowBelow" | "insColLeft" | "insColRight" | "delRow" | "delCol") => {
    if (!guard()) return;
    const rg = sel.range;
    const m = modelRef.current;
    const sh = m.sheets[si];
    const nRows = rg.r2 - rg.r1 + 1;
    const nCols = rg.c2 - rg.c1 + 1;
    if ((what === "delRow" && nRows > 5000) || (what === "delCol" && nCols > 500)) {
      host.notify("Vùng chọn quá lớn để xóa một lần.", "warning");
      return;
    }
    // Như Excel: không chèn/xóa hàng cột cắt ngang PivotTable (chỉ trước/sau nó).
    const rows = what.includes("Row");
    const at = what === "insRowBelow" ? rg.r2 + 1 : what === "insColRight" ? rg.c2 + 1 : rows ? rg.r1 : rg.c1;
    const span = what.startsWith("del") ? (rows ? nRows : nCols) : 0;
    const cuts = pivotCutBy(sh, rows ? "rows" : "cols", at, span);
    if (cuts) {
      host.notify(`Không ${span ? "xóa" : "chèn"} ${rows ? "hàng" : "cột"} cắt ngang PivotTable “${cuts.name}” — hãy di chuyển hoặc xóa PivotTable trước.`, "warning");
      return;
    }
    structural(
      { insRowAbove: "Chèn hàng", insRowBelow: "Chèn hàng", insColLeft: "Chèn cột", insColRight: "Chèn cột", delRow: "Xóa hàng", delCol: "Xóa cột" }[what],
      () => {
        if (what === "insRowAbove") insertRows(m, sh, rg.r1, Math.min(nRows, 1000));
        if (what === "insRowBelow") insertRows(m, sh, rg.r2 + 1, Math.min(nRows, 1000));
        if (what === "insColLeft") insertCols(m, sh, rg.c1, Math.min(nCols, 100));
        if (what === "insColRight") insertCols(m, sh, rg.c2 + 1, Math.min(nCols, 100));
        if (what === "delRow") deleteRows(m, sh, rg.r1, nRows);
        if (what === "delCol") deleteCols(m, sh, rg.c1, nCols);
      },
    );
    for (const s2 of modelRef.current.sheets)
      for (const pv of s2.pivots ?? [])
        if (pv.notice) {
          host.notify(pv.notice, "warning");
          pv.notice = undefined;
        }
    const nf = filterFromSheet(modelRef.current.sheets[si]);
    setFilters((f) => {
      const n = { ...f };
      if (nf) n[si] = nf;
      else delete n[si];
      syncedFilters.current = n;
      return n;
    });
  };

  const doSort = (range: Range, col: number, dir: "asc" | "desc", header: boolean) => {
    if (!guard()) return;
    const pvIn = pivotInRange(sheet, range);
    if (pvIn) return host.notify(`Không sắp xếp được vùng có PivotTable “${pvIn.name}” — dùng tùy chọn Sắp xếp trong Sửa PivotTable.`, "warning");
    const ch: CellChange[] = [];
    const before = new Map<string, CellModel | undefined>();
    for (let r = range.r1; r <= range.r2; r++) for (let c = range.c1; c <= range.c2; c++) before.set(key(r, c), sheet.cells.get(key(r, c)));
    sortRange(sheet, range, col, dir, header);
    for (const [k, b] of before) {
      const a = sheet.cells.get(k);
      if (a !== b) ch.push({ sheet: si, k, before: b, after: a });
    }
    // Hoàn trả để commitCells áp lại thành một bước hoàn tác.
    for (const [k, b] of before) {
      if (b) sheet.cells.set(k, b);
      else sheet.cells.delete(k);
    }
    commitCells(`Sắp xếp ${rangeA1(range)}`, ch);
    host.notify(`Đã sắp xếp ${rangeA1(range)} theo cột ${colName(col)}${header ? " (giữ hàng tiêu đề)" : ""}. Có thể hoàn tác bằng Ctrl+Z.`, "success");
  };

  const openSort = (dir: "asc" | "desc") => {
    const rg = sel.range.r1 === sel.range.r2 && sel.range.c1 === sel.range.c2 ? currentRegion(sel.range) : sel.range;
    const ext = usedExtent(sheet);
    const range = { ...rg, r2: Math.min(rg.r2, Math.max(ext.rows - 1, rg.r1)), c2: Math.min(rg.c2, Math.max(ext.cols - 1, rg.c1)) };
    const first = sheet.cells.get(key(range.r1, sel.c));
    const second = sheet.cells.get(key(range.r1 + 1, sel.c));
    const header = !!first && first.t === "s" && (!second || second.t !== "s" || !!first.style?.bold);
    setDialog({ kind: "sort", range, header, col: Math.min(Math.max(sel.c, range.c1), range.c2), dir });
  };

  const toggleFilter = () => {
    if (filter) {
      setFilters((f) => {
        const n = { ...f };
        delete n[si];
        return n;
      });
      return;
    }
    const rg = sel.range.r1 === sel.range.r2 && sel.range.c1 === sel.range.c2 ? currentRegion(sel.range) : sel.range;
    const ext = usedExtent(sheet);
    if (!ext.rows) {
      host.notify("Trang tính chưa có dữ liệu để lọc.", "info");
      return;
    }
    setFilters((f) => ({ ...f, [si]: { headerRow: rg.r1, c1: rg.c1, c2: Math.min(rg.c2, Math.max(ext.cols - 1, rg.c1)), cols: {} } }));
  };

  const freeze = (v: "row" | "col" | "sel" | "none") => {
    if (!guard()) return;
    structural("Cố định ô", () => {
      const sh = modelRef.current.sheets[si];
      sh.frozen = v === "row" ? { rows: 1, cols: 0 } : v === "col" ? { rows: 0, cols: 1 } : v === "sel" ? { rows: sel.r, cols: sel.c } : { rows: 0, cols: 0 };
    });
  };

  const toggleMerge = () => {
    if (!guard()) return;
    const merges = parseMerges(sheet);
    const masterKey = merges.slaves.get(key(sel.r, sel.c)) ?? (merges.masters.has(key(sel.r, sel.c)) ? key(sel.r, sel.c) : null);
    if (masterKey) {
      const rg = merges.masters.get(masterKey)!;
      structural("Tách ô", () => {
        const sh = modelRef.current.sheets[si];
        sh.merges = sh.merges.filter((m) => parseRangeA1(m) && rangeA1(parseRangeA1(m)!) !== rangeA1(rg));
      });
      return;
    }
    const rg = sel.range;
    if (rg.r1 === rg.r2 && rg.c1 === rg.c2) return;
    if ((rg.r2 - rg.r1 + 1) * (rg.c2 - rg.c1 + 1) > 10000) return host.notify("Vùng gộp quá lớn.", "warning");
    const overlaps = [...merges.masters.values()].some((m) => !(m.r2 < rg.r1 || m.r1 > rg.r2 || m.c2 < rg.c1 || m.c1 > rg.c2));
    if (overlaps) return host.notify("Vùng chọn chồng lên ô đã gộp. Hãy tách trước.", "warning");
    let others = 0;
    for (let r = rg.r1; r <= rg.r2; r++) for (let c = rg.c1; c <= rg.c2; c++) if ((r !== rg.r1 || c !== rg.c1) && hasValue(r, c)) others++;
    const run = () =>
      structural("Gộp ô", () => {
        const sh = modelRef.current.sheets[si];
        for (let r = rg.r1; r <= rg.r2; r++) for (let c = rg.c1; c <= rg.c2; c++) if (r !== rg.r1 || c !== rg.c1) sh.cells.delete(key(r, c));
        const k = key(rg.r1, rg.c1);
        const m = sh.cells.get(k) ?? { v: null, t: "s" as const };
        sh.cells.set(k, { ...m, style: { ...m.style, align: "center", valign: "middle" }, styleChanged: true });
        sh.merges = [...sh.merges, rangeA1(rg)];
      });
    if (others) void host.confirm(`Gộp ô chỉ giữ giá trị ô trên cùng bên trái. ${others} ô khác sẽ bị xóa nội dung. Tiếp tục?`, { title: "Gộp ô", okLabel: "Gộp" }).then((ok) => ok && run());
    else run();
  };

  /* ---------- Sheet ---------- */
  const visibleSheets = model.sheets.map((s, i) => ({ s, i })).filter((x) => x.s.state === "visible");
  const switchSheet = (i: number) => {
    if (i === si) return;
    // Giá trị đang sửa bị xác thực từ chối → ở lại sheet hiện tại (không để ô sửa dở "trôi" sang sheet khác).
    if (editing && !commitEdit()) return;
    modelRef.current.activeSheet = i;
    // Trạng thái gắn với sheet cũ: biểu đồ đang chọn, menu lọc/danh sách, menu ngữ cảnh.
    setSelChart(null);
    setFilterMenu(null);
    setDvMenu(null);
    setCtx(null);
    setSel(single(0, 0));
    setScrollTarget((t) => ({ r: 0, c: 0, n: (t?.n ?? 0) + 1 }));
    bump();
  };
  const addSheet = () => {
    if (doc.readOnly) return;
    structural("Thêm trang tính", () => {
      const m = modelRef.current;
      const name = uniqueSheetName(`Trang tính ${m.sheets.length + 1}`, m.sheets.map((s) => s.name));
      m.sheets.splice(si + 1, 0, newSheet(name));
      m.activeSheet = si + 1;
    });
    setSel(single(0, 0));
  };
  const dupSheet = (i: number) => {
    if (doc.readOnly) return;
    structural("Nhân bản trang tính", () => {
      const m = modelRef.current;
      const base = m.sheets[i];
      m.sheets.splice(i + 1, 0, cloneSheet(base, uniqueSheetName(`${base.name.slice(0, 24)} (bản sao)`, m.sheets.map((s) => s.name))));
      m.activeSheet = i + 1;
    });
  };
  const delSheet = async (i: number) => {
    if (doc.readOnly) return;
    if (visibleSheets.length <= 1) return host.notify("Workbook phải còn ít nhất một trang tính hiển thị.", "warning");
    const name = model.sheets[i].name;
    if (!(await host.confirm(`Xóa trang tính “${name}”? Có thể hoàn tác bằng Ctrl+Z trước khi lưu.`, { title: "Xóa trang tính", okLabel: "Xóa", danger: true }))) return;
    structural("Xóa trang tính", () => {
      const m = modelRef.current;
      m.sheets.splice(i, 1);
      const nextVisible = m.sheets.findIndex((s, j) => j >= Math.min(i, m.sheets.length - 1) && s.state === "visible");
      m.activeSheet = nextVisible >= 0 ? nextVisible : m.sheets.findIndex((s) => s.state === "visible");
    });
  };
  const moveSheet = (i: number, dir: -1 | 1) => {
    if (doc.readOnly) return;
    const j = i + dir;
    if (j < 0 || j >= model.sheets.length) return;
    structural("Di chuyển trang tính", () => {
      const m = modelRef.current;
      const [s] = m.sheets.splice(i, 1);
      m.sheets.splice(j, 0, s);
      m.activeSheet = j;
    });
  };
  const hideSheet = (i: number) => {
    if (doc.readOnly) return;
    if (visibleSheets.length <= 1) return host.notify("Không thể ẩn trang tính hiển thị cuối cùng.", "warning");
    structural("Ẩn trang tính", () => {
      const m = modelRef.current;
      m.sheets[i].state = "hidden";
      m.activeSheet = m.sheets.findIndex((s) => s.state === "visible");
    });
  };
  const unhideSheet = (i: number) =>
    structural("Hiện trang tính", () => {
      const m = modelRef.current;
      m.sheets[i].state = "visible";
      m.activeSheet = i;
    });
  const doRename = (i: number, name: string) => {
    const m = modelRef.current;
    const err = validSheetName(name, m.sheets.filter((_, j) => j !== i).map((s) => s.name));
    if (err) {
      host.notify(err === "duplicate" ? "Tên trang tính đã tồn tại." : err === "length" ? "Tên trang tính phải từ 1 đến 31 ký tự." : "Tên trang tính không được chứa : \\ / ? * [ ]", "error");
      return false;
    }
    if (name.trim() === m.sheets[i].name) return true;
    structural("Đổi tên trang tính", () => renameSheet(m, m.sheets[i], name.trim()));
    return true;
  };
  const [tabMenu, setTabMenu] = useState<{ i: number; x: number; y: number } | null>(null);
  const tabsScroll = useRef<HTMLDivElement>(null);

  /* ---------- CSV ---------- */
  const onCsvImported = ({ outcome, target }: CsvImportDone) => {
    const mode = dialog?.kind === "csv" ? dialog.mode : "insert";
    setDialog({ kind: "summary", result: outcome.result });
    if (mode === "open") {
      modelRef.current = outcome.model;
      recalc(modelRef.current);
      undo.current = [];
      redo.current = [];
      setSel(single(1, 0));
      bump();
      return;
    }
    if (!guard()) return;
    if (target === "new") {
      structural("Nhập CSV", () => {
        const m = modelRef.current;
        const names = m.sheets.map((s) => s.name);
        outcome.model.sheets.forEach((s, j) => {
          s.name = uniqueSheetName(s.name, names);
          names.push(s.name);
          m.sheets.splice(si + 1 + j, 0, s);
        });
        m.activeSheet = si + 1;
      });
      setSel(single(1, 0));
    } else {
      const src = outcome.model.sheets[0];
      const ch: CellChange[] = [];
      for (const [k, cell] of src.cells) {
        const [r, c] = parseKey(k);
        const kk = key(sel.r + r, sel.c + c);
        ch.push({ sheet: si, k: kk, before: sheet.cells.get(kk), after: { ...cell, styleChanged: true } });
      }
      commitCells("Nhập CSV", ch);
    }
  };
  const cancelCsvOpen = () => {
    if (dialog?.kind === "csv" && dialog.mode === "open" && doc.bytes) {
      const out = csvToModel(doc.bytes, { schema: "raw", delimiter: doc.format === "tsv" ? "\t" : undefined });
      modelRef.current = out.model;
      host.notify("Đã mở dạng văn bản thô: mọi cột giữ nguyên chuỗi.", "info");
      bump();
    }
    setDialog(null);
  };

  /* ---------- Xuất / in ---------- */
  const printHtml = (): { html: string; landscape: boolean } => {
    const ext = usedExtent(sheet);
    const rg = printArea === "selection" ? sel.range : { r1: 0, c1: 0, r2: Math.max(0, ext.rows - 1), c2: Math.max(0, ext.cols - 1) };
    const r2 = Math.min(rg.r2, Math.max(ext.rows - 1, rg.r1));
    const c2 = Math.min(rg.c2, Math.max(ext.cols - 1, rg.c1));
    let totalW = 0;
    for (let c = rg.c1; c <= c2; c++) totalW += sheet.colWidths[c] ?? DEFAULT_COL_PX;
    const land = landscape ?? totalW > 700;
    const merges = parseMerges(sheet);
    const rows: string[] = [];
    for (let r = rg.r1; r <= r2; r++) {
      if (layout.rowVis[r] === -1) continue;
      const tds: string[] = [];
      for (let c = rg.c1; c <= c2; c++) {
        const k = key(r, c);
        if (merges.slaves.has(k)) continue;
        const m = merges.masters.get(k);
        const cell = sheet.cells.get(k);
        const st = cell?.style;
        const cfs = cfEval ? cfEval(r, c, cell) : null;
        const css: string[] = [];
        const num = cell && (cell.t === "n" || cell.t === "d");
        const bw: Record<string, string> = { thin: "0.75pt solid", medium: "1.5pt solid", thick: "2.25pt solid", double: "2.25pt double", dotted: "0.75pt dotted", dashed: "0.75pt dashed" };
        for (const side of ["top", "bottom", "left", "right"] as const) {
          const line = st?.border?.[side];
          if (line) css.push(`border-${side}:${bw[line] ?? "0.75pt solid"} #000`);
        }
        if (cfs?.fill) css.push(`background:${cfs.fill}`);
        if (cfs?.color) css.push(`color:${cfs.color}`);
        if (cfs?.bold) css.push("font-weight:700");
        css.push(`text-align:${st?.align ?? (num ? "right" : "left")}`);
        if (st?.bold) css.push("font-weight:700");
        if (st?.italic) css.push("font-style:italic");
        if (st?.underline) css.push("text-decoration:underline");
        if (st?.color && !cfs?.color) css.push(`color:${st.color}`);
        if (st?.fill && !cfs?.fill) css.push(`background:${st.fill}`);
        if (st?.fontSize) css.push(`font-size:${st.fontSize}pt`);
        if (st?.wrap) css.push("white-space:pre-wrap");
        const span = m ? ` colspan="${m.c2 - m.c1 + 1}" rowspan="${m.r2 - m.r1 + 1}"` : "";
        // Thanh dữ liệu / biểu tượng (màu và SVG sinh từ hằng số → an toàn).
        let vis = "";
        if (cfs?.bar) {
          css.push("position:relative");
          const b = cfs.bar;
          vis += `<span style="position:absolute;top:1px;bottom:1px;left:${(b.start * 100).toFixed(2)}%;width:${(b.width * 100).toFixed(2)}%;background:${barBackground(b)}${b.border ? `;box-shadow:inset 0 0 0 0.75pt ${b.border}` : ""}"></span>`;
          if (b.axis !== undefined) vis += `<span style="position:absolute;top:0;bottom:0;left:${(b.axis * 100).toFixed(2)}%;border-left:0.75pt dashed #000"></span>`;
        }
        if (cfs?.icon) vis += `<span style="float:left;line-height:0;margin-top:1px">${iconSvg(cfs.icon.set, cfs.icon.index, 12)}</span>`;
        const txt = cfs?.hideValue ? "" : escapeHtml(formatValue(cell));
        tds.push(`<td${span} style="${css.join(";")}">${vis}${vis ? `<span style="position:relative">${txt}</span>` : txt}</td>`);
      }
      rows.push(`<tr>${tds.join("")}</tr>`);
    }
    const cols: string[] = [];
    for (let c = rg.c1; c <= c2; c++) cols.push(`<col style="width:${sheet.colWidths[c] ?? DEFAULT_COL_PX}px">`);
    // Biểu đồ in sau bảng, theo kích thước neo (px ở thu phóng 100%).
    const charts = (sheet.charts ?? []).map((ch) => {
      let w = 0, h = 0;
      for (let c = ch.anchor.from.c; c < ch.anchor.to.c; c++) w += sheet.colWidths[c] ?? DEFAULT_COL_PX;
      for (let r = ch.anchor.from.r; r < ch.anchor.to.r; r++) h += sheet.rowHeights[r] ?? DEFAULT_ROW_PX;
      w = Math.min(Math.max(200, w), land ? 1000 : 680);
      h = Math.min(Math.max(150, h), 600);
      return `<div class="chart" style="width:${w}px;height:${h}px">${renderChart(ch, w, h, false)}</div>`;
    });
    const body = `<div class="sheet"><div class="title">${escapeHtml(doc.displayName)} — ${escapeHtml(sheet.name)}</div><table><colgroup>${cols.join("")}</colgroup>${rows.join("")}</table>${charts.join("")}</div>`;
    const css = `.sheet{padding:12mm}.title{font:600 9pt Arial,sans-serif;color:#555;margin-bottom:4mm}table{border-collapse:collapse;table-layout:fixed;font:10pt Calibri,"Segoe UI",Arial,sans-serif}td{border:0.5pt solid #bfbfbf;padding:1px 4px;white-space:nowrap;overflow:hidden;vertical-align:bottom}tr{page-break-inside:avoid}.chart{margin-top:6mm;page-break-inside:avoid}.chart svg{display:block;width:100%;height:100%}`;
    return { html: printDocument(body, { title: `${doc.displayName} - ${sheet.name}`, css, page: land ? "A4 landscape" : "A4" }), landscape: land };
  };

  /* ---------- Handle cho shell ---------- */
  useImperativeHandle(ref, (): EditorHandle => ({
    async serialize() {
      if (editing) commitEdit();
      // Không đụng model đang sửa: lưu bản sao lên workbook nạp mới từ bytes gốc. Snapshot phục hồi định kỳ
      // cũng gọi serialize nên tuyệt đối không được xóa lịch sử hoàn tác ở đây.
      const base = origBytesRef.current ? (await loadXlsx(origBytesRef.current)).handle : undefined;
      const bytes = await saveXlsx(cloneWorkbook(modelRef.current), base);
      bump();
      return bytes;
    },
    async exportAs(format) {
      if (format === "csv") {
        const out = modelSheetToCsv(sheet, { delimiter: ",", bom: true });
        if (out.formulaCells) host.notify(`CSV chỉ lưu giá trị: ${out.formulaCells} công thức sẽ được xuất dưới dạng kết quả.`, "warning");
        if (out.injectionWarnings.length) host.notify(`${out.injectionWarnings.length} ô bắt đầu bằng = + - @ có thể bị ứng dụng khác hiểu là công thức (ví dụ ${out.injectionWarnings.slice(0, 3).join(", ")}).`, "warning");
        return { bytes: out.bytes };
      }
      if (format === "pdf") {
        const p = printHtml();
        return { printHtml: p.html, pdfOptions: { landscape: p.landscape, pageSize: "A4" } };
      }
      throw new Error("FEATURE_UNAVAILABLE");
    },
    saveWarnings() {
      return warnings.filter((w) => ["chartsMayBeLost", "pivotsMayBeLost", "macrosDropped", "commentsMayBeLost", "drawingsMayBeLost", "slicersMayBeLost", "sparklinesMayBeLost"].includes(w)).map((w) => WARNING_TEXT[w]);
    },
    undo: doUndo,
    redo: doRedo,
    find(replace) {
      setFind({ replace: !!replace, q: "", idx: 0 });
    },
    zoom(dir) {
      setZoom((z) => (dir === 0 ? 1 : Math.max(0.5, Math.min(2, Math.round((z + dir * 0.1) * 10) / 10))));
    },
    focus() {
      sinkRef.current?.focus();
    },
  }));

  /* ---------- Thanh trạng thái ---------- */
  useEffect(() => {
    if (!active) return;
    const parts: string[] = [];
    if (activeCell?.stale) parts.push("Ô này chưa tính lại — hàm chưa hỗ trợ, đang hiện giá trị lưu trong tệp");
    let sum = 0, cnt = 0, nums = 0;
    const rg = sel.range;
    const multi = rg.r1 !== rg.r2 || rg.c1 !== rg.c2;
    if (multi) {
      rangeCells(rg, (r, c) => {
        if (layout.rowVis[r] === -1) return;
        const v = sheet.cells.get(key(r, c))?.v;
        if (v === null || v === undefined || v === "") return;
        cnt++;
        if (typeof v === "number") { sum += v; nums++; }
      });
      if (nums) parts.push(`Trung bình: ${nfStatus.format(sum / nums)}`);
      parts.push(`Số lượng: ${cnt}`);
      if (nums) parts.push(`Tổng: ${nfStatus.format(sum)}`);
    }
    if (layout.filtered) parts.push(`Đã lọc: ${layout.filtered.shown} / ${layout.filtered.total} dòng`);
    const pvHere = pivotAt(sheet, sel.r, sel.c);
    if (pvHere) parts.push(`PivotTable “${pvHere.name}”${pvHere.readOnly ? " (chỉ xem)" : ""}`);
    if (readOnly) parts.push(sheet.protected ? "Trang tính được bảo vệ — chỉ xem" : "Chỉ xem");
    host.setStatus(parts.join(" · "));
  }, [sel, ver, active, layout]); // eslint-disable-line react-hooks/exhaustive-deps

  /* ---------- Tìm & thay ---------- */
  const matches = useMemo(() => {
    if (!find?.q) return [] as [number, number][];
    const out: [number, number][] = [];
    for (const [k, cell] of sheet.cells) {
      const text = formatValue(cell);
      if (text && vnIncludes(text, find.q)) out.push(parseKey(k));
      else if (cell.f && vnIncludes(cell.f, find.q)) out.push(parseKey(k));
    }
    return out.sort((a, b) => a[0] - b[0] || a[1] - b[1]);
  }, [find?.q, sheet, ver]); // eslint-disable-line react-hooks/exhaustive-deps

  const gotoMatch = (q: string, dir: 1 | -1) => {
    if (!find) return;
    if (q !== find.q) {
      setFind({ ...find, q, idx: 0 });
      return;
    }
    if (!matches.length) return;
    const idx = (find.idx + dir + matches.length) % matches.length;
    setFind({ ...find, idx });
    const [r, c] = matches[idx];
    select(single(r, c));
  };
  useEffect(() => {
    if (find?.q && matches.length) {
      const [r, c] = matches[Math.min(find.idx, matches.length - 1)];
      select(single(r, c));
    }
  }, [find?.q]); // eslint-disable-line react-hooks/exhaustive-deps

  const replaceIn = (cell: CellModel, q: string, rep: string): CellModel | null => {
    if (cell.f || typeof cell.v !== "string") return null;
    const pos = vnFindAll(cell.v, q);
    if (!pos.length) return null;
    const src = cell.v.normalize("NFC");
    let out = "";
    let last = 0;
    for (const p of pos) {
      out += src.slice(last, p) + rep;
      last = p + q.normalize("NFC").length;
    }
    out += src.slice(last);
    return { ...cell, v: out };
  };
  const replaceOne = (q: string, rep: string) => {
    if (!guard() || !q) return;
    const cell = sheet.cells.get(key(sel.r, sel.c));
    const after = cell && replaceIn(cell, q, rep);
    if (!after) {
      gotoMatch(q, 1);
      return;
    }
    commitCells("Thay", [{ sheet: si, k: key(sel.r, sel.c), before: cell, after }]);
    gotoMatch(q, 1);
  };
  const replaceAll = (q: string, rep: string) => {
    if (!guard() || !q) return;
    const ch: CellChange[] = [];
    let skipped = 0;
    for (const [k, cell] of sheet.cells) {
      const after = replaceIn(cell, q, rep);
      if (after) ch.push({ sheet: si, k, before: cell, after });
      else if (vnIncludes(formatValue(cell), q)) skipped++;
    }
    commitCells(`Thay tất cả “${q}”`, ch);
    host.notify(`Đã thay ${ch.length} ô trong trang tính “${sheet.name}”${skipped ? `; bỏ qua ${skipped} ô số/công thức` : ""}. Hoàn tác bằng Ctrl+Z.`, "success");
  };

  /* ---------- Bàn phím ---------- */
  const onKeyDown = (e: React.KeyboardEvent<HTMLTextAreaElement>) => {
    if (isComposing(e)) return;
    const m = mod(e);
    if (editing) {
      if (e.key === "Enter" && e.altKey) {
        e.preventDefault();
        setEditing({ ...editing, text: editing.text + "\n" });
        return;
      }
      if (e.key === "Enter") { e.preventDefault(); commitEdit({ dr: e.shiftKey ? -1 : 1, dc: 0 }); return; }
      if (e.key === "Tab") { e.preventDefault(); commitEdit({ dr: 0, dc: e.shiftKey ? -1 : 1 }); return; }
      if (e.key === "Escape") { e.preventDefault(); cancelEdit(); return; }
      if (editing.mode === "enter" && ["ArrowUp", "ArrowDown", "ArrowLeft", "ArrowRight"].includes(e.key) && pickStart.current === null) {
        e.preventDefault();
        const d = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] }[e.key as "ArrowUp"]!;
        commitEdit({ dr: d[0], dc: d[1] });
      }
      if (e.key === "F2") { e.preventDefault(); setEditing({ ...editing, mode: editing.mode === "enter" ? "edit" : "enter" }); }
      return;
    }
    if (selChart && (e.key === "Delete" || e.key === "Backspace")) { e.preventDefault(); deleteChart(selChart); return; }
    if (selChart && e.key === "Escape") { e.preventDefault(); setSelChart(null); return; }
    if (e.altKey && e.key === "ArrowDown" && dvRule?.type === "list") {
      e.preventDefault();
      const btn = document.querySelector<HTMLElement>("[data-testid=sheets-editor] .xs-dvbtn");
      if (btn) openDvList(btn.getBoundingClientRect());
      return;
    }
    const { r, c } = sel;
    const extend = e.shiftKey;
    const moveTo = (nr: number, nc: number, keepAnchor = extend) => {
      nr = Math.max(0, nr);
      nc = Math.max(0, nc);
      if (keepAnchor) {
        // Mở rộng từ ô hiện hành: đầu kia của vùng di chuyển.
        const rg = sel.range;
        const far = { r: rg.r1 === r ? rg.r2 : rg.r1, c: rg.c1 === c ? rg.c2 : rg.c1 };
        void far;
        select({ r, c, range: normRange({ r1: r, c1: c, r2: nr, c2: nc }) });
      } else select(single(nr, nc));
    };
    const edge = () => {
      const rg = sel.range;
      return { r: rg.r1 === r ? rg.r2 : rg.r1, c: rg.c1 === c ? rg.c2 : rg.c1 };
    };
    const base = extend ? edge() : { r, c };
    const arrows: Record<string, [number, number]> = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
    if (arrows[e.key]) {
      e.preventDefault();
      const [dr, dc] = arrows[e.key];
      let nr: number, nc: number;
      if (m) [nr, nc] = jump(base.r, base.c, dr, dc);
      else { nr = dr ? visibleStep(base.r, dr as 1 | -1) : base.r; nc = Math.max(0, base.c + dc); }
      moveTo(nr, nc);
      return;
    }
    switch (e.key) {
      case "Tab": e.preventDefault(); moveTo(r, Math.max(0, c + (e.shiftKey ? -1 : 1)), false); return;
      case "Enter": {
        e.preventDefault();
        const multi = sel.range.r1 !== sel.range.r2 || sel.range.c1 !== sel.range.c2;
        if (multi) {
          let nr = e.shiftKey ? r - 1 : r + 1;
          let nc = c;
          if (nr > sel.range.r2) { nr = sel.range.r1; nc = c + 1 > sel.range.c2 ? sel.range.c1 : c + 1; }
          if (nr < sel.range.r1) { nr = sel.range.r2; nc = c - 1 < sel.range.c1 ? sel.range.c2 : c - 1; }
          setSel({ r: nr, c: nc, range: sel.range });
        } else moveTo(visibleStep(r, e.shiftKey ? -1 : 1), c, false);
        return;
      }
      case "Home": e.preventDefault(); moveTo(m ? 0 : base.r, 0); return;
      case "End": { e.preventDefault(); const ext = usedExtent(sheet); moveTo(m ? Math.max(0, ext.rows - 1) : base.r, Math.max(0, ext.cols - 1)); return; }
      case "PageDown": case "PageUp": {
        e.preventDefault();
        const rowsPerPage = Math.max(5, Math.floor(500 / (DEFAULT_ROW_PX * zoom)));
        const v = layout.rowVis[base.r] + (e.key === "PageDown" ? rowsPerPage : -rowsPerPage);
        const nv = Math.max(0, Math.min(layout.rowMap.length - 1, v));
        moveTo(layout.rowMap[nv], base.c);
        return;
      }
      case "F2": e.preventDefault(); startEdit("edit"); return;
      case "Delete": e.preventDefault(); clearRange(sel.range); return;
      case "Backspace": e.preventDefault(); if (guard()) { clearRange({ r1: r, c1: c, r2: r, c2: c }); startEdit("enter", ""); } return;
      case "Escape": clip.current = null; if (painter) setPainter(null); bump(); return;
      case " ":
        if (e.shiftKey && !m) { e.preventDefault(); select({ r, c, range: { r1: sel.range.r1, c1: 0, r2: sel.range.r2, c2: sheet.colCount - 1 } }, false); return; }
        if (m) { e.preventDefault(); select({ r, c, range: { r1: 0, c1: sel.range.c1, r2: sheet.rowCount - 1, c2: sel.range.c2 } }, false); return; }
        break;
    }
    if (m) {
      const k = e.key.toLowerCase();
      if (k === "z" && !e.shiftKey) { e.preventDefault(); doUndo(); return; }
      if (k === "y" || (k === "z" && e.shiftKey)) { e.preventDefault(); doRedo(); return; }
      if (k === "b") { e.preventDefault(); toggleStyle("bold", "Đậm"); return; }
      if (k === "i") { e.preventDefault(); toggleStyle("italic", "Nghiêng"); return; }
      if (k === "u") { e.preventDefault(); toggleStyle("underline", "Gạch chân"); return; }
      if (k === "a") { e.preventDefault(); select({ r, c, range: { r1: 0, c1: 0, r2: sheet.rowCount - 1, c2: sheet.colCount - 1 } }, false); return; }
      if (k === "d") { e.preventDefault(); const rg = sel.range; if (rg.r2 > rg.r1) fill(rg, { ...rg, r2: rg.r1 }); return; }
      if (k === "r") { e.preventDefault(); const rg = sel.range; if (rg.c2 > rg.c1) fill(rg, { ...rg, c2: rg.c1 }); return; }
    }
  };

  const sinkProps: React.TextareaHTMLAttributes<HTMLTextAreaElement> = {
    value: editing && editing.source === "cell" ? editing.text : "",
    readOnly: false,
    onKeyDown,
    onChange: (e) => {
      const v = e.target.value;
      if (editing) setEditing({ ...editing, text: v });
      else if (v && guard()) startEdit("enter", v);
    },
    onCompositionStart: () => {
      if (!editing && guard()) startEdit("enter", "");
    },
    onCopy: (e) => {
      if (editing) return;
      e.preventDefault();
      clip.current = buildClip(false);
      e.clipboardData.setData("text/plain", clip.current.text);
      bump();
    },
    onCut: (e) => {
      if (editing) return;
      e.preventDefault();
      if (!guard()) return;
      clip.current = buildClip(true);
      e.clipboardData.setData("text/plain", clip.current.text);
      bump();
    },
    onPaste: (e) => {
      if (editing) return;
      e.preventDefault();
      pasteText(e.clipboardData.getData("text/plain"));
    },
    onBlur: () => {
      // Giữ trạng thái sửa khi chuyển sang thanh công thức.
    },
  };

  /* ---------- Ribbon ---------- */
  const st = activeCell?.style ?? {};
  const merges = parseMerges(sheet);
  const inMerge = merges.masters.has(key(sel.r, sel.c)) || merges.slaves.has(key(sel.r, sel.c));
  const staleCount = useMemo(() => model.sheets.reduce((n, s) => n + [...s.cells.values()].filter((c) => c.stale).length, 0), [ver]); // eslint-disable-line react-hooks/exhaustive-deps

  const act = (x: Act) => {
    switch (x.a) {
      case "aiBatch": {
        if (!guard()) return;
        if (!host.ai) return void host.notify("Trợ lý AI chưa được bật (Cài đặt → Trợ lý AI).", "info");
        const rg = sel.range.r1 === sel.range.r2 && sel.range.c1 === sel.range.c2 ? dataRange(single(sel.r, sel.c).range) : sel.range;
        setAnalysis((a) => ({ ...a, open: false }));
        // Dòng đang ẩn (lọc/ẩn tay) lúc mở: không gửi, không ghi — như "chỉ ô hiển thị" của Excel.
        const hidden = new Set<number>(sheet.filterHidden ?? []);
        for (let r = rg.r1; r <= Math.min(rg.r2, layout.rowVis.length - 1); r++) if (layout.rowVis[r] === -1) hidden.add(r);
        setAiBatch({ sheet: sheet.name, range: { ...rg }, hidden });
        return;
      }
      case "undo": return doUndo();
      case "redo": return doRedo();
      case "copy": sinkRef.current?.focus(); document.execCommand("copy"); return;
      case "cut": sinkRef.current?.focus(); document.execCommand("cut"); return;
      case "paste":
        if (clip.current) return pasteText(clip.current.text);
        navigator.clipboard?.readText?.().then(pasteText, () => host.notify("Hãy dùng Ctrl+V để dán từ ứng dụng khác.", "info"));
        return;
      case "painter":
        setPainter(painter ? null : { style: activeCell?.style ? { ...activeCell.style } : undefined, numFmt: activeCell?.numFmt });
        if (!painter) host.notify("Chọn vùng đích để áp định dạng. Esc để hủy.", "info");
        return;
      case "bold": return toggleStyle("bold", "Đậm");
      case "italic": return toggleStyle("italic", "Nghiêng");
      case "underline": return toggleStyle("underline", "Gạch chân");
      case "wrap": return toggleStyle("wrap", "Ngắt dòng");
      case "merge": return toggleMerge();
      case "font": return styleRange("Phông chữ", (c) => ({ ...c, style: { ...c.style, font: x.v === "Calibri" ? undefined : x.v } }));
      case "size": return styleRange("Cỡ chữ", (c) => ({ ...c, style: { ...c.style, fontSize: x.v === 11 ? undefined : x.v } }));
      case "fontUp": case "fontDown": {
        const cur = st.fontSize ?? 11;
        const n = x.a === "fontUp" ? Math.min(72, cur + (cur >= 12 ? 2 : 1)) : Math.max(6, cur - (cur > 12 ? 2 : 1));
        return styleRange("Cỡ chữ", (c) => ({ ...c, style: { ...c.style, fontSize: n === 11 ? undefined : n } }));
      }
      case "fill": return styleRange("Màu tô", (c) => ({ ...c, style: { ...c.style, fill: x.v ?? undefined } }));
      case "color": return styleRange("Màu chữ", (c) => ({ ...c, style: { ...c.style, color: x.v ?? undefined } }));
      case "align": return styleRange("Căn lề", (c) => ({ ...c, style: { ...c.style, align: c.style?.align === x.v ? undefined : x.v } }));
      case "valign": return styleRange("Căn dọc", (c) => ({ ...c, style: { ...c.style, valign: x.v } }));
      case "numfmt": return setNumFmt(FORMAT_OPTIONS.find((o) => o.key === x.v)?.fmt);
      case "vnd": return setNumFmt('#,##0 "₫"');
      case "percent": return setNumFmt("0%");
      case "thousands": return setNumFmt("#,##0");
      case "decInc": return changeDecimals(1);
      case "decDec": return changeDecimals(-1);
      case "convertType": return convertType(x.v);
      case "insRowAbove": case "insRowBelow": case "insColLeft": case "insColRight": case "delRow": case "delCol": return insDel(x.a);
      case "clear": return clearRange(sel.range);
      case "colWidth": return setDialog({ kind: "size", what: "col", value: sheet.colWidths[sel.c] ?? DEFAULT_COL_PX });
      case "rowHeight": return setDialog({ kind: "size", what: "row", value: sheet.rowHeights[sel.r] ?? DEFAULT_ROW_PX });
      case "landscape": return setLandscape(x.v);
      case "printArea": return setPrintArea(x.v);
      case "autosum": {
        if (!guard()) return;
        const rg = sel.range;
        let r1 = rg.r1 - 1;
        while (r1 >= 0 && typeof sheet.cells.get(key(r1, rg.c1))?.v === "number") r1--;
        const multi = rg.r2 > rg.r1;
        if (multi) {
          // Tổng ở hàng ngay dưới vùng chọn cho từng cột.
          const ch: CellChange[] = [];
          for (let c = rg.c1; c <= rg.c2; c++) {
            const k = key(rg.r2 + 1, c);
            ch.push({ sheet: si, k, before: sheet.cells.get(k), after: { v: null, t: "n", f: `SUM(${a1(rg.r1, c)}:${a1(rg.r2, c)})` } });
          }
          return commitCells("Tổng tự động", ch);
        }
        const from = r1 + 1;
        if (from >= rg.r1) return startEdit("enter", "=SUM()");
        return startEdit("enter", `=SUM(${a1(from, rg.c1)}:${a1(rg.r1 - 1, rg.c1)})`);
      }
      case "insertFn": return startEdit("enter", `=${x.v}(`);
      case "recalc": {
        const r = recalc(modelRef.current);
        bump();
        return host.notify(`Đã tính lại ${r.evaluated} công thức${r.stale ? `; ${r.stale} ô dùng hàm chưa hỗ trợ` : ""}${r.cycles.length ? `; ${r.cycles.length} ô có tham chiếu vòng` : ""}.`, "info");
      }
      case "importCsv": return csvFileInput.current?.click();
      case "exportCsv": return host.command("export-csv");
      case "sortAsc": return openSort("asc");
      case "sortDesc": return openSort("desc");
      case "sortDialog": return openSort("asc");
      case "filter": return toggleFilter();
      case "clearFilter": return filter && setFilters({ ...filters, [si]: { ...filter, cols: {} } });
      case "freeze": return freeze(x.v);
      case "zoom": return setZoom(x.v);
      case "grid": return setShowGrid(!showGrid);
      case "formulaBar": return setShowBar(!showBar);
      case "border": return doBorders(x.v);
      case "condFormat": return guard() && setDialog({ kind: "cf" });
      case "validation": return guard() && setDialog({ kind: "dv" });
      case "formatTable": return guard() && setDialog({ kind: "table", range: dataRange() });
      case "insertChart":
      case "analysis":
        return setAnalysis((a) => (a.open && (x.a === "analysis" || a.tab === "chart") ? { ...a, open: false } : { open: true, tab: x.a === "insertChart" ? "chart" : a.tab }));
      case "pivot": return openPivot();
      case "pivotRefresh": return refreshPivots();
      case "names": return setDialog({ kind: "names" });
      case "trace": return setDialog({ kind: "trace" });
      case "textToCols": {
        if (!guard()) return;
        const rg = sel.range.r1 === sel.range.r2 ? currentRegion(sel.range) : sel.range;
        return setDialog({ kind: "t2c", col: sel.c, rows: [rg.r1, rg.r2] });
      }
      case "removeDups": return guard() && setDialog({ kind: "dups", range: dataRange() });
      case "joinCols": return guard() && setDialog({ kind: "join", range: dataRange() });
      case "trimText": {
        if (!guard()) return;
        const rg = dataRange();
        const res = trimNormalize(sheet, rg);
        if (!res.changed) return host.notify(`Không có ô nào cần chuẩn hóa trong ${rangeA1(rg)}.`, "info");
        commitEdits("Chuẩn hóa văn bản", res.edits);
        return host.notify(`Đã chuẩn hóa ${res.changed} ô (bỏ khoảng trắng thừa, Unicode NFC). Hoàn tác bằng Ctrl+Z.`, "success");
      }
      case "errorRows": {
        const rg = dataRange();
        const header = looksLikeHeader(rg);
        return setDialog({ kind: "errors", rows: errorRows(sheet, rg, header), range: rg, header });
      }
    }
  };

  /* ---------- P1: công cụ dữ liệu, định dạng, biểu đồ ---------- */
  /** Vùng dữ liệu: vùng chọn, hoặc vùng liền quanh ô nếu chỉ chọn một ô (cắt theo phần có dữ liệu). */
  const dataRange = (base: Range = sel.range): Range => {
    const rg = base.r1 === base.r2 && base.c1 === base.c2 ? currentRegion(base) : base;
    const ext = usedExtent(sheet);
    return { ...rg, r2: Math.min(rg.r2, Math.max(ext.rows - 1, rg.r1)), c2: Math.min(rg.c2, Math.max(ext.cols - 1, rg.c1)) };
  };
  const looksLikeHeader = (rg: Range): boolean => {
    let text = 0, total = 0;
    for (let c = rg.c1; c <= rg.c2; c++) {
      const cell = sheet.cells.get(key(rg.r1, c));
      if (cell?.v === null || cell?.v === undefined) continue;
      total++;
      if (cell.t === "s") text++;
    }
    return total > 0 && text === total && rg.r2 > rg.r1;
  };
  const commitEdits = (label: string, edits: CellEdit[]) => commitCells(label, edits.map((e) => ({ sheet: si, ...e })));

  /* ---------- PivotTable (XLS-10) ---------- */
  const openPivot = () => {
    if (!guard()) return;
    const cur = pivotAt(sheet, sel.r, sel.c);
    if (cur) {
      if (cur.readOnly) return host.notify(`PivotTable này dùng tính năng chưa hỗ trợ (${cur.readOnly}) — chỉ xem; được giữ nguyên khi lưu và Excel làm mới khi mở.`, "info");
      return setDialog({ kind: "pivot", draft: clonePivot(cur), edit: { sheet: si, id: cur.id }, placeRef: `${quoteSheet(sheet.name)}!${a1(cur.anchor.r, cur.anchor.c)}` });
    }
    const rg = sel.range.r1 === sel.range.r2 && sel.range.c1 === sel.range.c2 ? currentRegion(sel.range) : sel.range;
    const draft: PivotModel = {
      id: newPivotId(),
      name: uniquePivotName(modelRef.current),
      source: `${quoteSheet(sheet.name)}!${rangeA1(rg).replace(/([A-Z]+)(\d+)/g, "$$$1$$$2")}`,
      anchor: { r: 2, c: 0 },
      rows: [],
      cols: [],
      values: [],
      filters: [],
      subtotals: true,
      grandRows: true,
      grandCols: true,
      sort: { by: "label", dir: "asc" },
    };
    setDialog({ kind: "pivot", draft, placeRef: `${quoteSheet(sheet.name)}!${a1(rg.r1, rg.c2 + 2)}` });
  };

  /** Ô đặt "Sheet!B3" / "B3" → sheet + ô. */
  const parsePlace = (ref: string): { sheet: number; r: number; c: number } | null => {
    const m = /^(?:(?:'((?:[^']|'')+)'|([^!]+))!)?\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(ref.trim());
    if (!m) return null;
    const name = (m[1]?.replace(/''/g, "'") ?? m[2] ?? sheet.name).trim();
    const i = modelRef.current.sheets.findIndex((x) => x.name.toLowerCase() === name.toLowerCase());
    const cell = parseRangeA1(`${m[3]}${m[4]}`);
    return i < 0 || !cell ? null : { sheet: i, r: cell.r1, c: cell.c1 };
  };

  const applyPivot = async (draft: PivotModel, place: PivotPlace, edit?: { sheet: number; id: string }) => {
    const m = modelRef.current;
    let hostIdx: number;
    let anchor: { r: number; c: number };
    const newSheetName = place.kind === "new" ? uniqueSheetName("Bảng tổng hợp", m.sheets.map((x) => x.name)) : "";
    if (place.kind === "new") {
      hostIdx = -1;
      anchor = { r: 2, c: 0 };
    } else {
      const pl = parsePlace(place.ref);
      if (!pl) return host.notify("Ô đặt PivotTable không hợp lệ (ví dụ: 'Báo cáo'!A3).", "error");
      hostIdx = pl.sheet;
      anchor = { r: pl.r, c: pl.c };
    }
    const defaultSheet = edit ? m.sheets[edit.sheet].name : sheet.name;
    const pv: PivotModel = { ...clonePivot(draft), anchor, dirty: true, src: undefined, readOnly: undefined };
    if (edit && hostIdx !== edit.sheet) pv.extent = undefined;
    // Kiểm tra trước (không đổi model) để hỏi khi đè dữ liệu.
    const probe = computePivot(m, pv, defaultSheet);
    if (!probe.ok) return host.notify(PIVOT_ERROR_TEXT[probe.error], "error");
    // Lưu nguồn kèm tên sheet: làm mới về sau tính theo sheet chứa PivotTable, không theo sheet đang mở lúc tạo.
    pv.source = `${quoteSheet(probe.src.sheet.name)}!${rangeA1(probe.src.range).replace(/([A-Z]+)(\d+)/g, "$$$1$$$2")}`;
    // “Cập nhật” khi định nghĩa không đổi và kết quả không đổi: không tạo bước hoàn tác, không đánh dấu đã sửa.
    if (edit && hostIdx === edit.sheet && place.kind !== "new") {
      const prev = m.sheets[edit.sheet].pivots?.find((x) => x.id === edit.id);
      if (prev && pivotDefKey(prev, m.sheets[edit.sheet].name) === pivotDefKey(pv, m.sheets[edit.sheet].name)) {
        const same = prev.foreign || prev.readOnly || !renderPivot(m.sheets[edit.sheet], { ...pv, extent: prev.extent }, probe.layout).changes.length;
        if (same) {
          setDialog(null);
          return host.notify("PivotTable không có thay đổi.", "info");
        }
      }
    }
    if (hostIdx >= 0 && m.sheets[hostIdx] === probe.src.sheet) {
      const sr = probe.src.range;
      const er = { r1: anchor.r, c1: anchor.c, r2: anchor.r + probe.layout.height - 1, c2: anchor.c + probe.layout.width - 1 };
      if (er.r1 <= sr.r2 && er.r2 >= sr.r1 && er.c1 <= sr.c2 && er.c2 >= sr.c1) return host.notify(PIVOT_ERROR_TEXT.overSource, "error");
    }
    if (hostIdx >= 0) {
      const hs = m.sheets[hostIdx];
      const ov = renderPivot(hs, edit && hostIdx === edit.sheet ? { ...pv, extent: hs.pivots?.find((x) => x.id === edit.id)?.extent } : pv, probe.layout).overlap;
      if (ov.length && !(await host.confirm(`PivotTable sẽ ghi đè ${ov.length} ô đang có dữ liệu (${ov.slice(0, 4).join(", ")}${ov.length > 4 ? "…" : ""}). Tiếp tục?`, { okLabel: "Ghi đè", danger: true }))) return;
    }
    setDialog(null);
    structural(edit ? "Sửa PivotTable" : "Tạo PivotTable", () => {
      const mm = modelRef.current;
      if (edit) {
        const old = mm.sheets[edit.sheet];
        const idx = (old.pivots ?? []).findIndex((x) => x.id === edit.id);
        if (idx >= 0) {
          const prev = old.pivots![idx];
          if (hostIdx !== edit.sheet || place.kind === "new") {
            // Chuyển chỗ: xóa kết quả cũ.
            const e = prev.extent;
            if (e) for (let r = e.r1; r <= e.r2; r++) for (let c = e.c1; c <= e.c2; c++) old.cells.delete(key(r, c));
            old.pivots!.splice(idx, 1);
          } else pv.extent = prev.extent;
        }
      }
      let hi = hostIdx;
      if (place.kind === "new") {
        const ns = newSheet(newSheetName);
        mm.sheets.splice(si + 1, 0, ns);
        hi = si + 1;
      }
      const hs = mm.sheets[hi];
      const res = computePivot(mm, pv, defaultSheet);
      if (!res.ok) {
        host.notify(PIVOT_ERROR_TEXT[res.error], "error");
        return false;
      }
      const rr = renderPivot(hs, pv, res.layout);
      for (const ch of rr.changes) if (ch.after) hs.cells.set(ch.k, ch.after);
      else hs.cells.delete(ch.k);
      finishPivot(pv, res.layout, res.src);
      if (place.kind === "new") {
        // Trang tính mới: giãn cột theo nhãn dài nhất (tối đa 260 px) để nhãn PivotTable không bị cắt.
        for (let c = rr.extent.c1; c <= rr.extent.c2; c++) {
          let w = 0;
          for (let r = rr.extent.r1; r <= rr.extent.r2; r++) w = Math.max(w, formatValue(hs.cells.get(key(r, c))).length);
          const px = Math.min(260, Math.max(DEFAULT_COL_PX, Math.round(w * 7.2 + 16)));
          if (px !== DEFAULT_COL_PX) hs.colWidths[c] = px;
        }
        hs.colWidthsChanged = true;
      }
      if (rr.extent.r2 >= hs.rowCount - 5) hs.rowCount = rr.extent.r2 + 50;
      if (rr.extent.c2 >= hs.colCount - 2) hs.colCount = rr.extent.c2 + 10;
      const list = (hs.pivots ?? []).filter((x) => x.id !== pv.id);
      hs.pivots = [...list, pv];
      mm.activeSheet = hi;
      if (res.layout.textNumbers) host.notify(`${res.layout.textNumbers} ô giá trị là chữ trông như số nên không được cộng — chuyển sang số bằng Dữ liệu → “→ Số”.`, "warning");
    });
    const hs = modelRef.current.sheets[modelRef.current.activeSheet];
    const made = hs.pivots?.find((x) => x.id === pv.id);
    if (made?.extent) select({ r: made.anchor.r, c: made.anchor.c, range: { r1: made.anchor.r, c1: made.anchor.c, r2: made.anchor.r, c2: made.anchor.c } });
  };

  /** Làm mới mọi PivotTable sửa được (một bước hoàn tác). */
  const refreshPivots = () => {
    if (!guard()) return;
    const m = modelRef.current;
    const all = m.sheets.flatMap((s) => s.pivots ?? []);
    if (!all.length) return host.notify("Workbook chưa có PivotTable.", "info");
    const errors: string[] = [];
    const kept: string[] = [];
    let done = 0;
    let changed = 0;
    structural("Làm mới PivotTable", () => {
      const mm = modelRef.current;
      for (const hs of mm.sheets)
        for (const pv of hs.pivots ?? []) {
          if (pv.readOnly || pv.foreign) {
            // PivotTable từ tệp chưa sửa: giữ nguyên văn (Excel/LibreOffice làm mới khi mở).
            kept.push(pv.name);
            continue;
          }
          const res = computePivot(mm, pv, hs.name);
          if (!res.ok) {
            errors.push(`${pv.name}: ${PIVOT_ERROR_TEXT[res.error]}`);
            continue;
          }
          const rr = renderPivot(hs, pv, res.layout);
          if (rr.overlap.length) {
            errors.push(`${pv.name}: kết quả mới sẽ đè lên dữ liệu tại ${rr.overlap.slice(0, 3).join(", ")}`);
            continue;
          }
          const oldCache = pv.src?.cacheXml;
          const oldRecords = pv.src?.recordsXml;
          for (const ch of rr.changes) if (ch.after) hs.cells.set(ch.k, ch.after);
          else hs.cells.delete(ch.k);
          finishPivot(pv, res.layout, res.src);
          done++;
          if (rr.changes.length || pv.src!.cacheXml !== oldCache || pv.src!.recordsXml !== oldRecords) changed++;
        }
      // Không có gì đổi: không tạo bước hoàn tác, không đánh dấu tài liệu đã sửa.
      if (!changed) return false;
    });
    const tail = kept.length ? ` ${kept.length} PivotTable từ tệp (${kept.slice(0, 3).join(", ")}) được giữ nguyên — Excel/LibreOffice làm mới khi mở; dùng Sửa PivotTable để tính lại trong ứng dụng.` : "";
    if (errors.length) host.notify(`Chưa làm mới được: ${errors.join("; ")}.${tail}`, "warning");
    else if (!done) host.notify(`Không có PivotTable nào làm mới được trong ứng dụng.${tail}`, "info");
    else host.notify(`${changed ? `Đã làm mới ${done} PivotTable.` : "PivotTable đã cập nhật — không có thay đổi."}${tail}`, changed ? "success" : "info");
  };

  const deletePivot = (sheetIdx: number, id: string) => {
    setDialog(null);
    structural("Xóa PivotTable", () => {
      const hs = modelRef.current.sheets[sheetIdx];
      const pv = hs?.pivots?.find((x) => x.id === id);
      if (!pv) return false;
      const e = pv.extent;
      if (e) for (let r = e.r1; r <= e.r2; r++) for (let c = e.c1; c <= e.c2; c++) hs.cells.delete(key(r, c));
      hs.pivots = hs.pivots!.filter((x) => x.id !== id);
      if (!hs.pivots.length) hs.pivots = undefined;
    });
  };
  const doBorders = (mode: BorderMode) => {
    if (!guard()) return;
    const rg = sel.range;
    if ((rg.r2 - rg.r1 + 1) * (rg.c2 - rg.c1 + 1) > 200000) return host.notify("Vùng chọn quá lớn để kẻ viền.", "warning");
    commitEdits(mode === "none" ? "Xóa viền" : "Kẻ viền", applyBorders(sheet, rg, mode));
  };
  const gotoRange = (sheetName: string, rg: Range) => {
    const i = modelRef.current.sheets.findIndex((s) => s.name.toLowerCase() === sheetName.toLowerCase());
    if (i < 0) return host.notify(`Không tìm thấy trang tính “${sheetName}”.`, "error");
    if (i !== si) {
      if (editing) commitEdit();
      if (modelRef.current.sheets[i].state !== "visible") return host.notify(`Trang tính “${sheetName}” đang ẩn.`, "info");
      modelRef.current.activeSheet = i;
      bump();
    }
    setSel({ r: rg.r1, c: rg.c1, range: rg });
    setScrollTarget((t) => ({ r: rg.r1, c: rg.c1, n: (t?.n ?? 0) + 1 }));
  };
  /** Thêm trang tính mới chứa các hàng (giữ nguyên ô, chuyển về cột A). */
  const rowsToNewSheet = (label: string, baseName: string, rows: number[], range: Range) => {
    let name = "";
    structural(label, () => {
      const m = modelRef.current;
      name = uniqueSheetName(baseName, m.sheets.map((x) => x.name));
      const ns = newSheet(name);
      ns.rowCount = Math.max(100, rows.length + 20);
      ns.colCount = Math.max(26, range.c2 - range.c1 + 5);
      rows.forEach((r, i) => {
        for (let c = range.c1; c <= range.c2; c++) {
          const cell = m.sheets[si].cells.get(key(r, c));
          // Chỉ chép giá trị: công thức có thể tham chiếu hàng không được chép.
          if (cell) ns.cells.set(key(i, c - range.c1), { ...cell, f: undefined, stale: false, style: cell.style ? { ...cell.style } : undefined, styleChanged: true });
        }
      });
      for (let c = range.c1; c <= range.c2; c++) if (sheet.colWidths[c]) ns.colWidths[c - range.c1] = sheet.colWidths[c];
      ns.colWidthsChanged = true;
      m.sheets.splice(si + 1, 0, ns);
      m.activeSheet = si + 1;
    });
    setSel(single(0, 0));
    return name;
  };

  const sheetCharts = sheet.charts ?? [];
  const chartSel = sheetCharts.find((c) => c.id === selChart) ?? null;
  const createChart = (type: ChartType, o: { source: string; title?: string; showLabels: boolean; showGrid: boolean; showLegend: boolean; seriesByCol: boolean; range: Range }) => {
    if (!guard()) return;
    const ch = newChart(o.source, o.range, type, o.title);
    Object.assign(ch, { showLabels: o.showLabels, showGrid: o.showGrid, showLegend: o.showLegend, seriesByCol: o.seriesByCol });
    structural("Chèn biểu đồ", () => {
      const sh = modelRef.current.sheets[si];
      sh.charts = [...(sh.charts ?? []), ch];
    });
    setSelChart(ch.id);
  };
  const updateChart = (id: string, patch: Partial<ChartModel>) => {
    if (!guard()) return;
    const cur = modelRef.current.sheets[si].charts?.find((c) => c.id === id);
    if (!cur) return;
    if (Object.entries(patch).every(([k, v]) => JSON.stringify(cur[k as keyof ChartModel]) === JSON.stringify(v))) return;
    const onlyAnchor = Object.keys(patch).every((k) => k === "anchor");
    structural(onlyAnchor ? "Di chuyển biểu đồ" : "Sửa biểu đồ", () => {
      const ch = modelRef.current.sheets[si].charts?.find((c) => c.id === id);
      if (!ch) return false;
      Object.assign(ch, patch);
      if (patch.anchor) ch.moved = true;
      if (!onlyAnchor) ch.dirty = true;
    });
  };
  const deleteChart = (id: string) => {
    if (!guard()) return;
    structural("Xóa biểu đồ", () => {
      const sh = modelRef.current.sheets[si];
      sh.charts = (sh.charts ?? []).filter((c) => c.id !== id);
    });
    setSelChart(null);
  };
  const isDark = () => {
    const t = document.documentElement.getAttribute("data-theme");
    return t ? t === "dark" : typeof matchMedia === "function" && matchMedia("(prefers-color-scheme: dark)").matches;
  };
  const renderChart = (ch: ChartModel, w: number, h: number, dark = isDark()): string => {
    if (svgCache.current.ver !== ver) svgCache.current = { ver, map: new Map() };
    const k = `${si}|${ch.id}|${Math.round(w)}|${Math.round(h)}|${dark}`;
    const hit = svgCache.current.map.get(k);
    if (hit) return hit;
    const m = modelRef.current;
    const hidden = (name: string, r: number) => {
      const i = m.sheets.findIndex((s) => s.name === name);
      return i === si && !!layout.filtered && layout.rowVis[r] === -1;
    };
    let svg: string;
    try {
      svg = chartSvg(ch, chartData(m, sheet, ch, hidden), w, h, { dark });
    } catch {
      svg = "";
    }
    svgCache.current.map.set(k, svg);
    return svg;
  };
  const cfEval = useMemo(() => cfEvaluator(sheet), [sheet, ver]); // eslint-disable-line react-hooks/exhaustive-deps
  const dvRule = ruleAt(sheet, sel.r, sel.c);
  const openDvList = (rect: DOMRect) => {
    if (!dvRule || readOnly) return;
    const options = listOptions(dvRule, modelRef.current, sheet);
    if (!options.length) return host.notify("Danh sách xác thực trống hoặc tham chiếu không hợp lệ.", "info");
    setDvMenu({ rect, options });
  };
  const pickDv = (v: string) => {
    setDvMenu(null);
    const k = key(sel.r, sel.c);
    const before = sheet.cells.get(k);
    commitCells(`Chọn ${a1(sel.r, sel.c)}`, [{ sheet: si, k, before, after: parseInput(v, before) ?? undefined }]);
    sinkRef.current?.focus();
  };

  const applyPainter = () => {
    if (!painter) return;
    const p = painter;
    setPainter(null);
    styleRange("Sao chép định dạng", (c) => ({ ...c, style: p.style ? { ...p.style } : undefined, numFmt: p.numFmt }));
  };

  /* ---------- Render ---------- */
  if (loadError) {
    return (
      <div className="tk-editor xs-root">
        <Banner kind="error">Không mở được bảng tính: {loadError}. Tệp nguồn không bị thay đổi.</Banner>
      </div>
    );
  }

  const barText = editing ? editing.text : editText(activeCell);
  const nameText = nameBox ?? (sel.range.r1 === sel.range.r2 && sel.range.c1 === sel.range.c2 ? a1(sel.r, sel.c) : rangeA1(sel.range));
  const allWarnings = [
    ...doc.warnings.map((w) => (w === "macro" ? WARNING_TEXT.macrosDropped : w)),
    ...warnings.filter((w) => !(w === "macrosDropped" && doc.warnings.includes("macro"))).map((w) => WARNING_TEXT[w] ?? w),
  ];

  return (
    <div className="tk-editor xs-root" data-testid="sheets-editor">
      <Ribbon
        tab={tab}
        setTab={setTab}
        act={act}
        s={{
          style: st,
          numFmtKey: fmtKey(activeCell?.numFmt),
          readOnly,
          canUndo: undo.current.length > 0,
          canRedo: redo.current.length > 0,
          filterOn: !!filter,
          frozen: !!(sheet.frozen.rows || sheet.frozen.cols),
          zoom,
          showGrid,
          showFormulaBar: showBar,
          painter: !!painter,
          landscape: !!landscape,
          printArea,
          merged: inMerge,
          stale: staleCount,
          analysisOn: analysis.open,
        }}
      />
      {allWarnings.length > 0 && (
        <Banner kind="warning" onClose={() => setWarnings([])}>
          {allWarnings.map((w) => (
            <div key={w}>{w}</div>
          ))}
        </Banner>
      )}
      {sheet.protected && <Banner kind="info">Trang tính “{sheet.name}” được bảo vệ trong tệp gốc — chỉ xem. Bạn vẫn có thể xem, sao chép và xuất.</Banner>}
      {find && (
        <FindBar
          showReplace={find.replace}
          count={matches.length}
          current={Math.min(find.idx, Math.max(0, matches.length - 1))}
          onFind={gotoMatch}
          onReplace={replaceOne}
          onReplaceAll={replaceAll}
          scopeLabel="trang tính này"
          onClose={() => {
            setFind(null);
            sinkRef.current?.focus();
          }}
        />
      )}
      {showBar && (
        <div className="xs-fbar">
          <div className="xs-namebox">
            <input
              className="tk-input"
              aria-label="Hộp tên — gõ địa chỉ ô để nhảy tới"
              value={nameText}
              onFocus={(e) => { setNameBox(nameText); e.target.select(); }}
              onChange={(e) => setNameBox(e.target.value)}
              onBlur={() => setNameBox(null)}
              onKeyDown={(e) => {
                if (e.key === "Enter") {
                  e.preventDefault();
                  const v = (nameBox ?? "").trim().replace(/^.*!/, "");
                  const rg = parseRangeA1(v);
                  if (rg) select({ r: rg.r1, c: rg.c1, range: rg });
                  else host.notify(`“${v}” không phải địa chỉ ô hợp lệ (ví dụ B12 hoặc A1:C5).`, "error");
                  setNameBox(null);
                  sinkRef.current?.focus();
                }
                if (e.key === "Escape") { e.preventDefault(); setNameBox(null); sinkRef.current?.focus(); }
              }}
            />
            <span className="xs-caret" aria-hidden="true">▾</span>
          </div>
          <ToolButton icon="close" label="Hủy sửa" disabled={!editing} onClick={cancelEdit} />
          <ToolButton icon="check" label="Nhập" disabled={!editing} onClick={() => commitEdit()} />
          <button type="button" className="tk-tool xs-fx" aria-label="Chèn hàm" title="Chèn hàm" disabled={readOnly} onClick={() => { setTab("formulas"); if (!editing) startEdit("enter", "=", "bar"); }}>
            <i>fx</i>
          </button>
          <input
            className="xs-formula"
            aria-label="Thanh công thức"
            value={barText}
            readOnly={readOnly}
            spellCheck={false}
            onFocus={() => { if (!editing && !readOnly) startEdit("edit", undefined, "bar"); else if (editing) setEditing({ ...editing, source: "bar", mode: "edit" }); }}
            onChange={(e) => editing && setEditing({ ...editing, text: e.target.value, source: "bar" })}
            onKeyDown={(e) => {
              if (isComposing(e)) return;
              if (e.key === "Enter") { e.preventDefault(); commitEdit({ dr: 1, dc: 0 }); }
              if (e.key === "Tab") { e.preventDefault(); commitEdit({ dr: 0, dc: 1 }); }
              if (e.key === "Escape") { e.preventDefault(); cancelEdit(); }
            }}
          />
          {activeCell?.stale && <span className="xs-badge is-warn" title="Hàm chưa hỗ trợ — hiển thị giá trị đã lưu trong tệp">chưa tính lại</span>}
        </div>
      )}
      <div className="xs-work">
      <div className="xs-main">
        {loading ? (
          <div className="tk-empty">Đang mở bảng tính…</div>
        ) : (
          <Grid
            sheet={sheet}
            layout={layout}
            ver={ver}
            showGrid={showGrid}
            sel={sel}
            editing={editing}
            filter={filter}
            scrollTarget={scrollTarget}
            sinkRef={sinkRef}
            sinkProps={sinkProps}
            formatPainter={!!painter}
            cf={cfEval}
            dvList={dvRule?.type === "list" && !readOnly}
            onDvList={openDvList}
            charts={sheetCharts}
            chartSvg={(ch, w, h) => renderChart(ch, w, h)}
            selectedChart={selChart}
            onChartSelect={(id) => {
              if (editing) commitEdit();
              setSelChart(id);
              if (id) setAnalysis((a) => ({ open: true, tab: a.open ? a.tab : "chart" }));
              sinkRef.current?.focus();
            }}
            onChartAnchor={(id, anchor) => updateChart(id, { anchor })}
            chartsReadOnly={readOnly}
            onSelect={(s) => {
              if (editing && pickStart.current === null) commitEdit();
              if (selChart) setSelChart(null);
              select(s, false);
            }}
            onDragEnd={applyPainter}
            onCellDoubleClick={(r, c) => {
              select(single(r, c), false);
              requestAnimationFrame(() => startEdit("edit"));
            }}
            onRefPick={onRefPick}
            onColResize={(c, px) => {
              if (!guard()) return;
              structural("Độ rộng cột", () => {
                const sh = modelRef.current.sheets[si];
                const cols = sel.range.c1 <= c && c <= sel.range.c2 && sel.range.r1 === 0 && sel.range.r2 >= sh.rowCount - 1 ? [sel.range.c1, sel.range.c2] : [c, c];
                for (let i = cols[0]; i <= cols[1]; i++) {
                  if (px === DEFAULT_COL_PX) delete sh.colWidths[i];
                  else sh.colWidths[i] = px;
                }
                sh.colWidthsChanged = true;
              });
            }}
            onFill={(t) => fill(t)}
            onFilterButton={(c, rect) => setFilterMenu({ c, rect })}
            onNeedMore={(rows, cols) => {
              const sh = modelRef.current.sheets[si];
              let grew = false;
              if (rows && sh.rowCount < MAX_ROWS) { sh.rowCount = Math.min(MAX_ROWS, sh.rowCount + 200); grew = true; }
              if (cols && sh.colCount < MAX_COLS) { sh.colCount = Math.min(MAX_COLS, sh.colCount + 10); grew = true; }
              if (grew) bump();
            }}
            onContextMenu={(e) => {
              e.preventDefault();
              setCtx({ x: e.clientX, y: e.clientY });
            }}
          />
        )}
      </div>
      {aiBatch && host.ai && !loading && aiBatchSheet && (
        <AiBatchSheet
          ai={host.ai}
          sheet={aiBatchSheet}
          range={aiBatch.range}
          skipRow={aiBatchSkip}
          onClose={() => {
            setAiBatch(null);
            sinkRef.current?.focus();
          }}
          onApply={(tc, acc) => {
            const shIdx = modelRef.current.sheets.findIndex((s) => s.name === aiBatch.sheet);
            const sh = modelRef.current.sheets[shIdx];
            if (!sh || readOnly) return { skipped: acc.length };
            const hiddenNow = new Set(sh.filterHidden ?? []);
            if (sh === modelRef.current.sheets[si]) for (let r = aiBatch.range.r1; r <= Math.min(aiBatch.range.r2, layout.rowVis.length - 1); r++) if (layout.rowVis[r] === -1) hiddenNow.add(r);
            const changes: CellChange[] = [];
            let skipped = 0;
            for (const a of acc) {
              // Nguồn đã đổi trong lúc chờ AI → không ghi dòng đó.
              const now = sheetBatchRows(sh, { ...aiBatch.range, r1: a.r, r2: a.r }, false, { skipRow: () => false })[0]?.text ?? "";
              // Dòng bị ẩn (lọc) sau khi chạy → không ghi vào dòng người dùng không nhìn thấy.
              if (now !== a.source || pivotAt(sh, a.r, tc) || aiBatch.hidden.has(a.r) || hiddenNow.has(a.r)) {
                skipped++;
                continue;
              }
              const k = key(a.r, tc);
              const before = sh.cells.get(k);
              const after: CellModel = { ...(before ?? {}), v: a.text, t: "s" } as CellModel;
              delete after.f;
              delete after.cached;
              delete after.stale;
              changes.push({ sheet: shIdx, k, before: before ? { ...before } : undefined, after });
            }
            if (changes.length) commitCells("AI hàng loạt", changes);
            if (!skipped) host.notify(`Đã ghi ${changes.length} ô vào cột ${colName(tc)}. Nhấn Hoàn tác (Ctrl+Z) để khôi phục cả lượt.`, "success");
            return { skipped };
          }}
        />
      )}
      {analysis.open && !loading && (
        <AnalysisPanel
          tab={analysis.tab}
          setTab={(t) => setAnalysis({ open: true, tab: t })}
          model={model}
          sheet={sheet}
          sel={sel.range}
          region={dataRange(single(sel.r, sel.c).range)}
          filtered={!!layout.filtered}
          skipRow={(r) => !!layout.filtered && layout.rowVis[r] === -1}
          chart={chartSel}
          readOnly={readOnly}
          onCreate={createChart}
          onUpdate={updateChart}
          onDelete={deleteChart}
          onClose={() => { setAnalysis((a) => ({ ...a, open: false })); sinkRef.current?.focus(); }}
          ver={ver}
        />
      )}
      </div>
      <div className="xs-sheetbar">
        <ToolButton icon="chevronLeft" label="Cuộn danh sách trang tính sang trái" onClick={() => tabsScroll.current?.scrollBy({ left: -160, behavior: "smooth" })} />
        <ToolButton icon="chevronRight" label="Cuộn danh sách trang tính sang phải" onClick={() => tabsScroll.current?.scrollBy({ left: 160, behavior: "smooth" })} />
        <div className="xs-sheettabs" ref={tabsScroll} role="tablist" aria-label="Trang tính">
          {visibleSheets.map(({ s, i }) =>
            dialog?.kind === "rename" && dialog.index === i ? (
              <input
                key={i}
                className="tk-input xs-renameinput"
                autoFocus
                defaultValue={s.name}
                aria-label="Tên trang tính"
                onBlur={(e) => { doRename(i, e.target.value); setDialog(null); }}
                onKeyDown={(e) => {
                  if (e.key === "Enter") { if (doRename(i, e.currentTarget.value)) setDialog(null); }
                  if (e.key === "Escape") setDialog(null);
                }}
              />
            ) : (
              <button
                key={i}
                type="button"
                role="tab"
                aria-selected={i === si}
                className={`xs-sheettab${i === si ? " is-active" : ""}`}
                onClick={() => switchSheet(i)}
                onDoubleClick={() => !doc.readOnly && setDialog({ kind: "rename", index: i, name: s.name })}
                onContextMenu={(e) => { e.preventDefault(); setTabMenu({ i, x: e.clientX, y: e.clientY }); }}
                title={s.protected ? `${s.name} (được bảo vệ)` : s.name}
              >
                {s.protected && <span aria-hidden="true">🔒 </span>}
                {s.name}
              </button>
            ),
          )}
        </div>
        <ToolButton icon="plus" label="Thêm trang tính" disabled={doc.readOnly} onClick={addSheet} />
        {model.sheets.some((s) => s.state !== "visible") && (
          <span className="xs-muted xs-hiddeninfo" title="Trang tính ẩn được giữ nguyên khi lưu">
            {model.sheets.filter((s) => s.state !== "visible").length} trang tính ẩn
          </span>
        )}
      </div>

      <input
        ref={csvFileInput}
        type="file"
        accept=".csv,.tsv,.txt,text/csv"
        hidden
        onChange={async (e) => {
          const f = e.target.files?.[0];
          e.target.value = "";
          if (!f) return;
          setDialog({ kind: "csv", bytes: new Uint8Array(await f.arrayBuffer()), name: f.name, mode: "insert" });
        }}
      />

      {dialog?.kind === "csv" && (
        <CsvImportDialog
          bytes={dialog.bytes}
          fileName={dialog.name}
          mode={dialog.mode}
          defaultDelimiter={dialog.mode === "open" && doc.format === "tsv" ? "\t" : undefined}
          onCancel={cancelCsvOpen}
          onImport={onCsvImported}
        />
      )}
      {dialog?.kind === "summary" && <ImportSummary result={dialog.result} onClose={() => setDialog(null)} />}
      {dialog?.kind === "sort" && (
        <SortDialog
          d={dialog}
          sheet={sheet}
          onClose={() => setDialog(null)}
          onOk={(d) => {
            setDialog(null);
            doSort(d.range, d.col, d.dir, d.header);
          }}
        />
      )}
      {dialog?.kind === "size" && (
        <SizeDialog
          what={dialog.what}
          value={dialog.value}
          onClose={() => setDialog(null)}
          onOk={(v) => {
            setDialog(null);
            structural(dialog.what === "col" ? "Độ rộng cột" : "Chiều cao hàng", () => {
              const sh = modelRef.current.sheets[si];
              if (dialog.what === "col") {
                for (let c = sel.range.c1; c <= Math.min(sel.range.c2, sel.range.c1 + 200); c++) sh.colWidths[c] = v;
                sh.colWidthsChanged = true;
              } else for (let r = sel.range.r1; r <= Math.min(sel.range.r2, sel.range.r1 + 2000); r++) sh.rowHeights[r] = v;
            });
          }}
        />
      )}
      {filterMenu && filter && (
        <FilterMenu
          sheet={sheet}
          filter={filter}
          col={filterMenu.c}
          anchor={filterMenu.rect}
          onClose={() => setFilterMenu(null)}
          onSort={(dir) => {
            setFilterMenu(null);
            const ext = usedExtent(sheet);
            doSort({ r1: filter.headerRow, c1: filter.c1, r2: Math.max(filter.headerRow, ext.rows - 1), c2: filter.c2 }, filterMenu.c, dir, true);
          }}
          onApply={(cond: ColumnFilter | null) => {
            const cols = { ...filter.cols };
            if (cond && (cond.values !== null || cond.contains.trim())) cols[filterMenu.c] = cond;
            else delete cols[filterMenu.c];
            setFilters({ ...filters, [si]: { ...filter, cols } });
            setFilterMenu(null);
          }}
        />
      )}
      {dialog?.kind === "cf" && (
        <CondFormatDialog
          sheet={sheet}
          range={sel.range}
          onClose={() => setDialog(null)}
          onApply={(rules) => {
            setDialog(null);
            if (JSON.stringify(rules) === JSON.stringify(sheet.condFormats ?? [])) return;
            structural("Định dạng có điều kiện", () => {
              const sh = modelRef.current.sheets[si];
              sh.condFormats = rules;
              sh.cfChanged = true;
            });
          }}
        />
      )}
      {dialog?.kind === "dv" && (
        <ValidationDialog
          range={sel.range}
          current={dvRule}
          onClose={() => setDialog(null)}
          onApply={(rule, ref) => {
            setDialog(null);
            // Vùng có thể gồm nhiều khối cách nhau bởi khoảng trắng (sqref gốc của quy tắc).
            const parts = ref.split(/\s+/).filter(Boolean).map((p) => parseRangeA1(p.replace(/\$/g, "")));
            if (!parts.length || parts.some((p) => !p)) return host.notify(`Vùng “${ref}” không hợp lệ.`, "error");
            const targets = parts as Range[];
            structural(rule ? "Xác thực dữ liệu" : "Xóa xác thực dữ liệu", () => {
              const sh = modelRef.current.sheets[si];
              // Quy tắc cũ giao một phần với vùng: cắt bỏ phần giao (không để hai quy tắc chồng lên cùng ô).
              const rest = (sh.validations ?? []).map((v) => ({ ...v, ref: targets.reduce((acc, t) => (acc ? subtractRef(acc, t) : acc), v.ref) })).filter((v) => v.ref);
              sh.validations = rule ? [...rest, { ...rule, ref: targets.map((t) => rangeA1(t)).join(" ") }] : rest;
              sh.dvChanged = true;
            });
          }}
        />
      )}
      {dialog?.kind === "t2c" && (
        <TextToColumnsDialog
          sheet={sheet}
          col={dialog.col}
          rows={dialog.rows}
          onClose={() => setDialog(null)}
          onRun={async (o) => {
            const d = dialog;
            const res = textToColumns(sheet, d.col, d.rows[0], d.rows[1], o);
            if (!res.edits.length) return host.notify("Không có ô văn bản nào cần tách trong cột đã chọn.", "info");
            if (res.conflicts.length) {
              const ok = await host.confirm(`Các ô ${res.conflicts.slice(0, 6).join(", ")}${res.conflicts.length > 6 ? ` và ${res.conflicts.length - 6} ô khác` : ""} đang có dữ liệu và sẽ bị ghi đè. Tiếp tục?`, { title: "Ghi đè dữ liệu?", okLabel: "Ghi đè", danger: true });
              if (!ok) return;
            }
            setDialog(null);
            commitEdits("Văn bản thành cột", res.edits);
            host.notify(`Đã tách thành tối đa ${res.maxParts} cột. Hoàn tác bằng Ctrl+Z.`, "success");
          }}
        />
      )}
      {dialog?.kind === "pivot" && (
        <PivotDialog
          model={modelRef.current}
          sheetName={dialog.edit ? modelRef.current.sheets[dialog.edit.sheet]?.name ?? sheet.name : sheet.name}
          initial={dialog.draft}
          editing={!!dialog.edit}
          defaultPlaceRef={dialog.placeRef}
          onClose={() => setDialog(null)}
          onApply={(pv, place) => void applyPivot(pv, place, dialog.edit)}
          onDelete={dialog.edit ? () => deletePivot(dialog.edit!.sheet, dialog.edit!.id) : undefined}
        />
      )}
      {dialog?.kind === "dups" && (
        <RemoveDupsDialog
          sheet={sheet}
          range={dialog.range}
          onClose={() => setDialog(null)}
          onRun={(cols, header, toNewSheet) => {
            const rg = dialog.range;
            setDialog(null);
            const res = removeDuplicates(sheet, rg, cols, header);
            if (toNewSheet) {
              const rows = header ? [rg.r1, ...res.keptRows.filter((r) => r !== rg.r1)] : res.keptRows;
              const name = rowsToNewSheet("Loại bỏ trùng sang trang tính mới", `${sheet.name.slice(0, 20)} - không trùng`, rows, rg);
              return host.notify(`Tìm thấy ${res.removed} dòng trùng. Đã lưu ${res.kept} dòng duy nhất sang trang tính “${name}”; dữ liệu gốc giữ nguyên.`, "success");
            }
            if (!res.removed) return host.notify("Không có dòng trùng.", "info");
            commitEdits("Loại bỏ trùng", res.edits);
            host.notify(`Đã xóa ${res.removed} dòng trùng, giữ ${res.kept} dòng duy nhất. Hoàn tác bằng Ctrl+Z.`, "success");
          }}
        />
      )}
      {dialog?.kind === "join" && (
        <JoinColumnsDialog
          sheet={sheet}
          range={dialog.range}
          onClose={() => setDialog(null)}
          onRun={async (cols, sep, target, header) => {
            const rg = dialog.range;
            const res = joinColumns(sheet, rg.r1, rg.r2, cols, sep, target, header ? rg.r1 : undefined);
            const busy = res.edits.filter((e) => e.before && e.before.v !== null && e.before.v !== "" && !(header && e.k === key(rg.r1, target))).length;
            if (busy && !(await host.confirm(`Cột ${colName(target)} đang có ${busy} ô dữ liệu sẽ bị ghi đè. Tiếp tục?`, { title: "Ghi đè dữ liệu?", okLabel: "Ghi đè", danger: true }))) return;
            setDialog(null);
            commitEdits("Ghép cột", res.edits);
            host.notify(`Đã ghép ${cols.length} cột vào cột ${colName(target)}. Hoàn tác bằng Ctrl+Z.`, "success");
          }}
        />
      )}
      {dialog?.kind === "table" && (
        <TableStyleDialog
          range={dialog.range}
          onClose={() => setDialog(null)}
          onRun={(style) => {
            const rg = dialog.range;
            setDialog(null);
            const res = formatAsTable(sheet, rg, style);
            commitEdits("Định dạng dưới dạng bảng", res.edits);
            const fr = res.filterRange;
            setFilters((f) => ({ ...f, [si]: { headerRow: fr.r1, c1: fr.c1, c2: fr.c2, cols: f[si]?.headerRow === fr.r1 ? f[si].cols : {} } }));
          }}
        />
      )}
      {dialog?.kind === "names" && (
        <NamesDialog
          model={model}
          defaultRef={`${sheet.name.match(/^[A-Za-z_][A-Za-z0-9_.]*$/) ? sheet.name : `'${sheet.name.replace(/'/g, "''")}'`}!${rangeA1(sel.range).replace(/([A-Z]+)(\d+)/g, "$$$1$$$2")}`}
          onClose={() => setDialog(null)}
          onSave={(name, ref, old) => {
            if (doc.readOnly) return "Tài liệu đang ở chế độ chỉ xem.";
            let err: string | null = null;
            structural(old ? "Sửa tên" : "Thêm tên", () => {
              err = setDefinedName(modelRef.current, name, ref, old);
              if (err) return false;
            });
            return err;
          }}
          onDelete={(name) => !doc.readOnly && structural("Xóa tên", () => deleteDefinedName(modelRef.current, name))}
          onGoto={(ref) => {
            const p = parseSourceRef(ref.replace(/^=/, ""), sheet.name);
            if (!p) return host.notify(`Không đi tới được “${ref}”.`, "error");
            setDialog(null);
            gotoRange(p.sheet, p.range);
          }}
        />
      )}
      {dialog?.kind === "trace" && (
        <TraceDialog
          cellLabel={`${sheet.name}!${a1(sel.r, sel.c)}`}
          precedents={precedents(model, sheet, sel.r, sel.c)}
          dependents={dependents(model, sheet, sel.r, sel.c)}
          errors={errorCells(model)}
          external={externalRefCells(model)}
          links={model.externalLinks ?? []}
          onClose={() => setDialog(null)}
          onGoto={(name, rg) => {
            setDialog(null);
            gotoRange(name, rg);
          }}
        />
      )}
      {dialog?.kind === "errors" && (
        <ErrorRowsDialog
          rows={dialog.rows}
          range={dialog.range}
          onClose={() => setDialog(null)}
          onGoto={(r) => {
            setDialog(null);
            gotoRange(sheet.name, { r1: r, c1: dialog.range.c1, r2: r, c2: dialog.range.c2 });
          }}
          onToSheet={() => {
            const d = dialog;
            setDialog(null);
            if (!guard()) return;
            const rows = [...(d.header ? [d.range.r1] : []), ...d.rows.map((x) => x.r)];
            const name = rowsToNewSheet("Tách dòng lỗi", "Dòng lỗi", rows, d.range);
            host.notify(`Đã chép ${d.rows.length} dòng lỗi sang trang tính “${name}”.`, "success");
          }}
        />
      )}
      {dvMenu && (
        <div className="xs-popover-backdrop" onMouseDown={(e) => e.target === e.currentTarget && setDvMenu(null)}>
          <div
            className="xs-ctxmenu xs-dvmenu"
            role="listbox"
            aria-label="Chọn giá trị"
            style={{ left: Math.min(dvMenu.rect.left - 120, window.innerWidth - 230), top: Math.min(dvMenu.rect.bottom + 2, window.innerHeight - 260) }}
            onKeyDown={(e) => e.key === "Escape" && (setDvMenu(null), sinkRef.current?.focus())}
          >
            {dvMenu.options.map((o, i) => (
              <button key={`${o}${i}`} type="button" role="option" aria-selected={formatValue(activeCell) === o} autoFocus={i === 0} onClick={() => pickDv(o)}>
                {o || "(trống)"}
              </button>
            ))}
          </div>
        </div>
      )}
      {ctx && (
        <ContextMenu
          x={ctx.x}
          y={ctx.y}
          onClose={() => setCtx(null)}
          items={[
            ["Cắt", () => act({ a: "cut" }), readOnly],
            ["Sao chép", () => act({ a: "copy" }), false],
            ["Dán", () => act({ a: "paste" }), readOnly],
            null,
            ["Chèn hàng phía trên", () => insDel("insRowAbove"), readOnly],
            ["Chèn cột bên trái", () => insDel("insColLeft"), readOnly],
            ["Xóa hàng", () => insDel("delRow"), readOnly],
            ["Xóa cột", () => insDel("delCol"), readOnly],
            ["Xóa nội dung", () => clearRange(sel.range), readOnly],
            null,
            ["Sắp xếp A → Z…", () => openSort("asc"), readOnly],
            ["Sắp xếp Z → A…", () => openSort("desc"), readOnly],
            [filter ? "Tắt bộ lọc" : "Bật bộ lọc", toggleFilter, false],
            ...(pivotAt(sheet, sel.r, sel.c)
              ? ([
                  null,
                  ["Sửa PivotTable…", openPivot, readOnly],
                  ["Làm mới PivotTable", refreshPivots, readOnly],
                  ["Xóa PivotTable", () => deletePivot(si, pivotAt(sheet, sel.r, sel.c)!.id), readOnly],
                ] as MenuItem[])
              : []),
          ]}
        />
      )}
      {tabMenu && (
        <ContextMenu
          x={tabMenu.x}
          y={tabMenu.y}
          onClose={() => setTabMenu(null)}
          items={[
            ["Đổi tên", () => setDialog({ kind: "rename", index: tabMenu.i, name: model.sheets[tabMenu.i].name }), doc.readOnly],
            ["Nhân bản", () => dupSheet(tabMenu.i), doc.readOnly],
            ["Di chuyển sang trái", () => moveSheet(tabMenu.i, -1), doc.readOnly || tabMenu.i === 0],
            ["Di chuyển sang phải", () => moveSheet(tabMenu.i, 1), doc.readOnly || tabMenu.i === model.sheets.length - 1],
            ["Ẩn trang tính", () => hideSheet(tabMenu.i), doc.readOnly],
            ...model.sheets.map((s, j) => (s.state === "hidden" ? ([`Hiện “${s.name}”`, () => unhideSheet(j), doc.readOnly] as MenuItem) : null)).filter(Boolean) as MenuItem[],
            null,
            ["Xóa trang tính", () => void delSheet(tabMenu.i), doc.readOnly],
          ]}
        />
      )}
      {clip.current && <div className="sr-only" aria-live="polite">Đã sao chép vùng {rangeA1({ r1: clip.current.origin.r, c1: clip.current.origin.c, r2: clip.current.origin.r + clip.current.cells.length - 1, c2: clip.current.origin.c + (clip.current.cells[0]?.length ?? 1) - 1 })}</div>}
    </div>
  );
});

type MenuItem = [string, () => void, boolean] | null;

function ContextMenu({ x, y, items, onClose }: { x: number; y: number; items: MenuItem[]; onClose(): void }) {
  const left = Math.min(x, window.innerWidth - 230);
  const top = Math.min(y, window.innerHeight - items.length * 30 - 10);
  return (
    <div className="xs-popover-backdrop" onMouseDown={(e) => e.target === e.currentTarget && onClose()} onContextMenu={(e) => { e.preventDefault(); onClose(); }}>
      <div className="xs-ctxmenu" role="menu" style={{ left, top }} onKeyDown={(e) => e.key === "Escape" && onClose()}>
        {items.map((it, i) =>
          it ? (
            <button key={i} type="button" role="menuitem" disabled={it[2]} autoFocus={i === 0} onClick={() => { onClose(); it[1](); }}>
              {it[0]}
            </button>
          ) : (
            <div key={i} className="xs-ctxsep" role="separator" />
          ),
        )}
      </div>
    </div>
  );
}

function SortDialog({ d, sheet, onClose, onOk }: { d: { range: Range; header: boolean; col: number; dir: "asc" | "desc" }; sheet: SheetModel; onClose(): void; onOk(d: { range: Range; header: boolean; col: number; dir: "asc" | "desc" }): void }) {
  const [header, setHeader] = useState(d.header);
  const [col, setCol] = useState(d.col);
  const [dir, setDir] = useState(d.dir);
  const cols = Array.from({ length: d.range.c2 - d.range.c1 + 1 }, (_, i) => d.range.c1 + i);
  return (
    <Modal
      title="Sắp xếp"
      onClose={onClose}
      footer={
        <>
          <Button onClick={onClose}>Hủy</Button>
          <Button variant="primary" onClick={() => onOk({ range: d.range, header, col, dir })}>Sắp xếp</Button>
        </>
      }
    >
      <p>
        Phạm vi: <strong>{rangeA1(d.range)}</strong> ({d.range.r2 - d.range.r1 + 1} hàng). Sắp xếp di chuyển cả hàng trong phạm vi; ô ngoài phạm vi giữ nguyên. Có thể hoàn tác.
      </p>
      <label className="xs-check">
        <input type="checkbox" checked={header} onChange={(e) => setHeader(e.target.checked)} /> Dữ liệu có hàng tiêu đề (hàng {d.range.r1 + 1})
      </label>
      <Field label="Sắp xếp theo cột">
        <select className="tk-select" value={col} onChange={(e) => setCol(Number(e.target.value))}>
          {cols.map((c) => (
            <option key={c} value={c}>
              {colName(c)}
              {header ? ` — ${formatValue(sheet.cells.get(key(d.range.r1, c)))}` : ""}
            </option>
          ))}
        </select>
      </Field>
      <Field label="Thứ tự">
        <select className="tk-select" value={dir} onChange={(e) => setDir(e.target.value as "asc" | "desc")}>
          <option value="asc">A → Z / nhỏ → lớn</option>
          <option value="desc">Z → A / lớn → nhỏ</option>
        </select>
      </Field>
    </Modal>
  );
}

function SizeDialog({ what, value, onClose, onOk }: { what: "col" | "row"; value: number; onClose(): void; onOk(v: number): void }) {
  const [v, setV] = useState(String(value));
  const n = Number(v);
  const ok = Number.isFinite(n) && n >= 8 && n <= 1000;
  return (
    <Modal
      title={what === "col" ? "Độ rộng cột" : "Chiều cao hàng"}
      onClose={onClose}
      footer={
        <>
          <Button onClick={onClose}>Hủy</Button>
          <Button variant="primary" disabled={!ok} onClick={() => onOk(Math.round(n))}>Đồng ý</Button>
        </>
      }
    >
      <Field label="Điểm ảnh (px)" hint="Từ 8 đến 1000">
        <input className="tk-input" type="number" value={v} onChange={(e) => setV(e.target.value)} onKeyDown={(e) => e.key === "Enter" && ok && onOk(Math.round(n))} />
      </Field>
    </Modal>
  );
}

