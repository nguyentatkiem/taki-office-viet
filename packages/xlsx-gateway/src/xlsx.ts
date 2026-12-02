import ExcelJS from "exceljs";
import JSZip from "jszip";
import { formatValue } from "./format";
import { recalc } from "./formula";
import { DEFAULT_COL_PX, key, newSheet, parseKey, typeOf, usedExtent, type CellModel, type CellStyle, type CellValue, type SheetModel, type WorkbookModel } from "./model";

/** Handle giữ workbook gốc để ghi ngược, bảo toàn phần chưa sửa mà thư viện giữ được. */
export interface XlsxHandle {
  wb: ExcelJS.Workbook;
}

export interface LoadResult {
  model: WorkbookModel;
  warnings: string[];
  handle: XlsxHandle;
}

type ExcelCell = ExcelJS.Cell;

const VT = ExcelJS.ValueType;

function argbToHex(argb: string | undefined): string | undefined {
  if (!argb || typeof argb !== "string") return undefined;
  const h = argb.length === 8 ? argb.slice(2) : argb;
  return /^[0-9a-f]{6}$/i.test(h) ? `#${h.toUpperCase()}` : undefined;
}
function hexToArgb(hex: string): string {
  return `FF${hex.replace("#", "").toUpperCase()}`;
}

function readStyle(cell: ExcelCell): CellStyle | undefined {
  const s: CellStyle = {};
  const f = cell.font;
  if (f?.bold) s.bold = true;
  if (f?.italic) s.italic = true;
  if (f?.underline) s.underline = true;
  if (f?.size && f.size !== 11) s.fontSize = f.size;
  if (f?.name && f.name !== "Calibri") s.font = f.name;
  const v = cell.alignment?.vertical;
  if (v === "top" || v === "middle" || v === "bottom") s.valign = v;
  const color = argbToHex(f?.color?.argb);
  if (color && color !== "#000000") s.color = color;
  const fill = cell.fill as ExcelJS.FillPattern | undefined;
  if (fill?.type === "pattern" && fill.pattern === "solid") {
    const fg = argbToHex(fill.fgColor?.argb);
    if (fg) s.fill = fg;
  }
  const h = cell.alignment?.horizontal;
  if (h === "left" || h === "center" || h === "right") s.align = h;
  if (cell.alignment?.wrapText) s.wrap = true;
  return Object.keys(s).length ? s : undefined;
}

function readValue(cell: ExcelCell): Pick<CellModel, "v" | "t" | "f" | "cached"> | null {
  const raw = cell.value as unknown;
  if (raw === null || raw === undefined) return null;
  switch (cell.type) {
    case VT.Number:
      return { v: raw as number, t: "n" };
    case VT.String:
    case VT.SharedString:
      return { v: String(raw), t: "s" };
    case VT.Date:
      return { v: raw as Date, t: "d" };
    case VT.Boolean:
      return { v: raw as boolean, t: "b" };
    case VT.RichText:
      return { v: ((raw as { richText: { text: string }[] }).richText ?? []).map((r) => r.text).join(""), t: "s" };
    case VT.Hyperlink: {
      const h = raw as { text?: unknown };
      return { v: typeof h.text === "string" ? h.text : String(h.text ?? ""), t: "s" };
    }
    case VT.Error:
      return { v: (raw as { error: string }).error, t: "e" };
    case VT.Formula: {
      const f = cell.formula;
      let res = (cell.result as unknown) ?? null;
      if (res && typeof res === "object" && !(res instanceof Date)) res = (res as { error?: string }).error ?? null;
      const cached = res as CellValue;
      if (!f) return { v: cached, t: typeOf(cached) };
      const isErr = typeof cached === "string" && /^#[A-Z/0!?]+/.test(cached) && cached.length < 10;
      return { v: cached, t: isErr ? "e" : typeOf(cached), f, cached };
    }
    default:
      return { v: String(raw), t: "s" };
  }
}

async function inspectParts(bytes: Uint8Array): Promise<string[]> {
  const warnings: string[] = [];
  try {
    const zip = await JSZip.loadAsync(bytes);
    const names = Object.keys(zip.files);
    if (names.some((n) => n.startsWith("xl/charts/"))) warnings.push("chartsMayBeLost");
    if (names.some((n) => n.startsWith("xl/pivotTables/") || n.startsWith("xl/pivotCache/"))) warnings.push("pivotsMayBeLost");
    if (names.some((n) => n.startsWith("xl/externalLinks/"))) warnings.push("externalLinks");
    if (names.some((n) => /vbaProject\.bin$/i.test(n))) warnings.push("macrosDropped");
    if (names.some((n) => n.startsWith("xl/drawings/") && n.endsWith(".xml") && !n.includes("_rels"))) warnings.push("drawingsMayBeLost");
    if (names.some((n) => n.startsWith("xl/slicers/") || n.startsWith("xl/timelines/"))) warnings.push("slicersMayBeLost");
    const sheetXml = await Promise.all(names.filter((n) => /^xl\/worksheets\/sheet\d+\.xml$/.test(n)).slice(0, 50).map((n) => zip.file(n)!.async("string")));
    if (sheetXml.some((x) => x.includes("<conditionalFormatting"))) warnings.push("conditionalFormatsMayChange");
    if (sheetXml.some((x) => x.includes("<sparklineGroups") || x.includes("x14:sparkline"))) warnings.push("sparklinesMayBeLost");
  } catch {
    /* sniff đã kiểm tra */
  }
  return warnings;
}

function sheetFromWorksheet(ws: ExcelJS.Worksheet): SheetModel {
  const s = newSheet(ws.name);
  s.sourceId = ws.id;
  s.state = (ws.state as SheetModel["state"]) ?? "visible";
  s.protected = !!(ws as unknown as { sheetProtection?: { sheet?: boolean } }).sheetProtection?.sheet;
  const view = ws.views?.[0] as { state?: string; xSplit?: number; ySplit?: number } | undefined;
  if (view?.state === "frozen") s.frozen = { rows: view.ySplit ?? 0, cols: view.xSplit ?? 0 };
  ws.eachRow({ includeEmpty: false }, (row, rn) => {
    if (row.height) s.rowHeights[rn - 1] = Math.round((row.height * 4) / 3);
    row.eachCell({ includeEmpty: false }, (cell, cn) => {
      if (cell.type === VT.Merge) return;
      const val = readValue(cell);
      const style = readStyle(cell);
      const numFmt = cell.numFmt && cell.numFmt !== "General" ? cell.numFmt : undefined;
      if (!val && !style) return;
      const cm: CellModel = { ...(val ?? { v: null, t: "s" }), numFmt, style };
      if (val && !val.f) cm.src = valueSig(cm);
      s.cells.set(key(rn - 1, cn - 1), cm);
    });
  });
  (ws.columns ?? []).forEach((col, i) => {
    if (col && col.width && Math.abs(col.width - 8.43) > 0.2) s.colWidths[i] = Math.round(col.width * 7 + 5);
  });
  const merges = (ws.model as unknown as { merges?: string[] }).merges;
  s.merges = Array.isArray(merges) ? [...merges] : [];
  s.sourceMerges = [...s.merges];
  const af = ws.autoFilter as unknown;
  if (typeof af === "string") s.autoFilter = af;
  const ext = usedExtent(s);
  s.rowCount = Math.max(ext.rows + 50, 100, ws.rowCount);
  s.colCount = Math.max(ext.cols + 5, 26, ws.columnCount);
  return s;
}

/** Tên được định nghĩa (workbook-level) → tham chiếu "Sheet!$A$1:$B$2". */
function readDefinedNames(wb: ExcelJS.Workbook): Record<string, string> {
  const out: Record<string, string> = {};
  try {
    const list = (wb.definedNames as unknown as { model?: { name: string; ranges: string[] }[] }).model ?? [];
    for (const d of list) if (d?.name && d.ranges?.length === 1) out[d.name.toLowerCase()] = d.ranges[0];
  } catch {
    /* không có tên */
  }
  return out;
}

export async function loadXlsx(bytes: Uint8Array): Promise<LoadResult> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer);
  const warnings = await inspectParts(bytes);
  const sheets = wb.worksheets.map(sheetFromWorksheet);
  if (!sheets.length) sheets.push(newSheet("Trang tính 1"));
  const model: WorkbookModel = { sheets, activeSheet: Math.max(0, sheets.findIndex((s) => s.state === "visible")), names: readDefinedNames(wb) };
  const view = (wb.views?.[0] as { activeTab?: number } | undefined)?.activeTab;
  if (typeof view === "number" && sheets[view]?.state === "visible") model.activeSheet = view;
  const rc = recalc(model);
  if (rc.stale) warnings.push("staleFormulas");
  if (rc.cycles.length) warnings.push("circularReferences");
  return { model, warnings, handle: { wb } };
}

function writeValue(cell: ExcelCell, m: CellModel) {
  if (m.f) {
    const result = m.t === "e" ? { error: m.v } : m.v instanceof Date ? m.v : m.v;
    cell.value = { formula: m.f, result } as ExcelJS.CellFormulaValue;
    return;
  }
  if (m.t === "e" && typeof m.v === "string") {
    cell.value = { error: m.v } as ExcelJS.CellErrorValue;
    return;
  }
  cell.value = m.v as ExcelJS.CellValue;
}

function writeStyle(cell: ExcelCell, st: CellStyle | undefined) {
  const s = st ?? {};
  cell.font = {
    ...(cell.font ?? {}),
    bold: !!s.bold,
    italic: !!s.italic,
    underline: !!s.underline,
    size: s.fontSize ?? 11,
    name: s.font ?? cell.font?.name ?? "Calibri",
    color: s.color ? { argb: hexToArgb(s.color) } : cell.font?.color,
  };
  if (s.fill) cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: hexToArgb(s.fill) } };
  else if ((cell.fill as ExcelJS.FillPattern | undefined)?.pattern === "solid") cell.fill = { type: "pattern", pattern: "none" };
  cell.alignment = { ...(cell.alignment ?? {}), horizontal: s.align, vertical: s.valign, wrapText: !!s.wrap };
}

/** Chữ ký giá trị để nhận ra ô chưa sửa. */
export function valueSig(m: Pick<CellModel, "v" | "t">): string {
  const v = m.v instanceof Date ? `D${m.v.getTime()}` : String(m.v);
  return `${m.t}:${v}`;
}
function sigOfExcel(cell: ExcelCell): string | null {
  const v = readValue(cell);
  return v && !v.f ? valueSig(v) : null;
}

function isMergeSlave(cell: ExcelCell): boolean {
  return cell.type === VT.Merge;
}

/** Ghi model vào workbook gốc (nếu có) rồi tuần tự hóa XLSX. */
export async function saveXlsx(model: WorkbookModel, handle?: XlsxHandle): Promise<Uint8Array> {
  const wb = handle?.wb ?? new ExcelJS.Workbook();
  if (!handle) {
    wb.creator = "TAKI Office Việt";
    wb.created = new Date();
  }
  wb.modified = new Date();
  const keepIds = new Set(model.sheets.map((s) => s.sourceId).filter((x): x is number => x !== undefined));
  // Xóa sheet người dùng đã xóa.
  for (const ws of [...wb.worksheets]) if (!keepIds.has(ws.id)) wb.removeWorksheet(ws.id);

  model.sheets.forEach((sheet, order) => {
    let ws = sheet.sourceId !== undefined ? wb.getWorksheet(sheet.sourceId) : undefined;
    if (!ws) {
      ws = wb.addWorksheet(`__taki_tmp_${order}_${Date.now()}`);
      sheet.sourceId = ws.id;
      const src = sheet.duplicateOf !== undefined ? wb.getWorksheet(sheet.duplicateOf) : undefined;
      if (src) {
        // Chép style ô từ sheet nguồn để bản sao giữ định dạng.
        src.eachRow({ includeEmpty: false }, (row, rn) => {
          row.eachCell({ includeEmpty: true }, (c, cn) => {
            ws!.getCell(rn, cn).style = JSON.parse(JSON.stringify(c.style ?? {}));
          });
          if (row.height) ws!.getRow(rn).height = row.height;
        });
      }
      sheet.duplicateOf = undefined;
    }
    ws.name = sheet.name;
    ws.state = sheet.state;
    (ws as unknown as { orderNo: number }).orderNo = order;
    // ExcelJS không dời vùng gộp khi splice → tách hết vùng gộp gốc trước, gộp lại theo model sau.
    if (sheet.ops.length > 0) {
      for (const m of sheet.sourceMerges ?? []) { try { ws.unMergeCells(m); } catch { /* đã tách */ } }
      sheet.sourceMerges = [];
    }
    // Phát lại chèn/xóa hàng cột để style ô chưa sửa đi theo dữ liệu.
    for (const op of sheet.ops) {
      if (op.kind === "rows") {
        if (op.delta > 0) ws.spliceRows(op.at + 1, 0, ...Array.from({ length: op.delta }, () => []));
        else ws.spliceRows(op.at + 1, -op.delta);
      } else if (op.delta > 0) ws.spliceColumns(op.at + 1, 0, ...Array.from({ length: op.delta }, () => []));
      else ws.spliceColumns(op.at + 1, -op.delta);
    }
    sheet.ops = [];
    // Gộp/tách ô theo thay đổi trong phiên.
    const before = new Set(sheet.sourceMerges ?? []);
    const after = new Set(sheet.merges);
    for (const m of before) if (!after.has(m)) { try { ws.unMergeCells(m); } catch { /* đã tách */ } }
    for (const m of after) if (!before.has(m)) { try { ws.mergeCells(m); } catch { /* chồng lấn */ } }
    sheet.sourceMerges = [...sheet.merges];
    // Ô không còn trong model → xóa giá trị (giữ style).
    ws.eachRow({ includeEmpty: false }, (row, rn) => {
      row.eachCell({ includeEmpty: false }, (cell, cn) => {
        if (isMergeSlave(cell)) return;
        const m = sheet.cells.get(key(rn - 1, cn - 1));
        if (!m && cell.value !== null) cell.value = null;
      });
    });
    for (const [k, m] of sheet.cells) {
      const [r, c] = parseKey(k);
      const cell = ws.getCell(r + 1, c + 1);
      if (isMergeSlave(cell)) continue;
      // Ô không đổi so với tệp gốc: giữ nguyên giá trị gốc (siêu liên kết, rich text…).
      if (!(m.src !== undefined && !m.f && m.src === valueSig(m) && sigOfExcel(cell) === m.src)) writeValue(cell, m);
      const fmt = m.numFmt ?? (m.v instanceof Date ? "dd/mm/yyyy" : undefined);
      if (fmt && cell.numFmt !== fmt) cell.numFmt = fmt;
      else if (!fmt && cell.numFmt && cell.numFmt !== "General" && m.t !== "d") cell.numFmt = "General";
      if (m.styleChanged || !handle) {
        writeStyle(cell, m.style);
        m.styleChanged = false;
      }
    }
    if (sheet.colWidthsChanged || !handle) {
      for (const [ci, px] of Object.entries(sheet.colWidths)) ws.getColumn(Number(ci) + 1).width = Math.max(1, Math.round(((px - 5) / 7) * 100) / 100);
      sheet.colWidthsChanged = false;
    }
    ws.views = sheet.frozen.rows || sheet.frozen.cols
      ? [{ state: "frozen", xSplit: sheet.frozen.cols, ySplit: sheet.frozen.rows, topLeftCell: undefined, activeCell: undefined }]
      : [{ state: "normal" }];
  });
  wb.views = [{ x: 0, y: 0, width: 20000, height: 12000, firstSheet: 0, activeTab: model.activeSheet, visibility: "visible" }];
  const buf = await wb.xlsx.writeBuffer();
  return new Uint8Array(buf as ArrayBuffer);
}

export interface WorkbookSummary {
  sheets: { name: string; state: string; rows: number; cols: number; formulas: number; sample: string[][] }[];
  warnings: string[];
}

/** Tóm tắt workbook cho CLI/MCP: tên sheet, kích thước dữ liệu, mẫu giá trị hiển thị. */
export async function readSummary(bytes: Uint8Array, sampleRows = 10): Promise<WorkbookSummary> {
  const { model, warnings } = await loadXlsx(bytes);
  return {
    warnings,
    sheets: model.sheets.map((s) => {
      const ext = usedExtent(s);
      const sample: string[][] = [];
      for (let r = 0; r < Math.min(ext.rows, sampleRows); r++) {
        const row: string[] = [];
        for (let c = 0; c < Math.min(ext.cols, 20); c++) row.push(formatValue(s.cells.get(key(r, c))));
        sample.push(row);
      }
      return { name: s.name, state: s.state, rows: ext.rows, cols: ext.cols, formulas: [...s.cells.values()].filter((c) => c.f).length, sample };
    }),
  };
}

export { DEFAULT_COL_PX };
