import { applySchema, decodeText, detectDelimiter, looksLikeFormula, parseCsvRecords, suggestSchema, toCsv, type ColumnSpec, type CsvEncoding, type Delimiter, type ImportResult } from "@taki/vn-tools";
import { formatCellValue, isDateFormat } from "./format";
import { a1, key, newSheet, usedExtent, type SheetModel, type WorkbookModel } from "./model";

export interface CsvImportOptions {
  delimiter?: Delimiter;
  encoding?: CsvEncoding;
  hasHeader?: boolean;
  /** Không truyền → gợi ý tự động. "raw" → tất cả là văn bản. */
  schema?: ColumnSpec[] | "raw";
  /** Đưa dòng lỗi sang sheet riêng "Dòng lỗi". */
  rejectedSheet?: boolean;
  sheetName?: string;
}

export interface CsvImportOutcome {
  model: WorkbookModel;
  result: ImportResult;
  delimiter: Delimiter;
  encoding: CsvEncoding;
  bom: boolean;
  schema: ColumnSpec[];
}

/** Bảng thô sau decode + parse (để xem trước). */
export function previewCsv(bytes: Uint8Array, opts: { delimiter?: Delimiter; encoding?: CsvEncoding } = {}) {
  const dec = decodeText(bytes, opts.encoding);
  const delimiter = opts.delimiter ?? detectDelimiter(dec.text);
  const records = parseCsvRecords(dec.text, delimiter);
  // lines[i] = dòng nguồn của table[i] (đúng cả khi ô có xuống dòng trong ngoặc kép).
  return { table: records.map((r) => r.fields), lines: records.map((r) => r.line), delimiter, encoding: dec.encoding, bom: dec.bom };
}

export function sheetFromImport(result: ImportResult, schema: ColumnSpec[], name: string): SheetModel {
  const s = newSheet(name);
  const cols = schema.filter((c) => c.type !== "skip");
  cols.forEach((c, ci) => s.cells.set(key(0, ci), { v: c.name, t: "s", style: { bold: true } }));
  result.rows.forEach((row, ri) => {
    row.forEach((v, ci) => {
      if (v === null) return;
      const spec = cols[ci];
      if (v instanceof Date) s.cells.set(key(ri + 1, ci), { v, t: "d", numFmt: "dd/mm/yyyy" });
      else if (typeof v === "number") s.cells.set(key(ri + 1, ci), { v, t: "n", numFmt: spec.type === "integerVND" ? '#,##0 "₫"' : undefined });
      else s.cells.set(key(ri + 1, ci), { v, t: "s", numFmt: spec.type === "text" && /^0\d/.test(v) ? "@" : undefined });
    });
  });
  s.frozen = { rows: 1, cols: 0 };
  // Tự giãn cột theo nội dung (ước lượng ~7,5 px/ký tự, tối đa 360 px) để không cắt chữ sau khi nhập.
  cols.forEach((c, ci) => {
    let longest = c.name.length;
    for (let r = 1; r <= Math.min(result.rows.length, 500); r++) {
      const cell = s.cells.get(key(r, ci));
      if (!cell || cell.v === null) continue;
      const shown = cell.v instanceof Date ? 10 : typeof cell.v === "number" ? new Intl.NumberFormat("vi-VN").format(cell.v).length + (cell.numFmt?.includes("₫") ? 2 : 0) : String(cell.v).length;
      longest = Math.max(longest, shown);
    }
    const px = Math.min(360, Math.max(64, Math.round(longest * 7.5 + 18)));
    if (px > 88) s.colWidths[ci] = px;
  });
  if (Object.keys(s.colWidths).length) s.colWidthsChanged = true;
  const ext = usedExtent(s);
  s.rowCount = Math.max(100, ext.rows + 50);
  s.colCount = Math.max(26, ext.cols + 5);
  return s;
}

export function csvToModel(bytes: Uint8Array, opts: CsvImportOptions = {}): CsvImportOutcome {
  const { table, lines, delimiter, encoding, bom } = previewCsv(bytes, opts);
  const hasHeader = opts.hasHeader ?? true;
  const header = hasHeader ? table[0] ?? [] : (table[0] ?? []).map((_, i) => `Cột ${i + 1}`);
  const width = Math.max(header.length, ...table.map((r) => r.length));
  const fullHeader = Array.from({ length: width }, (_, i) => header[i] ?? `Cột ${i + 1}`);
  const body = hasHeader ? table.slice(1) : table;
  const schema: ColumnSpec[] =
    opts.schema === "raw" ? fullHeader.map((name) => ({ name, type: "text" as const })) : opts.schema ?? suggestSchema(fullHeader, body).map(({ name, type, numberPolicy, datePolicy }) => ({ name, type, numberPolicy, datePolicy }));
  const result = applySchema(hasHeader ? table : [fullHeader, ...table], { hasHeader: true, schema, lines: hasHeader ? lines.slice(1) : lines });
  const sheets = [sheetFromImport(result, schema, opts.sheetName ?? "Trang tính 1")];
  if (opts.rejectedSheet && result.rejectedRows.length) {
    const s = newSheet("Dòng lỗi");
    ["Dòng nguồn", "Lý do", ...fullHeader].forEach((h, ci) => s.cells.set(key(0, ci), { v: h, t: "s", style: { bold: true } }));
    result.rejectedRows.forEach((rr, i) => {
      const reasons = result.errors.filter((e) => e.line === rr.line).map((e) => `${e.column}: ${e.reason}`).join("; ");
      s.cells.set(key(i + 1, 0), { v: rr.line, t: "n" });
      s.cells.set(key(i + 1, 1), { v: reasons, t: "s" });
      rr.raw.forEach((v, ci) => v !== "" && s.cells.set(key(i + 1, ci + 2), { v, t: "s" }));
    });
    sheets.push(s);
  }
  return { model: { sheets, activeSheet: 0 }, result, delimiter, encoding, bom, schema };
}

export interface CsvExport {
  bytes: Uint8Array;
  formulaCells: number;
  /** Ô có thể bị diễn giải như công thức ở ứng dụng khác (A1 ...). */
  injectionWarnings: string[];
}

/**
 * Xuất một sheet ra CSV. values="raw": số dạng máy (dấu chấm thập phân), ngày dd/mm/yyyy;
 * values="display": như trên lưới.
 */
export function modelSheetToCsv(sheet: SheetModel, opts: { delimiter?: Delimiter; bom?: boolean; values?: "raw" | "display" } = {}): CsvExport {
  const delimiter = opts.delimiter ?? ",";
  const ext = usedExtent(sheet);
  const rows: string[][] = [];
  let formulaCells = 0;
  const injectionWarnings: string[] = [];
  for (let r = 0; r < ext.rows; r++) {
    const row: string[] = [];
    for (let c = 0; c < ext.cols; c++) {
      const cell = sheet.cells.get(key(r, c));
      if (!cell || cell.v === null) {
        row.push("");
        continue;
      }
      if (cell.f) formulaCells++;
      let s: string;
      if (opts.values === "display") s = formatCellValue(cell.v, cell.numFmt);
      else if (cell.v instanceof Date) s = formatCellValue(cell.v, "dd/mm/yyyy");
      else if (typeof cell.v === "number" && cell.numFmt && isDateFormat(cell.numFmt)) s = formatCellValue(cell.v, "dd/mm/yyyy");
      else if (typeof cell.v === "boolean") s = cell.v ? "TRUE" : "FALSE";
      else s = String(cell.v);
      if (typeof cell.v === "string" && looksLikeFormula(cell.v)) injectionWarnings.push(a1(r, c));
      row.push(s);
    }
    rows.push(row);
  }
  const text = toCsv(rows, delimiter);
  const body = new TextEncoder().encode(text);
  if (opts.bom === false) return { bytes: body, formulaCells, injectionWarnings };
  const out = new Uint8Array(body.length + 3);
  out.set([0xef, 0xbb, 0xbf]);
  out.set(body, 3);
  return { bytes: out, formulaCells, injectionWarnings };
}
