import ExcelJS from "exceljs";
import { decodeText, detectDelimiter, parseCsvRecords } from "@taki/vn-tools";
import type { RawTable } from "./types";

const isZip = (b: Uint8Array) => b.length > 4 && b[0] === 0x50 && b[1] === 0x4b;

type Cell = string | number | Date | null;
const filled = (c: Cell) => c !== null && String(c).trim() !== "";
const isLabel = (c: Cell) => typeof c === "string" && c.trim() !== "" && !/^[-+(]?[\d.,\s/:%₫$-]+\)?$/.test(c.trim());

/**
 * Chọn dòng tiêu đề: bỏ qua các dòng tiêu đề báo cáo/kỳ phía trên (thường chỉ 1–2 ô).
 * Dòng tiêu đề = dòng đầu tiên (trong 30 dòng đầu) có ≥ 2 ô chữ và số ô chữ ≥ 60% số ô có dữ liệu của dòng rộng nhất.
 * Người dùng có thể chỉ định `headerRow` (số dòng như Excel hiển thị).
 */
export function pickHeaderIndex(rows: { cells: Cell[]; lineNo: number }[], headerRow?: number): number {
  if (headerRow !== undefined) {
    const i = rows.findIndex((r) => r.lineNo === headerRow);
    if (i >= 0) return i;
  }
  const head = rows.slice(0, 30);
  const widest = Math.max(0, ...head.map((r) => r.cells.filter(filled).length));
  const i = head.findIndex((r) => {
    const labels = r.cells.filter(isLabel).length;
    return labels >= 2 && labels >= Math.ceil(widest * 0.6);
  });
  return i >= 0 ? i : rows.findIndex((r) => r.cells.some(filled));
}

/** Đọc CSV/TSV (mọi bảng mã, delimiter) hoặc XLSX (sheet đầu hoặc sheet chỉ định). Dòng tiêu đề: xem `pickHeaderIndex`. */
export async function readTable(bytes: Uint8Array, fileName: string, opts: { fileId?: string; sheet?: string; headerRow?: number } = {}): Promise<RawTable & { sheets?: string[]; headerLineNo?: number }> {
  const fileId = opts.fileId ?? fileName;
  if (isZip(bytes)) {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer);
    const sheets = wb.worksheets.map((w) => w.name);
    const ws = (opts.sheet ? wb.getWorksheet(opts.sheet) : undefined) ?? wb.worksheets.find((w) => w.state === "visible") ?? wb.worksheets[0];
    if (!ws) return { fileId, fileName, header: [], rows: [], sheets };
    const all: { cells: (string | number | Date | null)[]; lineNo: number }[] = [];
    ws.eachRow({ includeEmpty: false }, (row, n) => {
      const cells: (string | number | Date | null)[] = [];
      const cnt = Math.max(row.cellCount, row.actualCellCount);
      for (let c = 1; c <= cnt; c++) cells.push(cellValue(row.getCell(c).value));
      all.push({ cells, lineNo: n });
    });
    const hi = pickHeaderIndex(all, opts.headerRow);
    if (hi < 0) return { fileId, fileName, sheet: ws.name, header: [], rows: [], sheets };
    const header = all[hi].cells.map((c) => (c === null ? "" : String(c).trim()));
    return { fileId, fileName, sheet: ws.name, header, headerLineNo: all[hi].lineNo, rows: all.slice(hi + 1).filter((r) => r.cells.some(filled)), sheets };
  }
  const { text } = decodeText(bytes);
  // Bỏ các dòng tiêu đề báo cáo (không có dấu phân cách) phía trên khi đoán dấu phân cách.
  const lines = text.split(/\r?\n/);
  const firstTabular = lines.findIndex((l, i) => i < 30 && /[;,\t|]/.test(l));
  const delim = /\.tsv$/i.test(fileName) ? "\t" : detectDelimiter(firstTabular > 0 ? lines.slice(firstTabular).join("\n") : text);
  const recs = parseCsvRecords(text, delim);
  const hi = pickHeaderIndex(recs.map((r) => ({ cells: r.fields, lineNo: r.line })), opts.headerRow);
  if (hi < 0) return { fileId, fileName, header: [], rows: [] };
  return {
    fileId,
    fileName,
    headerLineNo: recs[hi].line,
    header: recs[hi].fields.map((f) => f.trim()),
    rows: recs
      .slice(hi + 1)
      .filter((r) => r.fields.some((f) => f.trim() !== ""))
      .map((r) => ({ cells: r.fields, lineNo: r.line })),
  };
}

function cellValue(v: ExcelJS.CellValue): string | number | Date | null {
  if (v === null || v === undefined) return null;
  if (typeof v === "number" || typeof v === "string") return v;
  if (v instanceof Date) return v;
  if (typeof v === "boolean") return String(v);
  if (typeof v === "object") {
    const o = v as { result?: unknown; text?: unknown; richText?: { text: string }[] };
    if (o.result !== undefined) return cellValue(o.result as ExcelJS.CellValue);
    if (Array.isArray(o.richText)) return o.richText.map((r) => r.text).join("");
    if (typeof o.text === "string") return o.text;
  }
  return String(v);
}
