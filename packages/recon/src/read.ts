import ExcelJS from "exceljs";
import { decodeText, detectDelimiter, parseCsvRecords } from "@taki/vn-tools";
import type { RawTable } from "./types";

const isZip = (b: Uint8Array) => b.length > 4 && b[0] === 0x50 && b[1] === 0x4b;

/** Đọc CSV/TSV (mọi bảng mã, delimiter) hoặc XLSX (sheet đầu hoặc sheet chỉ định). Dòng tiêu đề = dòng không rỗng đầu tiên. */
export async function readTable(bytes: Uint8Array, fileName: string, opts: { fileId?: string; sheet?: string } = {}): Promise<RawTable & { sheets?: string[] }> {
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
    const hi = all.findIndex((r) => r.cells.some((c) => c !== null && String(c).trim() !== ""));
    if (hi < 0) return { fileId, fileName, sheet: ws.name, header: [], rows: [], sheets };
    const header = all[hi].cells.map((c) => (c === null ? "" : String(c).trim()));
    return { fileId, fileName, sheet: ws.name, header, rows: all.slice(hi + 1).filter((r) => r.cells.some((c) => c !== null && String(c).trim() !== "")), sheets };
  }
  const { text } = decodeText(bytes);
  const delim = /\.tsv$/i.test(fileName) ? "\t" : detectDelimiter(text);
  const recs = parseCsvRecords(text, delim);
  const hi = recs.findIndex((r) => r.fields.some((f) => f.trim() !== ""));
  if (hi < 0) return { fileId, fileName, header: [], rows: [] };
  return {
    fileId,
    fileName,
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
