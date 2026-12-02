import { isAmbiguousDate, isAmbiguousNumber, parseDate, parseNumber, type DatePolicy, type NumberPolicy } from "./numbers";

/** Nhập CSV/TSV có delimiter, encoding, schema và preview (XLS-06, FLOW-02). */

export type CsvEncoding = "utf-8" | "utf-16le" | "utf-16be" | "windows-1258" | "windows-1252";
export type Delimiter = "," | ";" | "\t" | "|";

export interface DecodeResult {
  text: string;
  encoding: CsvEncoding;
  bom: boolean;
}

export function decodeText(bytes: Uint8Array, forced?: CsvEncoding): DecodeResult {
  let encoding: CsvEncoding = forced ?? "utf-8";
  let bom = false;
  let offset = 0;
  if (bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    bom = true;
    offset = 3;
    if (!forced) encoding = "utf-8";
  } else if (bytes[0] === 0xff && bytes[1] === 0xfe) {
    bom = true;
    offset = 2;
    if (!forced) encoding = "utf-16le";
  } else if (bytes[0] === 0xfe && bytes[1] === 0xff) {
    bom = true;
    offset = 2;
    if (!forced) encoding = "utf-16be";
  }
  const body = bytes.subarray(offset);
  if (!forced && !bom) {
    try {
      const text = new TextDecoder("utf-8", { fatal: true }).decode(body);
      return { text: text.normalize("NFC"), encoding: "utf-8", bom };
    } catch {
      encoding = "windows-1258";
    }
  }
  let text: string;
  try {
    text = new TextDecoder(encoding).decode(body);
  } catch {
    text = new TextDecoder("windows-1252").decode(body);
    encoding = "windows-1252";
  }
  return { text: text.normalize("NFC"), encoding, bom };
}

export function detectDelimiter(text: string): Delimiter {
  const lines = text.split(/\r?\n/).filter((l) => l.trim()).slice(0, 20);
  const candidates: Delimiter[] = [";", ",", "\t", "|"];
  let best: Delimiter = ",";
  let bestScore = -1;
  for (const d of candidates) {
    const counts = lines.map((l) => parseCsv(l, d)[0]?.length ?? 0);
    if (!counts.length) continue;
    const first = counts[0];
    if (first < 2) continue;
    const consistent = counts.filter((c) => c === first).length / counts.length;
    const score = consistent * 100 + first;
    if (score > bestScore) {
      bestScore = score;
      best = d;
    }
  }
  return best;
}

export interface CsvRecord {
  fields: string[];
  /** Dòng nguồn (1-based) nơi bản ghi bắt đầu — đúng cả khi ô có xuống dòng trong ngoặc kép. */
  line: number;
}

/**
 * Parser RFC 4180: hỗ trợ ngoặc kép, xuống dòng trong ô, "" thoát.
 * Giữ dòng trống ở giữa (là một hàng trống như Excel), chỉ bỏ dòng trống ở cuối tệp.
 */
export function parseCsvRecords(text: string, delimiter: Delimiter = ","): CsvRecord[] {
  const rows: CsvRecord[] = [];
  let row: string[] = [];
  let field = "";
  let inQuotes = false;
  let i = 0;
  let line = 1;
  let startLine = 1;
  const n = text.length;
  while (i < n) {
    const ch = text[i];
    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          field += '"';
          i += 2;
          continue;
        }
        inQuotes = false;
        i++;
        continue;
      }
      if (ch === "\n" || (ch === "\r" && text[i + 1] !== "\n")) line++;
      field += ch;
      i++;
      continue;
    }
    if (ch === '"' && field === "") {
      inQuotes = true;
      i++;
      continue;
    }
    if (ch === delimiter) {
      row.push(field);
      field = "";
      i++;
      continue;
    }
    if (ch === "\r" || ch === "\n") {
      row.push(field);
      rows.push({ fields: row, line: startLine });
      row = [];
      field = "";
      if (ch === "\r" && text[i + 1] === "\n") i++;
      i++;
      line++;
      startLine = line;
      continue;
    }
    field += ch;
    i++;
  }
  if (field !== "" || row.length) {
    row.push(field);
    rows.push({ fields: row, line: startLine });
  }
  const blank = (r: CsvRecord) => r.fields.length === 1 && r.fields[0] === "";
  while (rows.length && blank(rows[rows.length - 1])) rows.pop();
  return rows;
}

/** Như parseCsvRecords nhưng chỉ trả về mảng ô. */
export function parseCsv(text: string, delimiter: Delimiter = ","): string[][] {
  return parseCsvRecords(text, delimiter).map((r) => r.fields);
}

export function toCsv(rows: (string | number | null | undefined)[][], delimiter: Delimiter = ","): string {
  const esc = (v: string | number | null | undefined) => {
    const s = v === null || v === undefined ? "" : String(v);
    return /["\r\n]/.test(s) || s.includes(delimiter) ? `"${s.replace(/"/g, '""')}"` : s;
  };
  return rows.map((r) => r.map(esc).join(delimiter)).join("\r\n") + "\r\n";
}

/** Ô có thể bị diễn giải như công thức (CSV injection). */
export function looksLikeFormula(v: string): boolean {
  if (!/^[=+\-@\t\r]/.test(v)) return false;
  // Chỉ miễn khi toàn bộ chuỗi là một số hợp lệ (ví dụ -50.000, +84…); "-2+3+cmd|…" vẫn bị cảnh báo.
  const t = v.trim();
  return !(parseNumber(t, "vi").ok || parseNumber(t, "en").ok || /^\+\d{6,15}$/.test(t));
}

export type ColumnType = "text" | "number" | "integerVND" | "date" | "skip";

export interface ColumnSpec {
  name: string;
  type: ColumnType;
  numberPolicy?: NumberPolicy;
  datePolicy?: DatePolicy;
}

export interface ColumnSuggestion extends ColumnSpec {
  ambiguous: boolean;
  /** Có giá trị dạng mã (số 0 ở đầu) → nên giữ chuỗi. */
  leadingZeros: boolean;
}

/** Gợi ý schema; mã có số 0 đầu và điện thoại luôn là chuỗi. */
export function suggestSchema(header: string[], rows: string[][]): ColumnSuggestion[] {
  return header.map((name, ci) => {
    const values = rows.map((r) => (r[ci] ?? "").trim()).filter(Boolean).slice(0, 200);
    const leadingZeros = values.some((v) => /^0\d+$/.test(v) || /^\+?84\d{8,10}$/.test(v));
    const lname = name.toLowerCase();
    const idLike = /(mã|ma |^ma$|id|sku|điện thoại|dien thoai|sđt|sdt|phone|mst|mã số thuế)/i.test(lname);
    if (!values.length || leadingZeros || idLike) return { name, type: "text", ambiguous: false, leadingZeros };
    // Đa số giá trị hợp lệ (≥ 80%) thì nhận kiểu; dòng sai được báo lỗi riêng thay vì hạ cả cột về văn bản.
    const enough = (n: number) => n > 0 && n / values.length >= 0.8;
    const dmyOk = values.filter((v) => parseDate(v, "dmy").ok).length;
    const mdyOk = values.filter((v) => parseDate(v, "mdy").ok).length;
    const dateLike = values.filter((v) => /^\d{1,4}[/.\-]\d{1,2}[/.\-]\d{1,4}$/.test(v)).length;
    if (enough(dateLike) && (enough(dmyOk) || enough(mdyOk))) {
      const ambiguous = values.some(isAmbiguousDate);
      return { name, type: "date", datePolicy: dmyOk >= mdyOk ? "dmy" : "mdy", ambiguous, leadingZeros };
    }
    const viOk = values.filter((v) => parseNumber(v, "vi").ok).length;
    const enOk = values.filter((v) => parseNumber(v, "en").ok).length;
    if (enough(Math.max(viOk, enOk))) {
      const policy: NumberPolicy = viOk >= enOk ? "vi" : "en";
      const ambiguous = viOk > 0 && enOk > 0 && values.some(isAmbiguousNumber);
      const allInt = values.every((v) => {
        const r = parseNumber(v, policy);
        return !r.ok || Number.isInteger(r.value);
      });
      const money = /(tiền|tien|giá|gia|vnd|₫|thành tiền|amount|doanh thu)/i.test(lname);
      return { name, type: money && allInt ? "integerVND" : "number", numberPolicy: policy, ambiguous, leadingZeros };
    }
    return { name, type: "text", ambiguous: false, leadingZeros };
  });
}

export type TypedValue = string | number | Date | null;

export interface RowError {
  /** Số dòng trong tệp nguồn (1-based, kể cả header). */
  line: number;
  column: string;
  value: string;
  reason: string;
}

export interface ImportResult {
  header: string[];
  rows: TypedValue[][];
  errors: RowError[];
  /** Dòng nguồn bị loại do lỗi. */
  rejectedRows: { line: number; raw: string[] }[];
  formulaWarnings: { line: number; column: string; value: string }[];
  importedCount: number;
}

export interface ImportOptions {
  hasHeader: boolean;
  schema: ColumnSpec[];
  /** Ô trông như công thức: giữ dạng chuỗi (mặc định) hay bỏ dòng. */
  formulaPolicy?: "keepAsText";
  /** Số dòng nguồn của từng hàng dữ liệu (không gồm tiêu đề), từ parseCsvRecords. */
  lines?: number[];
}

export function applySchema(table: string[][], opts: ImportOptions): ImportResult {
  const header = opts.hasHeader ? table[0] ?? [] : opts.schema.map((c) => c.name);
  const body = opts.hasHeader ? table.slice(1) : table;
  const baseLine = opts.hasHeader ? 2 : 1;
  const out: ImportResult = { header: opts.schema.filter((c) => c.type !== "skip").map((c) => c.name), rows: [], errors: [], rejectedRows: [], formulaWarnings: [], importedCount: 0 };
  void header;
  body.forEach((raw, ri) => {
    const line = opts.lines?.[ri] ?? baseLine + ri;
    const rowErrors: RowError[] = [];
    const typed: TypedValue[] = [];
    opts.schema.forEach((col, ci) => {
      if (col.type === "skip") return;
      const v = (raw[ci] ?? "").trim();
      if (v === "") {
        typed.push(null);
        return;
      }
      switch (col.type) {
        case "text":
          if (looksLikeFormula(v)) out.formulaWarnings.push({ line, column: col.name, value: v });
          typed.push(raw[ci] ?? "");
          break;
        case "number": {
          const r = parseNumber(v, col.numberPolicy ?? "vi");
          if (r.ok) typed.push(r.value);
          else rowErrors.push({ line, column: col.name, value: v, reason: "number" });
          break;
        }
        case "integerVND": {
          const r = parseNumber(v, col.numberPolicy ?? "vi");
          if (r.ok && Number.isInteger(r.value)) typed.push(r.value);
          else rowErrors.push({ line, column: col.name, value: v, reason: r.ok ? "notInteger" : "number" });
          break;
        }
        case "date": {
          const r = parseDate(v, col.datePolicy ?? "dmy");
          if (r.ok) typed.push(r.value);
          else rowErrors.push({ line, column: col.name, value: v, reason: r.reason === "invalidDate" ? "invalidDate" : "date" });
          break;
        }
      }
    });
    if (rowErrors.length) {
      out.errors.push(...rowErrors);
      out.rejectedRows.push({ line, raw });
    } else {
      out.rows.push(typed);
    }
  });
  out.importedCount = out.rows.length;
  return out;
}
