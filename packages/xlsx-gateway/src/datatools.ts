import { formatValue } from "./format";
import { offsetFormula, parseInput } from "./formula";
import { a1, colIndex, colName, key, parseKey, parseRangeA1, rangeA1, type BorderLine, type CellBorder, type CellModel, type Range, type SheetModel, type WorkbookModel } from "./model";

/* =====================================================================
 * Công cụ dữ liệu (XLS-09), thống kê, truy vết công thức, tên định nghĩa (XLS-08),
 * viền và định dạng dạng bảng (XLS-07). Hàm thuần: trả về danh sách thay đổi ô
 * để editor gom thành một bước hoàn tác.
 * ===================================================================== */

export interface CellEdit {
  k: string;
  before?: CellModel;
  after?: CellModel;
}

const norm = (s: string) => s.normalize("NFC");

function asCell(text: string, parseNumbers: boolean): CellModel | undefined {
  if (text === "") return undefined;
  if (!parseNumbers || /^[=+@]/.test(text)) return { v: text, t: "s" };
  return parseInput(text) ?? { v: text, t: "s" };
}

/* ---------- Văn bản thành cột ---------- */

export interface TextToColumnsOptions {
  mode: "delimiter" | "fixed";
  /** Ký tự phân cách (",", ";", "\t", " ", "|" hoặc chuỗi tùy ý). */
  delimiter?: string;
  /** Vị trí cắt (số ký tự) cho chế độ cố định. */
  widths?: number[];
  /** Coi nhiều dấu phân cách liền nhau là một. */
  mergeDelimiters?: boolean;
  /** Đọc số/ngày kiểu Việt Nam (mặc định có). Mã có số 0 đầu vẫn giữ là văn bản. */
  parseNumbers?: boolean;
  trim?: boolean;
}

export function splitText(text: string, o: TextToColumnsOptions): string[] {
  let parts: string[];
  if (o.mode === "fixed") {
    const cuts = [...(o.widths ?? [])].filter((n) => n > 0).sort((a, b) => a - b);
    parts = [];
    let prev = 0;
    for (const c of cuts) {
      parts.push(text.slice(prev, c));
      prev = c;
    }
    parts.push(text.slice(prev));
  } else {
    const d = o.delimiter ?? ",";
    parts = text.split(d);
    if (o.mergeDelimiters) parts = parts.filter((p, i) => p !== "" || i === 0);
  }
  return o.trim === false ? parts : parts.map((p) => p.trim());
}

/**
 * Tách cột `col` (hàng r1..r2) sang các cột bên phải (cột đầu thay bằng phần thứ nhất, như Excel).
 * `conflicts`: ô đích (ngoài cột nguồn) đang có dữ liệu — editor phải hỏi trước khi ghi đè.
 */
export function textToColumns(sheet: SheetModel, col: number, r1: number, r2: number, o: TextToColumnsOptions) {
  const edits: CellEdit[] = [];
  const conflicts: string[] = [];
  const preview: string[][] = [];
  let maxParts = 1;
  for (let r = r1; r <= r2; r++) {
    const src = sheet.cells.get(key(r, col));
    if (!src || src.f || typeof src.v !== "string") continue;
    const parts = splitText(norm(src.v), o);
    if (preview.length < 10) preview.push(parts);
    maxParts = Math.max(maxParts, parts.length);
    parts.forEach((p, i) => {
      const k = key(r, col + i);
      const before = sheet.cells.get(k);
      if (i > 0 && before && before.v !== null && before.v !== "") conflicts.push(a1(r, col + i));
      const val = asCell(p, o.parseNumbers !== false);
      const after = val ? { ...val, style: before?.style, numFmt: val.v instanceof Date ? "dd/mm/yyyy" : val.numFmt ?? before?.numFmt, styleChanged: !!before?.style } : before?.style ? { v: null, t: "s" as const, style: before.style } : undefined;
      edits.push({ k, before, after });
    });
  }
  return { edits, conflicts, preview, maxParts };
}

/* ---------- Loại bỏ trùng ---------- */

function keyOf(sheet: SheetModel, r: number, cols: number[]): string {
  return cols.map((c) => norm(formatValue(sheet.cells.get(key(r, c)))).trim().toLowerCase()).join("\u0001");
}

/**
 * Giữ dòng đầu tiên của mỗi khóa trong `range`, dồn các dòng còn lại lên trên (ô ngoài vùng không đổi).
 * `keyCols` là chỉ số cột tuyệt đối dùng để so trùng.
 */
export function removeDuplicates(sheet: SheetModel, range: Range, keyCols: number[], hasHeader: boolean) {
  const start = hasHeader ? range.r1 + 1 : range.r1;
  const seen = new Set<string>();
  const keptRows: number[] = [];
  let removed = 0;
  for (let r = start; r <= range.r2; r++) {
    const k = keyOf(sheet, r, keyCols);
    const empty = keyCols.every((c) => { const v = sheet.cells.get(key(r, c))?.v; return v === null || v === undefined || v === ""; });
    if (!empty && seen.has(k)) { removed++; continue; }
    seen.add(k);
    keptRows.push(r);
  }
  const edits: CellEdit[] = [];
  if (removed) {
    for (let i = 0; i < range.r2 - start + 1; i++) {
      const dst = start + i;
      const srcRow = keptRows[i];
      for (let c = range.c1; c <= range.c2; c++) {
        const k = key(dst, c);
        const before = sheet.cells.get(k);
        const src = srcRow !== undefined ? sheet.cells.get(key(srcRow, c)) : undefined;
        if (before === src) continue;
        // Công thức đi theo hàng: tham chiếu tương đối dời theo số hàng đã dịch (như Excel khi xóa hàng trùng).
        const f = src?.f && srcRow !== dst ? offsetFormula(src.f, dst - srcRow, 0) : src?.f;
        edits.push({ k, before, after: src ? { ...src, f, style: src.style ? { ...src.style } : undefined, styleChanged: true } : undefined });
      }
    }
  }
  return { edits, removed, kept: keptRows.length, keptRows };
}

/* ---------- Chuẩn hóa khoảng trắng / Unicode ---------- */

export function cleanText(s: string): string {
  return norm(s).replace(/[   ​﻿]/g, " ").replace(/[ \t]+/g, " ").replace(/ *\n */g, "\n").trim();
}

export function trimNormalize(sheet: SheetModel, range: Range) {
  const edits: CellEdit[] = [];
  for (const [k, cell] of sheet.cells) {
    const [r, c] = parseKey(k);
    if (r < range.r1 || r > range.r2 || c < range.c1 || c > range.c2) continue;
    if (cell.f || typeof cell.v !== "string") continue;
    const v = cleanText(cell.v);
    if (v !== cell.v) edits.push({ k, before: cell, after: { ...cell, v } });
  }
  return { edits, changed: edits.length };
}

/* ---------- Ghép cột ---------- */

export function joinColumns(sheet: SheetModel, r1: number, r2: number, cols: number[], sep: string, target: number, headerRow?: number) {
  const edits: CellEdit[] = [];
  for (let r = r1; r <= r2; r++) {
    const k = key(r, target);
    const before = sheet.cells.get(k);
    let text: string;
    if (headerRow === r) text = cols.map((c) => formatValue(sheet.cells.get(key(r, c))) || colName(c)).join(" + ");
    else text = cols.map((c) => formatValue(sheet.cells.get(key(r, c)))).filter((x) => x !== "").join(sep);
    edits.push({ k, before, after: text ? { v: text, t: "s", style: before?.style } : before?.style ? { v: null, t: "s", style: before.style } : undefined });
  }
  return { edits };
}

/* ---------- Dòng lỗi ---------- */

export interface ErrorRow {
  r: number;
  reasons: string[];
}

export function errorRows(sheet: SheetModel, range: Range, hasHeader: boolean): ErrorRow[] {
  const start = hasHeader ? range.r1 + 1 : range.r1;
  const numericCol = new Map<number, boolean>();
  for (let c = range.c1; c <= range.c2; c++) {
    let n = 0, t = 0;
    for (let r = start; r <= range.r2; r++) {
      const cell = sheet.cells.get(key(r, c));
      if (!cell || cell.v === null || cell.v === "") continue;
      if (typeof cell.v === "number") n++;
      else if (cell.t === "s") t++;
    }
    numericCol.set(c, n >= 3 && n / Math.max(1, n + t) >= 0.8);
  }
  const out: ErrorRow[] = [];
  for (let r = start; r <= range.r2; r++) {
    const reasons: string[] = [];
    for (let c = range.c1; c <= range.c2; c++) {
      const cell = sheet.cells.get(key(r, c));
      if (!cell) continue;
      const name = hasHeader ? formatValue(sheet.cells.get(key(range.r1, c))) || colName(c) : colName(c);
      if (cell.t === "e") reasons.push(`${name}: lỗi ${String(cell.v)}`);
      else if (numericCol.get(c) && cell.t === "s" && cell.v !== "" && cell.v !== null) {
        const looksNum = /^[\s+-]?[\d.,\s]+(₫|đ|%)?\s*$/.test(String(cell.v));
        reasons.push(looksNum ? `${name}: số đang lưu dạng văn bản (“${cell.v}”)` : `${name}: văn bản trong cột số (“${String(cell.v).slice(0, 30)}”)`);
      }
    }
    if (reasons.length) out.push({ r, reasons });
  }
  return out;
}

/* ---------- Thống kê ---------- */

export interface Stats {
  count: number;
  numbers: number;
  blanks: number;
  sum: number;
  avg: number | null;
  min: number | null;
  max: number | null;
  median: number | null;
  stdev: number | null;
}

export function statsOf(values: (CellModel | undefined)[]): Stats {
  const nums: number[] = [];
  let count = 0, blanks = 0;
  for (const c of values) {
    if (!c || c.v === null || c.v === "") { blanks++; continue; }
    count++;
    if (typeof c.v === "number") nums.push(c.v);
  }
  nums.sort((a, b) => a - b);
  const sum = nums.reduce((a, b) => a + b, 0);
  const n = nums.length;
  const avg = n ? sum / n : null;
  const median = n ? (n % 2 ? nums[(n - 1) / 2] : (nums[n / 2 - 1] + nums[n / 2]) / 2) : null;
  const stdev = n > 1 ? Math.sqrt(nums.reduce((a, b) => a + (b - avg!) ** 2, 0) / (n - 1)) : null;
  return { count, numbers: n, blanks, sum, avg, min: n ? nums[0] : null, max: n ? nums[n - 1] : null, median, stdev };
}

export function rangeStats(sheet: SheetModel, range: Range, skipRow?: (r: number) => boolean): Stats {
  const vals: (CellModel | undefined)[] = [];
  const area = (range.r2 - range.r1 + 1) * (range.c2 - range.c1 + 1);
  if (area > 200000) {
    for (const [k, cell] of sheet.cells) {
      const [r, c] = parseKey(k);
      if (r >= range.r1 && r <= range.r2 && c >= range.c1 && c <= range.c2 && !skipRow?.(r)) vals.push(cell);
    }
    const s = statsOf(vals);
    return { ...s, blanks: Math.max(0, area - s.count) };
  }
  for (let r = range.r1; r <= range.r2; r++) {
    if (skipRow?.(r)) continue;
    for (let c = range.c1; c <= range.c2; c++) vals.push(sheet.cells.get(key(r, c)));
  }
  return statsOf(vals);
}

export interface ColumnSummary {
  col: number;
  name: string;
  kind: "Số" | "Văn bản" | "Ngày" | "Hỗn hợp" | "Trống";
  filled: number;
  blanks: number;
  distinct: number;
  stats: Stats;
  top?: { value: string; count: number }[];
}

export function columnSummary(sheet: SheetModel, range: Range, hasHeader: boolean, skipRow?: (r: number) => boolean): ColumnSummary[] {
  const start = hasHeader ? range.r1 + 1 : range.r1;
  const out: ColumnSummary[] = [];
  for (let c = range.c1; c <= Math.min(range.c2, range.c1 + 60); c++) {
    const vals: (CellModel | undefined)[] = [];
    const freq = new Map<string, number>();
    let nNum = 0, nText = 0, nDate = 0;
    for (let r = start; r <= range.r2; r++) {
      if (skipRow?.(r)) continue;
      const cell = sheet.cells.get(key(r, c));
      vals.push(cell);
      if (!cell || cell.v === null || cell.v === "") continue;
      if (cell.v instanceof Date || cell.t === "d") nDate++;
      else if (typeof cell.v === "number") nNum++;
      else nText++;
      const t = formatValue(cell);
      freq.set(t, (freq.get(t) ?? 0) + 1);
    }
    const st = statsOf(vals);
    const kinds = [nNum && "Số", nText && "Văn bản", nDate && "Ngày"].filter(Boolean) as ColumnSummary["kind"][];
    out.push({
      col: c,
      name: hasHeader ? formatValue(sheet.cells.get(key(range.r1, c))) || colName(c) : colName(c),
      kind: kinds.length === 0 ? "Trống" : kinds.length > 1 ? "Hỗn hợp" : kinds[0],
      filled: st.count,
      blanks: st.blanks,
      distinct: freq.size,
      stats: st,
      top: nText ? [...freq.entries()].sort((a, b) => b[1] - a[1]).slice(0, 3).map(([value, count]) => ({ value, count })) : undefined,
    });
  }
  return out;
}

/* ---------- Truy vết công thức ---------- */

const REF_RE = /((?:'(?:[^']|'')+'|[A-Za-z_À-ỹ][\w.À-ỹ]*)!)?(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?::(\$?)([A-Za-z]{1,3})(\$?)(\d+))?(?![\w(!])/g;

export interface RefHit {
  sheet: string;
  range: Range;
  text: string;
}

export function formulaRefs(f: string, ownerSheet: string): RefHit[] {
  const out: RefHit[] = [];
  const parts = f.split(/("(?:[^"]|"")*")/);
  parts.forEach((part, i) => {
    if (i % 2 === 1) return;
    for (const m of part.matchAll(REF_RE)) {
      const before = part[(m.index ?? 0) - 1];
      if (before && /[\w.]/.test(before) && !m[1]) continue;
      const c1 = colIndex(m[3]);
      if (c1 > 16383) continue;
      const r1 = Number(m[5]) - 1;
      const c2 = m[7] ? colIndex(m[7]) : c1;
      const r2 = m[9] ? Number(m[9]) - 1 : r1;
      const sheet = m[1] ? m[1].slice(0, -1).replace(/^'|'$/g, "").replace(/''/g, "'") : ownerSheet;
      out.push({ sheet, range: { r1: Math.min(r1, r2), c1: Math.min(c1, c2), r2: Math.max(r1, r2), c2: Math.max(c1, c2) }, text: m[0] });
    }
  });
  return out;
}

function namesIn(f: string, model: WorkbookModel): string[] {
  if (!model.names) return [];
  const out: string[] = [];
  const stripped = f.replace(/"(?:[^"]|"")*"/g, "");
  for (const m of stripped.matchAll(/[A-Za-z_À-ỹ][\w.À-ỹ]*/g)) {
    const n = m[0].toLowerCase();
    if (model.names[n] && stripped[(m.index ?? 0) + m[0].length] !== "(") out.push(n);
  }
  return [...new Set(out)];
}

/** Ô/vùng mà công thức tại ô (r,c) phụ thuộc vào. */
export function precedents(model: WorkbookModel, sheet: SheetModel, r: number, c: number): { label: string; sheet: string; range: Range }[] {
  const cell = sheet.cells.get(key(r, c));
  if (!cell?.f) return [];
  const out = formulaRefs(cell.f, sheet.name).map((h) => ({ label: `${h.sheet === sheet.name ? "" : `${h.sheet}!`}${rangeA1(h.range)}`, sheet: h.sheet, range: h.range }));
  for (const n of namesIn(cell.f, model)) {
    const hit = formulaRefs(model.names![n], sheet.name)[0];
    const disp = model.nameDisplay?.[n] ?? n;
    if (hit) out.push({ label: `${disp} → ${hit.sheet}!${rangeA1(hit.range)}`, sheet: hit.sheet, range: hit.range });
  }
  return out;
}

/** Ô có công thức tham chiếu tới (r,c) — trực tiếp hoặc qua tên định nghĩa. */
export function dependents(model: WorkbookModel, sheet: SheetModel, r: number, c: number): { label: string; sheet: string; r: number; c: number }[] {
  const out: { label: string; sheet: string; r: number; c: number }[] = [];
  const hitsCell = (h: { sheet: string; range: Range }) => h.sheet.toLowerCase() === sheet.name.toLowerCase() && r >= h.range.r1 && r <= h.range.r2 && c >= h.range.c1 && c <= h.range.c2;
  const viaNames = new Set(Object.entries(model.names ?? {}).filter(([, ref]) => formulaRefs(ref, sheet.name).some(hitsCell)).map(([n]) => n));
  for (const s of model.sheets) {
    for (const [k, cell] of s.cells) {
      if (!cell.f) continue;
      const refs = formulaRefs(cell.f, s.name);
      if (refs.some(hitsCell) || (viaNames.size && namesIn(cell.f, model).some((n) => viaNames.has(n)))) {
        const [rr, cc] = parseKey(k);
        out.push({ label: `${s.name === sheet.name ? "" : `${s.name}!`}${a1(rr, cc)}`, sheet: s.name, r: rr, c: cc });
        if (out.length >= 500) return out;
      }
    }
  }
  return out;
}

/** Ô có lỗi (#REF!, #DIV/0!…) trong workbook — điểm khởi đầu truy nguồn lỗi. */
export function errorCells(model: WorkbookModel): { sheet: string; r: number; c: number; error: string; formula?: string }[] {
  const out: { sheet: string; r: number; c: number; error: string; formula?: string }[] = [];
  for (const s of model.sheets) for (const [k, cell] of s.cells) if (cell.t === "e") { const [r, c] = parseKey(k); out.push({ sheet: s.name, r, c, error: String(cell.v), formula: cell.f }); if (out.length >= 500) return out; }
  return out;
}

/** Công thức tham chiếu workbook ngoài ([1]Sheet!A1 hoặc '[Tệp.xlsx]Sheet'!A1). */
export function externalRefCells(model: WorkbookModel): { sheet: string; cell: string; formula: string }[] {
  const out: { sheet: string; cell: string; formula: string }[] = [];
  for (const s of model.sheets) for (const [k, cell] of s.cells) if (cell.f && /\[[^\]]+\]/.test(cell.f.replace(/"(?:[^"]|"")*"/g, ""))) { const [r, c] = parseKey(k); out.push({ sheet: s.name, cell: a1(r, c), formula: cell.f }); }
  return out;
}

/* ---------- Tên định nghĩa ---------- */

export function validDefinedName(name: string): string | null {
  const n = name.trim();
  if (!n) return "Tên không được để trống.";
  if (n.length > 255) return "Tên quá dài.";
  if (!/^[A-Za-z_\\À-ỹ][\w.À-ỹ]*$/.test(n)) return "Tên phải bắt đầu bằng chữ hoặc _ và không chứa khoảng trắng.";
  if (/^[A-Za-z]{1,3}\d+$/.test(n) || /^R\d*C\d*$/i.test(n) || /^(TRUE|FALSE)$/i.test(n)) return "Tên không được trùng địa chỉ ô (như A1) hoặc TRUE/FALSE.";
  return null;
}

export function listNames(model: WorkbookModel): { name: string; ref: string }[] {
  return Object.entries(model.names ?? {}).map(([k, ref]) => ({ name: model.nameDisplay?.[k] ?? k, ref })).sort((a, b) => a.name.localeCompare(b.name, "vi"));
}

/** Thêm/sửa tên. Trả về lỗi hoặc null. `oldName` để đổi tên. */
export function setDefinedName(model: WorkbookModel, name: string, ref: string, oldName?: string): string | null {
  const err = validDefinedName(name);
  if (err) return err;
  const k = name.trim().toLowerCase();
  if (oldName && oldName.toLowerCase() !== k && model.names?.[k]) return "Tên đã tồn tại.";
  if (!oldName && model.names?.[k]) return "Tên đã tồn tại.";
  const refT = ref.trim().replace(/^=/, "");
  if (!formulaRefs(refT, model.sheets[0]?.name ?? "").length || !/!/.test(refT)) return "Tham chiếu phải có dạng Sheet!$A$1:$B$5.";
  model.names ??= {};
  model.nameDisplay ??= {};
  if (oldName && oldName.toLowerCase() !== k) {
    delete model.names[oldName.toLowerCase()];
    delete model.nameDisplay[oldName.toLowerCase()];
  }
  model.names[k] = refT;
  model.nameDisplay[k] = name.trim();
  model.namesChanged = true;
  return null;
}

export function deleteDefinedName(model: WorkbookModel, name: string) {
  const k = name.toLowerCase();
  if (model.names?.[k] === undefined) return;
  delete model.names[k];
  if (model.nameDisplay) delete model.nameDisplay[k];
  model.namesChanged = true;
}

/* ---------- Viền & định dạng dạng bảng ---------- */

export type BorderMode = "all" | "outer" | "none" | "bottom" | "bottomThick" | "thickOuter";

function withBorder(cell: CellModel | undefined, b: CellBorder | undefined): CellModel {
  const base: CellModel = cell ? { ...cell, style: { ...(cell.style ?? {}) } } : { v: null, t: "s", style: {} };
  const has = b && Object.values(b).some(Boolean);
  base.style = { ...base.style, border: has ? b : undefined };
  return { ...base, styleChanged: true };
}

export function applyBorders(sheet: SheetModel, range: Range, mode: BorderMode): CellEdit[] {
  const edits: CellEdit[] = [];
  const area = (range.r2 - range.r1 + 1) * (range.c2 - range.c1 + 1);
  if (area > 50000) return edits;
  const line = (thick: boolean): BorderLine => (thick ? "medium" : "thin");
  for (let r = range.r1; r <= range.r2; r++)
    for (let c = range.c1; c <= range.c2; c++) {
      const k = key(r, c);
      const before = sheet.cells.get(k);
      const cur: CellBorder = { ...(before?.style?.border ?? {}) };
      let b: CellBorder | undefined;
      switch (mode) {
        case "none": b = undefined; break;
        case "all": b = { top: "thin", bottom: "thin", left: "thin", right: "thin" }; break;
        case "outer":
        case "thickOuter": {
          const t = mode === "thickOuter";
          b = { ...cur };
          if (r === range.r1) b.top = line(t);
          if (r === range.r2) b.bottom = line(t);
          if (c === range.c1) b.left = line(t);
          if (c === range.c2) b.right = line(t);
          break;
        }
        case "bottom": b = r === range.r2 ? { ...cur, bottom: "thin" } : cur; break;
        case "bottomThick": b = r === range.r2 ? { ...cur, bottom: "thick" } : cur; break;
      }
      if (JSON.stringify(b ?? {}) === JSON.stringify(before?.style?.border ?? {})) continue;
      edits.push({ k, before, after: withBorder(before, b) });
    }
  return edits;
}

export const TABLE_STYLES: Record<string, { head: string; band: string; text: string }> = {
  "Xanh dương": { head: "#1A64E8", band: "#E8F0FD", text: "#FFFFFF" },
  "Xanh lá": { head: "#1E7D45", band: "#E6F4EA", text: "#FFFFFF" },
  Cam: { head: "#E36C09", band: "#FDEBDD", text: "#FFFFFF" },
  Xám: { head: "#44546A", band: "#EEF1F5", text: "#FFFFFF" },
};

/** Tiêu đề đậm có màu, dòng xen kẽ, viền mảnh; trả về vùng để bật bộ lọc. */
export function formatAsTable(sheet: SheetModel, range: Range, styleName = "Xanh dương"): { edits: CellEdit[]; filterRange: Range } {
  const st = TABLE_STYLES[styleName] ?? TABLE_STYLES["Xanh dương"];
  const edits: CellEdit[] = [];
  for (let r = range.r1; r <= range.r2; r++)
    for (let c = range.c1; c <= range.c2; c++) {
      const k = key(r, c);
      const before = sheet.cells.get(k);
      const base: CellModel = before ? { ...before, style: { ...(before.style ?? {}) } } : { v: null, t: "s", style: {} };
      const border: CellBorder = { top: "thin", bottom: "thin", left: "thin", right: "thin" };
      if (r === range.r1) base.style = { ...base.style, bold: true, fill: st.head, color: st.text, border };
      else base.style = { ...base.style, fill: (r - range.r1) % 2 === 0 ? st.band : undefined, border };
      edits.push({ k, before, after: { ...base, styleChanged: true } });
    }
  return { edits, filterRange: range };
}

export function parseRangeLoose(s: string): Range | null {
  return parseRangeA1(s.replace(/\$/g, "").replace(/^.*!/, ""));
}
