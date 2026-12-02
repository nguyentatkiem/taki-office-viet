import { renameSheetInFormula, shiftFormula } from "./formula";
import { key, parseKey, type CellModel, type Range, type SheetModel, type WorkbookModel } from "./model";

/** So sánh kiểu Excel: số < chuỗi < logic; ô trống luôn cuối. Chuỗi so theo vi. */
const collator = new Intl.Collator("vi", { sensitivity: "base", numeric: true });
export function compareValues(a: CellModel | undefined, b: CellModel | undefined): number {
  const va = a?.v ?? null;
  const vb = b?.v ?? null;
  if (va === null || va === "") return vb === null || vb === "" ? 0 : 1;
  if (vb === null || vb === "") return -1;
  const rank = (v: unknown) => (typeof v === "number" || v instanceof Date ? 0 : typeof v === "string" ? 1 : 2);
  const ra = rank(va), rb = rank(vb);
  if (ra !== rb) return ra - rb;
  if (ra === 0) return Number(va instanceof Date ? va.getTime() : va) - Number(vb instanceof Date ? vb.getTime() : vb);
  if (ra === 1) return collator.compare(String(va), String(vb));
  return Number(va) - Number(vb);
}

/**
 * Sắp xếp cả hàng trong vùng theo một cột (ổn định). Không đụng ô ngoài vùng.
 * Trả về bản chụp ô trước khi sắp (để hoàn tác).
 */
export function sortRange(sheet: SheetModel, range: Range, byCol: number, dir: "asc" | "desc", hasHeader: boolean): void {
  const r1 = range.r1 + (hasHeader ? 1 : 0);
  const rows: { cells: (CellModel | undefined)[]; keyCell: CellModel | undefined }[] = [];
  for (let r = r1; r <= range.r2; r++) {
    const cells: (CellModel | undefined)[] = [];
    for (let c = range.c1; c <= range.c2; c++) cells.push(sheet.cells.get(key(r, c)));
    rows.push({ cells, keyCell: sheet.cells.get(key(r, byCol)) });
  }
  const sorted = rows
    .map((x, i) => ({ x, i }))
    .sort((p, q) => {
      const cmp = compareValues(p.x.keyCell, q.x.keyCell);
      const blankP = p.x.keyCell?.v === null || p.x.keyCell?.v === undefined || p.x.keyCell?.v === "";
      const blankQ = q.x.keyCell?.v === null || q.x.keyCell?.v === undefined || q.x.keyCell?.v === "";
      if (blankP || blankQ) return cmp || p.i - q.i;
      return (dir === "asc" ? cmp : -cmp) || p.i - q.i;
    })
    .map((p) => p.x);
  sorted.forEach((row, i) => {
    row.cells.forEach((cell, j) => {
      const k = key(r1 + i, range.c1 + j);
      if (cell) sheet.cells.set(k, { ...cell, styleChanged: true });
      else sheet.cells.delete(k);
    });
  });
}

function shiftAllFormulas(model: WorkbookModel, target: SheetModel, kind: "rows" | "cols", at: number, delta: number) {
  for (const s of model.sheets) {
    for (const cell of s.cells.values()) {
      if (cell.f) cell.f = shiftFormula(cell.f, { formulaSheet: s.name, targetSheet: target.name, kind, at, delta });
    }
  }
}

function moveCells(sheet: SheetModel, kind: "rows" | "cols", at: number, delta: number) {
  const next = new Map<string, CellModel>();
  for (const [k, cell] of sheet.cells) {
    const [r, c] = parseKey(k);
    const idx = kind === "rows" ? r : c;
    if (delta < 0 && idx >= at && idx < at - delta) continue;
    const ni = idx >= at ? idx + delta : idx;
    next.set(kind === "rows" ? key(ni, c) : key(r, ni), cell);
  }
  sheet.cells = next;
  const shiftMap = (m: Record<number, number>) => {
    const out: Record<number, number> = {};
    for (const [i, v] of Object.entries(m)) {
      const n = Number(i);
      if (delta < 0 && n >= at && n < at - delta) continue;
      out[n >= at ? n + delta : n] = v;
    }
    return out;
  };
  if (kind === "rows") {
    sheet.rowHeights = shiftMap(sheet.rowHeights);
    sheet.rowCount = Math.max(1, sheet.rowCount + delta);
  } else {
    sheet.colWidths = shiftMap(sheet.colWidths);
    sheet.colCount = Math.max(1, sheet.colCount + delta);
    sheet.colWidthsChanged = true;
  }
  sheet.ops.push({ kind, at, delta });
}

export function insertRows(model: WorkbookModel, sheet: SheetModel, at: number, count = 1) {
  moveCells(sheet, "rows", at, count);
  shiftAllFormulas(model, sheet, "rows", at, count);
}
export function deleteRows(model: WorkbookModel, sheet: SheetModel, at: number, count = 1) {
  moveCells(sheet, "rows", at, -count);
  shiftAllFormulas(model, sheet, "rows", at, -count);
}
export function insertCols(model: WorkbookModel, sheet: SheetModel, at: number, count = 1) {
  moveCells(sheet, "cols", at, count);
  shiftAllFormulas(model, sheet, "cols", at, count);
}
export function deleteCols(model: WorkbookModel, sheet: SheetModel, at: number, count = 1) {
  moveCells(sheet, "cols", at, -count);
  shiftAllFormulas(model, sheet, "cols", at, -count);
}

export function renameSheet(model: WorkbookModel, sheet: SheetModel, newName: string) {
  const old = sheet.name;
  for (const s of model.sheets) for (const cell of s.cells.values()) if (cell.f) cell.f = renameSheetInFormula(cell.f, old, newName);
  sheet.name = newName;
}

/** Ảnh chụp sâu workbook (dùng cho undo cấp cấu trúc). Không chép handle. */
export function snapshotSheet(sheet: SheetModel): SheetModel {
  const cells = new Map<string, CellModel>();
  for (const [k, v] of sheet.cells) cells.set(k, { ...v, style: v.style ? { ...v.style } : undefined });
  return { ...sheet, cells, colWidths: { ...sheet.colWidths }, rowHeights: { ...sheet.rowHeights }, frozen: { ...sheet.frozen }, merges: [...sheet.merges], ops: [...sheet.ops] };
}
