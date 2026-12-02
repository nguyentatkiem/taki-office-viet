import { builtinTableStyle, DEFAULT_TABLE_STYLE, isBuiltinTableStyle, resolveTableCell, type TableStyleDef } from "./tablestyles";
import type { Para, Run, TableCell, TableModel, TableRow } from "./model";

/**
 * Thao tác thuần trên mô hình bảng (PPT · sửa ô bảng). Bất biến:
 * - mỗi hàng có đúng `cols.length` ô;
 * - ô neo (anchor) mang `span`/`rowSpan`; ô bị che mang `merged: true`, không có span.
 * Các hàm trả bảng mới (không sửa bảng vào). Ô/hàng/cột gốc giữ `key` để khi lưu dùng lại XML gốc.
 */

export interface CellRange {
  r0: number;
  c0: number;
  r1: number;
  c1: number;
}

const clone = (t: TableModel): TableModel => JSON.parse(JSON.stringify(t));

export function normRange(r: CellRange): CellRange {
  return { r0: Math.min(r.r0, r.r1), c0: Math.min(r.c0, r.c1), r1: Math.max(r.r0, r.r1), c1: Math.max(r.c0, r.c1) };
}

/** Thuộc tính chữ của run đầu tiên (để ô mới/ô trống giữ cỡ/màu chữ). */
function firstRunProps(cell: TableCell | undefined): Omit<Run, "text"> {
  const r = cell?.paras.find((p) => p.runs.length)?.runs[0];
  if (!r) return {};
  const { text: _t, ...props } = r;
  return props;
}

export function emptyParas(like?: TableCell): Para[] {
  const align = like?.paras[0]?.align;
  return [{ ...(align ? { align } : {}), runs: [{ text: "", ...firstRunProps(like) }] }];
}

export function cellText(c: TableCell): string {
  return c.paras.map((p) => p.runs.map((r) => r.text).join("")).join("\n");
}

/** Lưới ô neo: anchorAt[r][c] = toạ độ ô neo che (r,c) (chính nó nếu là ô neo). */
export function coverage(t: TableModel): { r: number; c: number }[][] {
  const R = t.rows.length;
  const C = t.cols.length;
  const grid: ({ r: number; c: number } | null)[][] = Array.from({ length: R }, () => Array<{ r: number; c: number } | null>(C).fill(null));
  for (let r = 0; r < R; r++) {
    for (let c = 0; c < C; c++) {
      const cell = t.rows[r].cells[c];
      if (!cell || grid[r][c] || cell.merged) continue;
      const rs = Math.max(1, Math.min(cell.rowSpan ?? 1, R - r));
      const cs = Math.max(1, Math.min(cell.span ?? 1, C - c));
      for (let i = r; i < r + rs; i++) for (let j = c; j < c + cs; j++) if (!grid[i][j]) grid[i][j] = { r, c };
    }
  }
  // Ô "merged" mồ côi (không có ô neo nào che) tự thành ô neo.
  for (let r = 0; r < R; r++) for (let c = 0; c < C; c++) if (!grid[r][c]) grid[r][c] = { r, c };
  return grid as { r: number; c: number }[][];
}

const DEFAULT_COLORS: Record<string, string> = { dk1: "000000", lt1: "FFFFFF", dk2: "44546A", lt2: "E7E6E6", accent1: "4472C4", accent2: "ED7D31", accent3: "A5A5A5", accent4: "FFC000", accent5: "5B9BD5", accent6: "70AD47" };

/** Định nghĩa kiểu của bảng: từ tệp (styleInfo.def), danh mục dựng sẵn, hoặc Kiểu vừa 2 – Nhấn 1. */
export function tableStyleDef(st: NonNullable<TableModel["styleInfo"]>): TableStyleDef {
  return st.def ?? builtinTableStyle(st.styleId) ?? builtinTableStyle(DEFAULT_TABLE_STYLE)!;
}

/** Tính lại màu/chữ/viền hiển thị do kiểu bảng theo vị trí hàng/cột hiện tại (sau khi thêm/xóa hàng, đổi kiểu, đổi theme). Không đổi dữ liệu ghi. */
export function restyle(t: TableModel): void {
  const st = t.styleInfo;
  const R = t.rows.length;
  const C = t.cols.length;
  const def = st ? tableStyleDef(st) : undefined;
  const colors: Record<string, string> = st ? { ...DEFAULT_COLORS, ...(st.colors ?? {}), accent1: st.colors?.accent1 ?? st.accent } : {};
  t.rows.forEach((row, ri) => {
    row.cells.forEach((c, ci) => {
      delete c.styleFill;
      delete c.styleColor;
      delete c.styleBold;
      delete c.styleItalic;
      delete c.styleBorders;
      if (!st || !def) return;
      const rs = resolveTableCell(def, st, ri, ci, R, C, colors);
      if (rs.fill && c.fill !== null) c.styleFill = rs.fill;
      if (rs.color) c.styleColor = rs.color;
      if (rs.bold) c.styleBold = true;
      if (rs.italic) c.styleItalic = true;
      if (Object.keys(rs.borders).length) c.styleBorders = rs.borders;
    });
  });
}

/** Đổi kiểu bảng / cờ tùy chọn kiểu (hàng tiêu đề, hàng tổng, hàng xen kẽ, cột đầu/cuối, cột xen kẽ). */
export function setTableStyle(t0: TableModel, patch: Partial<Pick<NonNullable<TableModel["styleInfo"]>, "styleId" | "firstRow" | "bandRow" | "firstCol" | "lastRow" | "lastCol" | "bandCol" | "def">>, colors?: Record<string, string>): TableModel {
  const t = clone(t0);
  const prev = t.styleInfo ?? { firstRow: true, bandRow: true, accent: colors?.accent1 ?? "4472C4" };
  const next = { ...prev, ...patch };
  if (patch.styleId !== undefined && patch.def === undefined) {
    // Kiểu dựng sẵn: dùng định nghĩa trong danh mục.
    if (isBuiltinTableStyle(patch.styleId)) delete next.def;
  }
  if (colors) next.colors = { ...colors };
  t.styleInfo = next;
  restyle(t);
  return t;
}

/**
 * "Nướng" kiểu bảng vào ô: ghi nền/chữ đậm/màu chữ/viền đang hiển thị thành định dạng trực tiếp và bỏ tableStyleId.
 * Dùng khi dán bảng sang bản trình chiếu khác không có định nghĩa kiểu (kiểu tùy biến) để giữ nguyên diện mạo.
 */
export function bakeTableStyle(t0: TableModel): TableModel {
  const t = clone(t0);
  if (!t.styleInfo) return t;
  for (const row of t.rows) {
    for (const c of row.cells) {
      if (c.fill === undefined) c.fill = c.styleFill ?? null;
      if (c.styleBorders) {
        const b = { ...(c.borders ?? {}) };
        for (const k of ["l", "r", "t", "b"] as const) if (b[k] === undefined) b[k] = c.styleBorders[k] ?? null;
        c.borders = b;
      } else if (!c.borders) c.borders = { l: null, r: null, t: null, b: null };
      c.paras = c.paras.map((p) => ({
        ...p,
        runs: p.runs.map((r) => ({
          ...r,
          ...(r.color === undefined && c.styleColor ? { color: c.styleColor } : {}),
          ...(r.b === undefined && c.styleBold ? { b: true } : {}),
          ...(r.i === undefined && c.styleItalic ? { i: true } : {}),
        })),
      }));
      delete c.styleFill;
      delete c.styleColor;
      delete c.styleBold;
      delete c.styleItalic;
      delete c.styleBorders;
    }
  }
  delete t.styleInfo;
  return t;
}

/** Đưa bảng về bất biến: đủ ô mỗi hàng, span nằm trong bảng, cờ merged khớp vùng che. */
export function normalizeTable(t0: TableModel): TableModel {
  const t = clone(t0);
  const C = t.cols.length;
  for (const row of t.rows) {
    while (row.cells.length < C) row.cells.push({ paras: emptyParas(row.cells[row.cells.length - 1]) });
    if (row.cells.length > C) row.cells.length = C;
  }
  if (t.colKeys && t.colKeys.length !== C) t.colKeys = t.cols.map((_, i) => t.colKeys?.[i]);
  const grid = coverage(t);
  for (let r = 0; r < t.rows.length; r++) {
    for (let c = 0; c < C; c++) {
      const cell = t.rows[r].cells[c];
      const a = grid[r][c];
      if (a.r === r && a.c === c) {
        delete cell.merged;
        let cs = 1;
        while (c + cs < C && grid[r][c + cs].r === r && grid[r][c + cs].c === c) cs++;
        let rs = 1;
        while (r + rs < t.rows.length && grid[r + rs][c].r === r && grid[r + rs][c].c === c) rs++;
        if (cs > 1) cell.span = cs;
        else delete cell.span;
        if (rs > 1) cell.rowSpan = rs;
        else delete cell.rowSpan;
      } else {
        cell.merged = true;
        delete cell.span;
        delete cell.rowSpan;
      }
    }
  }
  restyle(t);
  return t;
}

/** Mở rộng vùng chọn để chứa trọn các ô gộp cắt qua biên (giống PowerPoint). */
export function expandRange(t: TableModel, range: CellRange): CellRange {
  let { r0, c0, r1, c1 } = normRange(range);
  const grid = coverage(t);
  let changed = true;
  while (changed) {
    changed = false;
    for (let r = r0; r <= r1; r++) {
      for (let c = c0; c <= c1; c++) {
        const a = grid[r][c];
        const cell = t.rows[a.r].cells[a.c];
        const er = a.r + (cell.rowSpan ?? 1) - 1;
        const ec = a.c + (cell.span ?? 1) - 1;
        if (a.r < r0 || a.c < c0 || er > r1 || ec > c1) {
          r0 = Math.min(r0, a.r);
          c0 = Math.min(c0, a.c);
          r1 = Math.max(r1, er);
          c1 = Math.max(c1, ec);
          changed = true;
        }
      }
    }
  }
  return { r0, c0, r1, c1 };
}

/** Ô neo chứa (r,c). */
export function anchorOf(t: TableModel, r: number, c: number): { r: number; c: number } {
  return coverage(t)[r]?.[c] ?? { r, c };
}

function newCellLike(ref: TableCell | undefined): TableCell {
  const n: TableCell = { paras: emptyParas(ref) };
  if (ref?.fill !== undefined) n.fill = ref.fill;
  if (ref?.styleFill) n.styleFill = ref.styleFill;
  if (ref?.styleColor) n.styleColor = ref.styleColor;
  if (ref?.styleBold) n.styleBold = ref.styleBold;
  if (ref?.anchor) n.anchor = ref.anchor;
  if (ref?.borders) n.borders = JSON.parse(JSON.stringify(ref.borders));
  return n;
}

/** Chèn một hàng trên/dưới hàng `at`. Hàng mới mang định dạng của hàng tham chiếu; ô gộp dọc cắt qua thì nới ra. */
export function insertRow(t0: TableModel, at: number, below: boolean): TableModel {
  const t = clone(t0);
  const grid = coverage(t);
  const ref = t.rows[at];
  const n = below ? at + 1 : at;
  const row: TableRow = { h: ref?.h ?? 370840, cells: [] };
  for (let c = 0; c < t.cols.length; c++) {
    // Ô gộp dọc chứa cả hàng n-1 và n (trước khi chèn) → hàng mới nằm trong vùng gộp.
    const above = n > 0 ? grid[n - 1][c] : null;
    const inside = above && n < t.rows.length && grid[n][c].r === above.r && grid[n][c].c === above.c;
    if (inside) row.cells.push({ paras: emptyParas(), merged: true });
    else {
      const g = grid[at]?.[c];
      row.cells.push(newCellLike(g ? t.rows[g.r].cells[g.c] : ref?.cells[c]));
    }
  }
  // nới rowSpan của các ô neo cắt qua
  const seen = new Set<string>();
  for (let c = 0; c < t.cols.length; c++) {
    const above = n > 0 ? grid[n - 1][c] : null;
    if (!above || n >= t.rows.length) continue;
    const below2 = grid[n][c];
    if (below2.r === above.r && below2.c === above.c && !seen.has(`${above.r},${above.c}`)) {
      seen.add(`${above.r},${above.c}`);
      const a = t.rows[above.r].cells[above.c];
      a.rowSpan = (a.rowSpan ?? 1) + 1;
    }
  }
  t.rows.splice(n, 0, row);
  return normalizeTable(t);
}

/** Chèn một cột trái/phải cột `at`. Độ rộng cột mới = cột tham chiếu; bảng rộng thêm. */
export function insertCol(t0: TableModel, at: number, right: boolean): TableModel {
  const t = clone(t0);
  const grid = coverage(t);
  const n = right ? at + 1 : at;
  const seen = new Set<string>();
  t.rows.forEach((row, r) => {
    const left = n > 0 ? grid[r][n - 1] : null;
    const inside = left && n < t.cols.length && grid[r][n].r === left.r && grid[r][n].c === left.c;
    if (inside && !seen.has(`${left.r},${left.c}`)) {
      seen.add(`${left.r},${left.c}`);
      const a = t.rows[left.r].cells[left.c];
      a.span = (a.span ?? 1) + 1;
    }
    const g = grid[r][at];
    row.cells.splice(n, 0, inside ? { paras: emptyParas(), merged: true } : newCellLike(t0.rows[g.r].cells[g.c]));
  });
  t.cols.splice(n, 0, t.cols[at] ?? 914400);
  if (t.colKeys) t.colKeys.splice(n, 0, undefined);
  return normalizeTable(t);
}

/** Xóa các hàng r0..r1. Ô neo bị xóa nhưng vùng gộp còn kéo xuống dưới → ô kế tiếp thành ô neo (giữ nội dung). */
export function deleteRows(t0: TableModel, r0: number, r1: number): TableModel {
  const t = clone(t0);
  [r0, r1] = [Math.min(r0, r1), Math.max(r0, r1)];
  if (r1 - r0 + 1 >= t.rows.length) return t;
  for (let r = r0; r <= r1; r++) {
    for (let c = 0; c < t.cols.length; c++) {
      const cell = t.rows[r].cells[c];
      if (cell.merged) continue;
      const end = r + (cell.rowSpan ?? 1) - 1;
      if (end > r1) {
        const heir = t.rows[r1 + 1].cells[c];
        // Ô kế thừa nhận cả khóa của ô neo → khi lưu dùng lại XML ô neo (giữ nguyên định dạng gốc).
        Object.assign(heir, { ...cell, key: cell.key, merged: undefined, rowSpan: end - r1 > 1 ? end - r1 : undefined });
        if (!heir.merged) delete heir.merged;
        if (!heir.rowSpan) delete heir.rowSpan;
      }
    }
  }
  // ô neo phía trên cắt qua vùng xóa: rút rowSpan
  for (let r = 0; r < r0; r++) {
    for (let c = 0; c < t.cols.length; c++) {
      const cell = t.rows[r].cells[c];
      if (cell.merged || !cell.rowSpan) continue;
      const end = r + cell.rowSpan - 1;
      if (end >= r0) {
        const cut = Math.min(end, r1) - r0 + 1;
        cell.rowSpan -= cut;
        if (cell.rowSpan <= 1) delete cell.rowSpan;
      }
    }
  }
  t.rows.splice(r0, r1 - r0 + 1);
  return normalizeTable(t);
}

/** Xóa các cột c0..c1 (bảng hẹp lại). */
export function deleteCols(t0: TableModel, c0: number, c1: number): TableModel {
  const t = clone(t0);
  [c0, c1] = [Math.min(c0, c1), Math.max(c0, c1)];
  if (c1 - c0 + 1 >= t.cols.length) return t;
  for (const row of t.rows) {
    for (let c = c0; c <= c1; c++) {
      const cell = row.cells[c];
      if (cell.merged) continue;
      const end = c + (cell.span ?? 1) - 1;
      if (end > c1) {
        const heir = row.cells[c1 + 1];
        Object.assign(heir, { ...cell, key: cell.key, merged: undefined, span: end - c1 > 1 ? end - c1 : undefined });
        if (!heir.merged) delete heir.merged;
        if (!heir.span) delete heir.span;
      }
    }
    for (let c = 0; c < c0; c++) {
      const cell = row.cells[c];
      if (cell.merged || !cell.span) continue;
      const end = c + cell.span - 1;
      if (end >= c0) {
        cell.span -= Math.min(end, c1) - c0 + 1;
        if (cell.span <= 1) delete cell.span;
      }
    }
    row.cells.splice(c0, c1 - c0 + 1);
  }
  t.cols.splice(c0, c1 - c0 + 1);
  if (t.colKeys) t.colKeys.splice(c0, c1 - c0 + 1);
  return normalizeTable(t);
}

/** Gộp vùng ô (mở rộng để chứa trọn ô gộp cắt qua). Nội dung các ô có chữ nối vào ô neo theo thứ tự đọc. */
export function mergeCells(t0: TableModel, range: CellRange): TableModel {
  const t = clone(t0);
  const g = expandRange(t, range);
  if (g.r0 === g.r1 && g.c0 === g.c1) return t;
  const anchor = t.rows[g.r0].cells[g.c0];
  const extra: Para[] = [];
  for (let r = g.r0; r <= g.r1; r++) {
    for (let c = g.c0; c <= g.c1; c++) {
      if (r === g.r0 && c === g.c0) continue;
      const cell = t.rows[r].cells[c];
      const wasCovered = !!cell.merged;
      if (!wasCovered && cellText(cell).trim()) {
        extra.push(...cell.paras);
        cell.paras = emptyParas(cell);
      }
      // Ô vốn đã bị che: giữ nguyên chữ ẩn của nó (như PowerPoint) — tách ô lại sẽ hiện ra.
      cell.merged = true;
      delete cell.span;
      delete cell.rowSpan;
    }
  }
  if (extra.length) anchor.paras = cellText(anchor).trim() ? [...anchor.paras, ...extra] : extra;
  anchor.span = g.c1 - g.c0 + 1 > 1 ? g.c1 - g.c0 + 1 : undefined;
  anchor.rowSpan = g.r1 - g.r0 + 1 > 1 ? g.r1 - g.r0 + 1 : undefined;
  if (!anchor.span) delete anchor.span;
  if (!anchor.rowSpan) delete anchor.rowSpan;
  return normalizeTable(t);
}

/** Tách ô gộp chứa (r,c) thành các ô riêng (ô mới trống, mang định dạng của ô neo). */
export function splitCell(t0: TableModel, r: number, c: number): TableModel {
  const t = clone(t0);
  const a = anchorOf(t, r, c);
  const anchor = t.rows[a.r].cells[a.c];
  const rs = anchor.rowSpan ?? 1;
  const cs = anchor.span ?? 1;
  if (rs === 1 && cs === 1) return t;
  for (let i = a.r; i < a.r + rs; i++) {
    for (let j = a.c; j < a.c + cs; j++) {
      if (i === a.r && j === a.c) continue;
      const cell = t.rows[i].cells[j];
      const fresh = newCellLike(anchor);
      // Chữ ẩn trong ô bị che (tệp từ phần mềm khác) hiện lại khi tách, không bị xóa.
      const hidden = cellText(cell).trim() ? cell.paras : null;
      Object.assign(cell, { ...fresh, key: cell.key });
      if (hidden) cell.paras = hidden;
      delete cell.merged;
    }
  }
  delete anchor.span;
  delete anchor.rowSpan;
  return normalizeTable(t);
}

/** Áp `fn` cho mọi ô neo trong vùng. */
export function mapCells(t0: TableModel, range: CellRange, fn: (c: TableCell) => TableCell): TableModel {
  const t = clone(t0);
  const g = normRange(range);
  for (let r = g.r0; r <= g.r1; r++) {
    for (let c = g.c0; c <= g.c1; c++) {
      const cell = t.rows[r]?.cells[c];
      if (!cell || cell.merged) continue;
      t.rows[r].cells[c] = fn(cell);
    }
  }
  return t;
}

/** Đặt độ rộng một cột (EMU), giữ tổng không đổi bằng cách bù vào cột kế (khi kéo đường chia). */
export function resizeColumn(t0: TableModel, ci: number, w: number, keepTotal = true): TableModel {
  const t = clone(t0);
  const min = 91440; // 0,1 inch
  if (keepTotal && ci + 1 < t.cols.length) {
    const pair = t.cols[ci] + t.cols[ci + 1];
    const nw = Math.max(min, Math.min(pair - min, Math.round(w)));
    t.cols[ci] = nw;
    t.cols[ci + 1] = pair - nw;
  } else t.cols[ci] = Math.max(min, Math.round(w));
  return t;
}

export function resizeRow(t0: TableModel, ri: number, h: number): TableModel {
  const t = clone(t0);
  t.rows[ri].h = Math.max(91440, Math.round(h));
  return t;
}

export function tableSize(t: TableModel): { w: number; h: number } {
  return { w: t.cols.reduce((a, b) => a + b, 0), h: t.rows.reduce((a, r) => a + r.h, 0) };
}

/** Co giãn cột/hàng theo khung mới (khi kéo đổi kích thước cả bảng hoặc đổi cỡ slide). */
export function scaleTable(t0: TableModel, fx: number, fy: number): TableModel {
  if (fx === 1 && fy === 1) return t0;
  const t = clone(t0);
  t.cols = t.cols.map((w) => Math.max(1, Math.round(w * fx)));
  for (const r of t.rows) r.h = Math.max(1, Math.round(r.h * fy));
  return t;
}

/** Bảng mới theo kiểu mặc định của PowerPoint (Kiểu vừa 2 – Nhấn 1, có hàng tiêu đề và hàng xen kẽ); ghi tableStyleId khi lưu. */
export function newTable(rows: number, cols: number, w: number, h: number, theme: string | Record<string, string> = "4472C4"): TableModel {
  const R = Math.max(1, Math.min(50, Math.round(rows)));
  const C = Math.max(1, Math.min(30, Math.round(cols)));
  const cw = Math.round(w / C);
  const rh = Math.max(91440, Math.round(h / R));
  const colors = typeof theme === "string" ? { ...DEFAULT_COLORS, accent1: theme } : { ...DEFAULT_COLORS, ...theme };
  const t: TableModel = {
    cols: Array.from({ length: C }, () => cw),
    rows: Array.from({ length: R }, () => ({
      h: rh,
      cells: Array.from({ length: C }, (): TableCell => ({ paras: [{ runs: [{ text: "", sz: 18 }] }] })),
    })),
    styleInfo: { firstRow: true, bandRow: true, accent: colors.accent1, styleId: DEFAULT_TABLE_STYLE, colors },
  };
  restyle(t);
  return t;
}
