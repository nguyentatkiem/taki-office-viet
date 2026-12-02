import { offsetFormula, renameSheetInFormula, shiftFormula, shiftSpan } from "./formula";
import { cloneChart, newChartId, parseSourceRef, transformChartXmlRefs } from "./charts";
import { clonePivot, transformPivotLocation, transformPivotSource, type PivotModel } from "./pivot";
import { cloneCell, key, parseKey, parseRangeA1, quoteSheet, rangeA1, type CellModel, type Range, type SheetModel, type WorkbookModel } from "./model";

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
  const pv = pivotInRange(sheet, range);
  if (pv) throw new Error(`pivotInRange:${pv.name}`);
  const r1 = range.r1 + (hasHeader ? 1 : 0);
  const rows: { cells: (CellModel | undefined)[]; keyCell: CellModel | undefined; from: number }[] = [];
  for (let r = r1; r <= range.r2; r++) {
    const cells: (CellModel | undefined)[] = [];
    for (let c = range.c1; c <= range.c2; c++) cells.push(sheet.cells.get(key(r, c)));
    rows.push({ cells, keyCell: sheet.cells.get(key(r, byCol)), from: r });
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
    const dr = r1 + i - row.from;
    row.cells.forEach((cell, j) => {
      const k = key(r1 + i, range.c1 + j);
      // Công thức đi theo hàng: tham chiếu tương đối dời theo số hàng đã di chuyển (như Excel).
      if (cell) sheet.cells.set(k, { ...cell, f: cell.f && dr ? offsetFormula(cell.f, dr, 0) : cell.f, styleChanged: true });
      else sheet.cells.delete(k);
    });
  });
}

function shiftAllFormulas(model: WorkbookModel, target: SheetModel, kind: "rows" | "cols", at: number, delta: number) {
  for (const s of model.sheets) {
    for (const cell of s.cells.values()) {
      if (cell.f) cell.f = shiftFormula(cell.f, { formulaSheet: s.name, targetSheet: target.name, kind, at, delta });
    }
    // Nguồn biểu đồ (ở mọi sheet) trỏ vào sheet bị chèn/xóa.
    for (const ch of s.charts ?? []) {
      const opts = { formulaSheet: s.name, targetSheet: target.name, kind, at, delta };
      if (ch.source) {
        const next = shiftFormula(ch.source, opts);
        if (next !== ch.source) {
          ch.source = next.includes("#REF!") ? "" : next;
          if (!ch.srcXml) ch.dirty = true;
        }
      }
      if (ch.srcXml) ch.srcXml = transformChartXmlRefs(ch.srcXml, (ref) => shiftFormula(ref, { ...opts, formulaSheet: "" }));
    }
  }
  // Nguồn PivotTable (ở mọi sheet) trỏ vào sheet bị chèn/xóa.
  for (const s of model.sheets)
    for (const p of s.pivots ?? []) {
      const opts = { formulaSheet: s.name, targetSheet: target.name, kind, at, delta };
      const ref0 = p.source ? parseSourceRef(p.source, s.name) : null;
      if (kind === "cols" && ref0 && ref0.sheet.toLowerCase() === target.name.toLowerCase()) remapPivotFields(p, ref0.range.c1, ref0.range.c2, at, delta);
      if (p.source) {
        const next = shiftFormula(p.source, opts);
        if (next !== p.source && !next.includes("#REF!")) {
          p.source = next;
          if (!p.src) p.dirty = true;
        }
      }
      if (p.src)
        p.src = {
          ...p.src,
          cacheXml: transformPivotSource(p.src.cacheXml, (sh, ref) => {
            const n = shiftFormula(`${quoteSheet(sh)}!${ref}`, { ...opts, formulaSheet: "" });
            const r = parseSourceRef(n, sh);
            return r && !n.includes("#REF!") ? { sheet: r.sheet, ref: rangeA1(r.range) } : { sheet: sh, ref };
          }),
        };
    }
  // Công thức trong định dạng có điều kiện / xác thực dữ liệu (ở mọi sheet).
  for (const s of model.sheets) mapRuleFormulas(s, (f) => shiftFormula(f, { formulaSheet: s.name, targetSheet: target.name, kind, at, delta }));
  // Tên định nghĩa luôn có tiền tố sheet → dời như tham chiếu tuyệt đối (ExcelJS cũng dời khi ghi).
  if (model.names) for (const [n, ref] of Object.entries(model.names)) model.names[n] = shiftFormula(ref, { formulaSheet: "", targetSheet: target.name, kind, at, delta });
}

/**
 * Chèn/xóa cột trong vùng nguồn PivotTable: đánh lại chỉ số trường (Hàng/Cột/Giá trị/Bộ lọc/nhóm ngày).
 * Trường nằm trong cột bị xóa thì bỏ và ghi `notice` để giao diện báo.
 */
function remapPivotFields(p: PivotModel, c1: number, c2: number, at: number, delta: number) {
  // Chèn ở/trước cột đầu: cả vùng dời, chỉ số giữ nguyên. Chèn/xóa sau cột cuối: không ảnh hưởng.
  if (delta > 0 && (at <= c1 || at > c2)) return;
  if (delta < 0 && (at > c2 || at - delta <= c1)) return;
  const dropped = new Set<number>();
  const n = -delta;
  // Cột mới của một cột cũ (null = bị xóa) và cột đầu mới của vùng nguồn.
  const newCol = (col: number): number | null => (delta > 0 ? (col >= at ? col + delta : col) : col < at ? col : col >= at + n ? col - n : null);
  const newC1 = delta > 0 ? c1 : c1 < at ? c1 : c1 >= at + n ? c1 - n : at;
  const map = (f: number): number | null => {
    const nc = newCol(c1 + f);
    if (nc === null) {
      dropped.add(f);
      return null;
    }
    return nc - newC1;
  };
  const keep = <T,>(list: T[], get: (x: T) => number, set: (x: T, f: number) => T) => list.flatMap((x) => {
    const n = map(get(x));
    return n === null ? [] : [set(x, n)];
  });
  p.rows = keep(p.rows, (f) => f, (_, f) => f);
  p.cols = keep(p.cols, (f) => f, (_, f) => f);
  // Trường tính toán tham chiếu theo tên → không đổi; trường gốc của "hiển thị dạng" đi theo cột.
  p.values = p.values.flatMap((v) => {
    let out = v;
    if (v.calc === undefined) {
      const n = map(v.field);
      if (n === null) return [];
      out = { ...out, field: n };
    }
    if (v.showAs?.baseField !== undefined) {
      const b = map(v.showAs.baseField);
      out = { ...out, showAs: b === null ? undefined : { ...v.showAs, baseField: b } };
    }
    return [out];
  });
  p.filters = keep(p.filters, (x) => x.field, (x, f) => ({ ...x, field: f }));
  if (p.dateGroups) {
    const dg: NonNullable<PivotModel["dateGroups"]> = {};
    for (const [f, g] of Object.entries(p.dateGroups)) {
      const n = map(Number(f));
      if (n !== null && g) dg[n] = g;
    }
    p.dateGroups = Object.keys(dg).length ? dg : undefined;
  }
  if (dropped.size) p.notice = `PivotTable “${p.name}”: ${dropped.size} trường nằm trong cột nguồn bị xóa đã được bỏ — hãy Sửa/Làm mới PivotTable.`;
}

/** Áp phép biến đổi lên công thức của quy tắc CF (gốc) và DV; chỉ thay mảng/đối tượng khi có đổi (không sửa ảnh chụp hoàn tác). */
function mapRuleFormulas(sheet: SheetModel, fn: (f: string) => string) {
  const mapList = <T,>(list: T[]): T[] | null => {
    let changed = false;
    const out = list.map((x) => {
      if (typeof x !== "string") return x;
      const eq = x.startsWith("=");
      const next = (eq ? "=" : "") + fn(eq ? x.slice(1) : x);
      if (next !== x) changed = true;
      return next as unknown as T;
    });
    return changed ? out : null;
  };
  if (sheet.condFormats?.length) {
    let changed = false;
    const next = sheet.condFormats.map((r) => {
      const raw = r.raw as { formulae?: unknown[] } | undefined;
      if (r.kind !== "raw" || !raw || !Array.isArray(raw.formulae)) return r;
      const fl = mapList(raw.formulae);
      if (!fl) return r;
      changed = true;
      return { ...r, raw: { ...raw, formulae: fl } };
    });
    if (changed) {
      sheet.condFormats = next;
      sheet.cfChanged = true;
    }
  }
  if (sheet.validations?.length) {
    let changed = false;
    const next = sheet.validations.map((r) => {
      const fl = mapList(r.formulae);
      if (!fl) return r;
      changed = true;
      return { ...r, formulae: fl };
    });
    if (changed) {
      sheet.validations = next;
      sheet.dvChanged = true;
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
  // Dời/co vùng gộp; vùng bị xóa hết hoặc chỉ còn một ô thì bỏ.
  sheet.merges = sheet.merges.flatMap((m) => {
    const r = parseRangeA1(m);
    if (!r) return [];
    const sp = kind === "rows" ? shiftSpan(r.r1, r.r2, at, delta) : shiftSpan(r.c1, r.c2, at, delta);
    if (!sp) return [];
    const nr = kind === "rows" ? { ...r, r1: sp[0], r2: sp[1] } : { ...r, c1: sp[0], c2: sp[1] };
    return nr.r1 === nr.r2 && nr.c1 === nr.c2 ? [] : [rangeA1(nr)];
  });
  // Neo biểu đồ, vùng định dạng có điều kiện / xác thực / bộ lọc đi theo hàng cột.
  const shiftIdx = (i: number) => (delta < 0 && i >= at && i < at - delta ? at : i >= at ? Math.max(at, i + delta) : i);
  for (const ch of sheet.charts ?? []) {
    const a = ch.anchor;
    const f = kind === "rows" ? { ...a.from, r: shiftIdx(a.from.r) } : { ...a.from, c: shiftIdx(a.from.c) };
    const t = kind === "rows" ? { ...a.to, r: Math.max(f.r + 1, shiftIdx(a.to.r)) } : { ...a.to, c: Math.max(f.c + 1, shiftIdx(a.to.c)) };
    if (f.r !== a.from.r || f.c !== a.from.c || t.r !== a.to.r || t.c !== a.to.c) {
      ch.anchor = { from: f, to: t };
      ch.moved = true;
    }
  }
  // PivotTable bị xóa trọn theo hàng/cột thì bỏ luôn định nghĩa.
  if (sheet.pivots?.length && delta < 0) {
    sheet.pivots = sheet.pivots.filter((p) => {
      const e = p.extent;
      if (!e) return true;
      const [a, b] = kind === "rows" ? [e.r1, e.r2] : [e.c1, e.c2];
      return !(at <= a && at - delta - 1 >= b);
    });
    if (!sheet.pivots.length) sheet.pivots = undefined;
  }
  for (const p of sheet.pivots ?? []) {
    const ar = kind === "rows" ? shiftIdx(p.anchor.r) : p.anchor.r;
    const ac = kind === "cols" ? shiftIdx(p.anchor.c) : p.anchor.c;
    if (p.extent) {
      const e = p.extent;
      const sp = kind === "rows" ? shiftSpan(e.r1, e.r2, at, delta) : shiftSpan(e.c1, e.c2, at, delta);
      p.extent = sp ? (kind === "rows" ? { ...e, r1: sp[0], r2: sp[1] } : { ...e, c1: sp[0], c2: sp[1] }) : undefined;
    }
    if (ar !== p.anchor.r || ac !== p.anchor.c) p.anchor = { r: ar, c: ac };
    if (p.src)
      p.src = {
        ...p.src,
        tableXml: transformPivotLocation(p.src.tableXml, (ref) => {
          const r = parseRangeA1(ref.replace(/\$/g, ""));
          if (!r) return ref;
          const sp = kind === "rows" ? shiftSpan(r.r1, r.r2, at, delta) : shiftSpan(r.c1, r.c2, at, delta);
          return sp ? rangeA1(kind === "rows" ? { ...r, r1: sp[0], r2: sp[1] } : { ...r, c1: sp[0], c2: sp[1] }) : ref;
        }),
      };
  }
  const shiftRef = (ref: string): string =>
    ref
      .split(/\s+/)
      .map((part) => {
        const r = parseRangeA1(part.replace(/\$/g, ""));
        if (!r) return part;
        const sp = kind === "rows" ? shiftSpan(r.r1, r.r2, at, delta) : shiftSpan(r.c1, r.c2, at, delta);
        if (!sp) return "";
        return rangeA1(kind === "rows" ? { ...r, r1: sp[0], r2: sp[1] } : { ...r, c1: sp[0], c2: sp[1] });
      })
      .filter(Boolean)
      .join(" ");
  if (sheet.condFormats?.length) {
    sheet.condFormats = sheet.condFormats.map((r) => ({ ...r, ref: shiftRef(r.ref) })).filter((r) => r.ref);
    sheet.cfChanged = true;
  }
  if (sheet.validations?.length) {
    sheet.validations = sheet.validations.map((r) => ({ ...r, ref: shiftRef(r.ref) })).filter((r) => r.ref);
    sheet.dvChanged = true;
  }
  if (sheet.autoFilter) {
    const next = shiftRef(sheet.autoFilter);
    if (next !== sheet.autoFilter) {
      sheet.autoFilter = next || undefined;
      sheet.autoFilterChanged = true;
    }
  }
  sheet.ops.push({ kind, at, delta });
}

/**
 * PivotTable bị chèn/xóa hàng/cột cắt ngang (như Excel: chỉ được chèn/xóa trước/sau, hoặc xóa trọn nó).
 * `span` = 0 khi chèn, số hàng/cột khi xóa.
 */
export function pivotCutBy(sheet: SheetModel, kind: "rows" | "cols", at: number, span: number): PivotModel | undefined {
  return (sheet.pivots ?? []).find((pv) => {
    const e = pv.extent;
    if (!e) return false;
    const [a, b] = kind === "rows" ? [e.r1, e.r2] : [e.c1, e.c2];
    return span ? at <= b && at + span - 1 >= a && !(at <= a && at + span - 1 >= b) : at > a && at <= b;
  });
}
/** PivotTable có ô nằm trong vùng (để chặn sắp xếp/ghi đè). */
export function pivotInRange(sheet: SheetModel, rg: Range): PivotModel | undefined {
  return (sheet.pivots ?? []).find((pv) => {
    const e = pv.extent;
    return !!e && e.r1 <= rg.r2 && e.r2 >= rg.r1 && e.c1 <= rg.c2 && e.c2 >= rg.c1;
  });
}
function assertNoPivotCut(sheet: SheetModel, kind: "rows" | "cols", at: number, span: number) {
  const pv = pivotCutBy(sheet, kind, at, span);
  if (pv) throw new Error(`pivotCut:${pv.name}`);
}

export function insertRows(model: WorkbookModel, sheet: SheetModel, at: number, count = 1) {
  assertNoPivotCut(sheet, "rows", at, 0);
  moveCells(sheet, "rows", at, count);
  shiftAllFormulas(model, sheet, "rows", at, count);
}
export function deleteRows(model: WorkbookModel, sheet: SheetModel, at: number, count = 1) {
  assertNoPivotCut(sheet, "rows", at, count);
  moveCells(sheet, "rows", at, -count);
  shiftAllFormulas(model, sheet, "rows", at, -count);
}
export function insertCols(model: WorkbookModel, sheet: SheetModel, at: number, count = 1) {
  assertNoPivotCut(sheet, "cols", at, 0);
  moveCells(sheet, "cols", at, count);
  shiftAllFormulas(model, sheet, "cols", at, count);
}
export function deleteCols(model: WorkbookModel, sheet: SheetModel, at: number, count = 1) {
  assertNoPivotCut(sheet, "cols", at, count);
  moveCells(sheet, "cols", at, -count);
  shiftAllFormulas(model, sheet, "cols", at, -count);
}

export function renameSheet(model: WorkbookModel, sheet: SheetModel, newName: string) {
  const old = sheet.name;
  for (const s of model.sheets) for (const cell of s.cells.values()) if (cell.f) cell.f = renameSheetInFormula(cell.f, old, newName);
  if (model.names) for (const [n, ref] of Object.entries(model.names)) model.names[n] = renameSheetInFormula(ref, old, newName);
  for (const s of model.sheets)
    for (const ch of s.charts ?? []) {
      if (ch.source) ch.source = renameSheetInFormula(ch.source, old, newName);
      if (ch.srcXml) ch.srcXml = transformChartXmlRefs(ch.srcXml, (ref) => renameSheetInFormula(ref, old, newName));
    }
  for (const s of model.sheets) mapRuleFormulas(s, (f) => renameSheetInFormula(f, old, newName));
  for (const s of model.sheets)
    for (const p of s.pivots ?? []) {
      if (p.source) p.source = renameSheetInFormula(p.source, old, newName);
      if (p.src) p.src = { ...p.src, cacheXml: transformPivotSource(p.src.cacheXml, (sh, ref) => ({ sheet: sh.toLowerCase() === old.toLowerCase() ? newName : sh, ref })) };
    }
  sheet.name = newName;
}

/** Ảnh chụp sâu workbook (dùng cho undo cấp cấu trúc). Không chép handle. */
export function snapshotSheet(sheet: SheetModel): SheetModel {
  const cells = new Map<string, CellModel>();
  for (const [k, v] of sheet.cells) cells.set(k, { ...v, style: v.style ? { ...v.style } : undefined });
  return {
    ...sheet,
    cells,
    colWidths: { ...sheet.colWidths },
    rowHeights: { ...sheet.rowHeights },
    frozen: { ...sheet.frozen },
    merges: [...sheet.merges],
    ops: [...sheet.ops],
    charts: sheet.charts?.map(cloneChart),
    condFormats: sheet.condFormats?.map((r) => ({ ...r, values: [...r.values], colors: r.colors ? [...r.colors] : undefined })),
    validations: sheet.validations?.map((r) => ({ ...r, formulae: [...r.formulae] })),
    filterCols: sheet.filterCols ? Object.fromEntries(Object.entries(sheet.filterCols).map(([k, v]) => [k, { ...v, values: v.values ? [...v.values] : null }])) : undefined,
    filterHidden: sheet.filterHidden ? [...sheet.filterHidden] : undefined,
    pivots: sheet.pivots?.map(clonePivot),
  };
}

/**
 * Nhân bản sheet: bản sao sâu ô, biểu đồ, định dạng có điều kiện, xác thực, bộ lọc — không chia sẻ mảng với sheet nguồn.
 * Biểu đồ trỏ vào sheet nguồn được trỏ lại sang sheet mới (như Excel khi sao chép trang tính).
 */
export function cloneSheet(s: SheetModel, name: string): SheetModel {
  const cells = new Map<string, CellModel>();
  for (const [k, v] of s.cells) cells.set(k, { ...cloneCell(v), styleChanged: true });
  const snap = snapshotSheet(s);
  const charts = snap.charts?.map((ch) => ({
    ...ch,
    id: newChartId(),
    source: ch.source ? renameSheetInFormula(ch.source, s.name, name) : ch.source,
    srcXml: ch.srcXml ? transformChartXmlRefs(ch.srcXml, (ref) => renameSheetInFormula(ref, s.name, name)) : undefined,
  }));
  return {
    ...snap,
    name,
    state: "visible",
    cells,
    sourceId: undefined,
    duplicateOf: s.sourceId,
    ops: [],
    sourceMerges: [],
    colWidthsChanged: true,
    charts,
    // PivotTable không được nhân bản cùng trang tính: ô kết quả giữ dạng giá trị tĩnh.
    pivots: undefined,
    cfChanged: !!snap.condFormats?.length,
    dvChanged: !!snap.validations?.length,
    autoFilterChanged: !!snap.autoFilter,
  };
}

/** Bản sao sâu workbook để tuần tự hóa mà không làm thay đổi model đang sửa (lịch sử hoàn tác giữ nguyên hiệu lực). */
export function cloneWorkbook(wb: WorkbookModel): WorkbookModel {
  return { ...wb, sheets: wb.sheets.map(snapshotSheet), names: wb.names ? { ...wb.names } : undefined, nameDisplay: wb.nameDisplay ? { ...wb.nameDisplay } : undefined, namesLoaded: wb.namesLoaded ? [...wb.namesLoaded] : undefined };
}
