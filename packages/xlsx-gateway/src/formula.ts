import FormulaParser, { DepParser, FormulaError, type ParamObj } from "fast-formula-parser";
import { parseDate, parseNumber } from "@taki/vn-tools";
import { dateToSerial } from "./format";
import { colIndex, colName, key, typeOf, type CellModel, type CellValue, type SheetModel, type WorkbookModel } from "./model";

const FE = (FormulaParser as unknown as { FormulaError: typeof FormulaError }).FormulaError ?? FormulaError;

/* ---------- Hàm bổ sung mà thư viện chưa có ---------- */

function flat(p: ParamObj | undefined): unknown[] {
  if (!p) return [];
  const v = p.value;
  if (Array.isArray(v)) return (v as unknown[][]).flat();
  return [v];
}
function grid(p: ParamObj): unknown[][] {
  const v = p.value;
  if (Array.isArray(v)) return v as unknown[][];
  return [[v]];
}
const isErr = (v: unknown): v is FormulaError => v instanceof FE || v instanceof Error;

function nums(args: ParamObj[]): number[] {
  const out: number[] = [];
  for (const a of args) {
    const vals = flat(a);
    for (const v of vals) {
      if (isErr(v)) throw v;
      if (typeof v === "number") out.push(v);
      else if (!a.isRangeRef && !a.isCellRef && !a.isArray) {
        if (typeof v === "boolean") out.push(v ? 1 : 0);
        else if (typeof v === "string" && v.trim() !== "" && !isNaN(Number(v))) out.push(Number(v));
        else if (typeof v === "string") throw FE.VALUE;
      }
    }
  }
  return out;
}

type Matcher = (v: unknown) => boolean;
/** Điều kiện kiểu Excel: ">1", "<>x", "=abc", "ab*", số, chuỗi. */
export function criteria(c: unknown): Matcher {
  if (typeof c === "number") return (v) => v === c || (typeof v === "string" && v.trim() !== "" && Number(v) === c);
  if (typeof c === "boolean") return (v) => v === c;
  const s = String(c ?? "");
  const m = /^(<=|>=|<>|<|>|=)?(.*)$/s.exec(s)!;
  const op = m[1] ?? "=";
  const rhsRaw = m[2];
  const rhsNum = rhsRaw.trim() !== "" && !isNaN(Number(rhsRaw)) ? Number(rhsRaw) : null;
  if (rhsNum !== null) {
    return (v) => {
      if (typeof v !== "number") return op === "<>" ? true : false;
      switch (op) {
        case "=": return v === rhsNum;
        case "<>": return v !== rhsNum;
        case "<": return v < rhsNum;
        case ">": return v > rhsNum;
        case "<=": return v <= rhsNum;
        default: return v >= rhsNum;
      }
    };
  }
  const lower = rhsRaw.toLowerCase();
  if ((op === "=" || op === "<>") && /[*?]/.test(rhsRaw)) {
    const re = new RegExp("^" + lower.replace(/[.+^${}()|[\]\\]/g, "\\$&").replace(/\*/g, ".*").replace(/\?/g, ".") + "$", "s");
    return (v) => (op === "=") === re.test(String(v ?? "").toLowerCase());
  }
  return (v) => {
    const sv = v === null || v === undefined ? "" : String(v).toLowerCase();
    switch (op) {
      case "=": return rhsRaw === "" ? v === null || v === undefined || v === "" : sv === lower;
      case "<>": return rhsRaw === "" ? !(v === null || v === undefined || v === "") : sv !== lower;
      case "<": return sv < lower;
      case ">": return sv > lower;
      case "<=": return sv <= lower;
      default: return sv >= lower;
    }
  };
}

function ifsMask(pairs: ParamObj[]): boolean[][] | null {
  if (pairs.length % 2 !== 0) throw FE.VALUE;
  let mask: boolean[][] | null = null;
  for (let i = 0; i < pairs.length; i += 2) {
    const g = grid(pairs[i]);
    const m = criteria(flat(pairs[i + 1])[0]);
    if (mask && (mask.length !== g.length || mask[0]?.length !== g[0]?.length)) throw FE.VALUE;
    const cur: boolean[][] = g.map((row) => row.map((v) => m(v)));
    mask = mask ? mask.map((row, r) => row.map((b, c) => b && cur[r][c])) : cur;
  }
  return mask;
}

function lookupMatch(lookup: unknown, arr: unknown[], type: number): number {
  const lv = typeof lookup === "string" ? lookup.toLowerCase() : lookup;
  const norm = (v: unknown) => (typeof v === "string" ? v.toLowerCase() : v);
  if (type === 0) {
    const m = typeof lookup === "string" && /[*?]/.test(lookup) ? criteria(lookup) : null;
    const i = arr.findIndex((v) => (m ? m(v) : norm(v) === lv));
    if (i < 0) throw FE.NA;
    return i;
  }
  let best = -1;
  for (let i = 0; i < arr.length; i++) {
    const v = norm(arr[i]);
    if (v === null || v === undefined) continue;
    if (type === 1 ? (v as number) <= (lv as number) : (v as number) >= (lv as number)) best = i;
    else if (type === 1) break;
  }
  if (best < 0) throw FE.NA;
  return best;
}

export const EXTRA_FUNCTIONS: Record<string, (...a: ParamObj[]) => unknown> = {
  MAX: (...a) => {
    const n = nums(a);
    return n.length ? Math.max(...n) : 0;
  },
  MIN: (...a) => {
    const n = nums(a);
    return n.length ? Math.min(...n) : 0;
  },
  MEDIAN: (...a) => {
    const n = nums(a).sort((x, y) => x - y);
    if (!n.length) throw FE.NUM;
    const m = Math.floor(n.length / 2);
    return n.length % 2 ? n[m] : (n[m - 1] + n[m]) / 2;
  },
  COUNTA: (...a) => a.reduce((s, p) => s + flat(p).filter((v) => v !== null && v !== undefined && v !== "").length, 0),
  COUNTBLANK: (p) => flat(p).filter((v) => v === null || v === undefined || v === "").length,
  SUMIFS: (sumRange, ...pairs) => {
    const mask = ifsMask(pairs);
    const g = grid(sumRange);
    let s = 0;
    g.forEach((row, r) => row.forEach((v, c) => {
      if (mask?.[r]?.[c] && typeof v === "number") s += v;
    }));
    return s;
  },
  COUNTIFS: (...pairs) => {
    const mask = ifsMask(pairs);
    return (mask ?? []).flat().filter(Boolean).length;
  },
  AVERAGEIFS: (avgRange, ...pairs) => {
    const mask = ifsMask(pairs);
    const g = grid(avgRange);
    let s = 0;
    let n = 0;
    g.forEach((row, r) => row.forEach((v, c) => {
      if (mask?.[r]?.[c] && typeof v === "number") {
        s += v;
        n++;
      }
    }));
    if (!n) throw FE.DIV0;
    return s / n;
  },
  MATCH: (lookup, arr, type) => {
    const t = type ? Number(flat(type)[0] ?? 1) : 1;
    return lookupMatch(flat(lookup)[0], flat(arr), t) + 1;
  },
  XLOOKUP: (lookup, look, ret, notFound) => {
    const lk = flat(look);
    try {
      const i = lookupMatch(flat(lookup)[0], lk, 0);
      const g = grid(ret);
      return g.length === 1 ? g[0][i] : g[i]?.[0];
    } catch (e) {
      if (notFound) return flat(notFound)[0];
      throw e;
    }
  },
  TEXTJOIN: (delim, ignoreEmpty, ...a) => {
    const d = String(flat(delim)[0] ?? "");
    const ig = !!flat(ignoreEmpty)[0];
    return a.flatMap(flat).filter((v) => !(ig && (v === null || v === ""))).map((v) => (v === null ? "" : String(v))).join(d);
  },
};

/* ---------- Tính lại ---------- */

export interface RecalcResult {
  /** Số ô công thức đã tính. */
  evaluated: number;
  /** Ô có vòng tham chiếu (Sheet!A1). */
  cycles: string[];
  stale: number;
}

function toParserValue(c: CellModel | undefined): unknown {
  if (!c) return null;
  const v = c.v;
  if (c.t === "e" && typeof v === "string") return errorFromString(v);
  if (v instanceof Date) return dateToSerial(v);
  return v;
}

function errorFromString(s: string): FormulaError {
  switch (s) {
    case "#DIV/0!": return FE.DIV0;
    case "#N/A": return FE.NA;
    case "#NAME?": return FE.NAME;
    case "#NULL!": return FE.NULL;
    case "#NUM!": return FE.NUM;
    case "#VALUE!": return FE.VALUE;
    default: return FE.REF;
  }
}

function sheetByName(model: WorkbookModel, name: string | undefined, fallback: SheetModel): SheetModel | null {
  if (!name) return fallback;
  const n = name.toLowerCase();
  return model.sheets.find((s) => s.name.toLowerCase() === n) ?? null;
}

/**
 * Tính lại toàn bộ công thức: lập đồ thị phụ thuộc (DepParser) → sắp xếp topo → tính tuần tự
 * (không đệ quy, an toàn với chuỗi phụ thuộc dài). Ô trong vòng tham chiếu → #REF! và báo `cycles`.
 * Hàm chưa hỗ trợ: nếu ô có cache từ tệp → giữ cache, gắn stale; ngược lại #NAME?.
 */
export function recalc(model: WorkbookModel): RecalcResult {
  interface Node { sheet: SheetModel; r: number; c: number; cell: CellModel; deps: number[]; out: number[]; indeg: number }
  const nodes: Node[] = [];
  const index = new Map<SheetModel, Map<string, number>>();
  for (const sheet of model.sheets) {
    const m = new Map<string, number>();
    index.set(sheet, m);
    for (const [k, cell] of sheet.cells) {
      if (!cell.f) continue;
      const [r, c] = k.split(",").map(Number);
      m.set(k, nodes.length);
      nodes.push({ sheet, r, c, cell, deps: [], out: [], indeg: 0 });
    }
  }
  const byName = (name: string | undefined, fallback: SheetModel) => sheetByName(model, name, fallback);
  const dep = new DepParser({ onVariable: () => null });
  const parseFailed = new Set<number>();
  nodes.forEach((n, i) => {
    let refs: Array<{ sheet?: string; row?: number; col?: number; from?: { row: number; col: number }; to?: { row: number; col: number } }> = [];
    try {
      refs = dep.parse(n.cell.f!, { row: n.r + 1, col: n.c + 1, sheet: n.sheet.name }) as typeof refs;
    } catch {
      parseFailed.add(i);
      return;
    }
    const seen = new Set<number>();
    for (const ref of refs) {
      const s = byName(ref.sheet, n.sheet);
      if (!s) continue;
      const m = index.get(s)!;
      if (ref.from && ref.to) {
        const { from, to } = ref;
        if (m.size === 0) continue;
        const area = (to.row - from.row + 1) * (to.col - from.col + 1);
        if (area <= m.size) {
          for (let r = from.row; r <= Math.min(to.row, s.rowCount); r++)
            for (let c = from.col; c <= Math.min(to.col, s.colCount); c++) {
              const j = m.get(key(r - 1, c - 1));
              if (j !== undefined) seen.add(j);
            }
        } else {
          for (const [k, j] of m) {
            const [r, c] = k.split(",").map(Number);
            if (r + 1 >= from.row && r + 1 <= to.row && c + 1 >= from.col && c + 1 <= to.col) seen.add(j);
          }
        }
      } else if (ref.row && ref.col) {
        const j = m.get(key(ref.row - 1, ref.col - 1));
        if (j !== undefined) seen.add(j);
      }
    }
    n.deps = [...seen];
  });
  nodes.forEach((n, i) => {
    for (const d of n.deps) {
      nodes[d].out.push(i);
      n.indeg++;
    }
  });
  const order: number[] = [];
  const queue: number[] = [];
  nodes.forEach((n, i) => n.indeg === 0 && queue.push(i));
  while (queue.length) {
    const i = queue.pop()!;
    order.push(i);
    for (const o of nodes[i].out) if (--nodes[o].indeg === 0) queue.push(o);
  }
  const cycles: string[] = [];
  const done = new Set(order);
  nodes.forEach((n, i) => {
    if (!done.has(i)) {
      cycles.push(`${n.sheet.name}!${colName(n.c)}${n.r + 1}`);
      n.cell.v = "#REF!";
      n.cell.t = "e";
      n.cell.stale = false;
    }
  });

  const cellValue = (s: SheetModel, r: number, c: number) => toParserValue(s.cells.get(key(r, c)));
  let current: SheetModel = model.sheets[0];
  const parser = new FormulaParser({
    functions: EXTRA_FUNCTIONS,
    onCell: (ref) => {
      const s = byName(ref.sheet, current);
      if (!s) throw FE.REF;
      return cellValue(s, ref.row - 1, ref.col - 1);
    },
    onRange: (ref) => {
      const s = byName(ref.sheet, current);
      if (!s) throw FE.REF;
      const r2 = Math.min(ref.to.row, Math.max(s.rowCount, 1));
      const c2 = Math.min(ref.to.col, Math.max(s.colCount, 1));
      const out: unknown[][] = [];
      for (let r = ref.from.row; r <= r2; r++) {
        const row: unknown[] = [];
        for (let c = ref.from.col; c <= c2; c++) row.push(cellValue(s, r - 1, c - 1));
        out.push(row);
      }
      return out.length ? out : [[null]];
    },
  });

  let stale = 0;
  for (const i of order) {
    const n = nodes[i];
    const cell = n.cell;
    current = n.sheet;
    if (parseFailed.has(i)) {
      cell.v = "#NAME?";
      cell.t = "e";
      continue;
    }
    try {
      const res = parser.parse(cell.f!, { row: n.r + 1, col: n.c + 1, sheet: n.sheet.name });
      setResult(cell, res);
      cell.stale = false;
    } catch (e) {
      const msg = (e as Error)?.message ?? "";
      if (/not implemented/i.test(msg) && cell.cached !== undefined && cell.cached !== null) {
        cell.v = cell.cached;
        cell.t = typeOf(cell.cached);
        cell.stale = true;
        stale++;
      } else if (/not implemented/i.test(msg)) {
        cell.v = "#NAME?";
        cell.t = "e";
        cell.stale = false;
      } else if ((e as FormulaError)?.error && String((e as FormulaError).error).startsWith("#") && (e as FormulaError).error !== "#ERROR!") {
        cell.v = (e as FormulaError).error;
        cell.t = "e";
        cell.stale = false;
      } else {
        cell.v = "#VALUE!";
        cell.t = "e";
        cell.stale = false;
      }
    }
  }
  return { evaluated: order.length, cycles, stale };

  function setResult(cell: CellModel, res: unknown) {
    let v: unknown = res;
    if (Array.isArray(v)) v = (v as unknown[][])[0]?.[0] ?? null;
    if (v instanceof FE || (v && typeof v === "object" && "error" in (v as object))) {
      cell.v = (v as FormulaError).error;
      cell.t = "e";
      return;
    }
    if (v === undefined || v === null) v = 0;
    if (typeof v === "number" && !Number.isFinite(v)) {
      cell.v = "#NUM!";
      cell.t = "e";
      return;
    }
    cell.v = v as CellValue;
    cell.t = typeOf(cell.v);
  }
}

/* ---------- Nhập liệu ---------- */

/** Chuyển chuỗi người dùng gõ sang ô (vi-VN): =công thức, số 1.234,5, ngày dd/mm/yyyy, TRUE/FALSE, mã 0 đầu giữ chuỗi. */
export function parseInput(text: string, prev?: CellModel): CellModel | null {
  const keep = { numFmt: prev?.numFmt, style: prev?.style, styleChanged: prev?.styleChanged };
  if (text === "") return prev?.style || prev?.numFmt ? { ...keep, v: null, t: "s" } : null;
  if (prev?.numFmt === "@") return { ...keep, v: text, t: "s" };
  if (text.startsWith("=") && text.length > 1) return { ...keep, v: null, t: "n", f: text.slice(1) };
  if (text.startsWith("'")) return { ...keep, v: text.slice(1), t: "s" };
  const trimmed = text.trim();
  if (/^0\d+$/.test(trimmed) || /^\+\d{6,}$/.test(trimmed)) return { ...keep, v: text, t: "s" };
  if (/^(true|false)$/i.test(trimmed)) return { ...keep, v: /^true$/i.test(trimmed), t: "b" };
  const d = parseDate(trimmed, "dmy");
  if (d.ok && /[/]/.test(trimmed)) return { ...keep, v: d.value, t: "d", numFmt: prev?.numFmt && /[dy]/i.test(prev.numFmt) ? prev.numFmt : "dd/mm/yyyy" };
  const n = parseNumber(trimmed, "vi");
  if (n.ok) {
    let numFmt = prev?.numFmt;
    if (!numFmt && /%$/.test(trimmed)) numFmt = "0%";
    else if (!numFmt && /(₫|đ|vnd)$/i.test(trimmed)) numFmt = '#,##0 "₫"';
    else if (!numFmt && /^\d{1,3}(\.\d{3})+/.test(trimmed)) numFmt = "#,##0";
    return { ...keep, numFmt, v: n.value, t: "n" };
  }
  return { ...keep, v: text, t: "s" };
}

/* ---------- Dịch chuyển tham chiếu khi chèn/xóa hàng cột ---------- */

const REF_RE = /((?:'(?:[^']|'')+'|[A-Za-z_À-ỹ][\w.À-ỹ]*)!)?(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![\w(!])/g;

/**
 * Dịch tham chiếu A1 trong công thức khi chèn (delta>0) hoặc xóa (delta<0) hàng/cột của `targetSheet`.
 * Bỏ qua chuỗi trong ngoặc kép. Tham chiếu vào vùng bị xóa → #REF!.
 */
export function shiftFormula(f: string, opts: { formulaSheet: string; targetSheet: string; kind: "rows" | "cols"; at: number; delta: number }): string {
  const parts = f.split(/("(?:[^"]|"")*")/);
  return parts
    .map((part, i) => {
      if (i % 2 === 1) return part;
      return part.replace(REF_RE, (whole, sheetPrefix: string | undefined, d1: string, col: string, d2: string, row: string, offset: number, str: string) => {
        const before = str[offset - 1];
        if (before && /[\w.]/.test(before) && !sheetPrefix) return whole;
        const sheetName = sheetPrefix ? sheetPrefix.slice(0, -1).replace(/^'|'$/g, "").replace(/''/g, "'") : opts.formulaSheet;
        if (sheetName.toLowerCase() !== opts.targetSheet.toLowerCase()) return whole;
        let r = Number(row) - 1;
        let c = colIndex(col);
        if (c > 16383) return whole;
        if (opts.kind === "rows") {
          if (opts.delta < 0 && r >= opts.at && r < opts.at - opts.delta) return `${sheetPrefix ?? ""}#REF!`;
          if (r >= opts.at) r += opts.delta;
        } else {
          if (opts.delta < 0 && c >= opts.at && c < opts.at - opts.delta) return `${sheetPrefix ?? ""}#REF!`;
          if (c >= opts.at) c += opts.delta;
        }
        return `${sheetPrefix ?? ""}${d1}${colName(c)}${d2}${r + 1}`;
      });
    })
    .join("");
}

/** Đổi tên sheet trong mọi công thức tham chiếu sheet đó. */
export function renameSheetInFormula(f: string, oldName: string, newName: string): string {
  const quote = (n: string) => (/^[A-Za-z_][\w.]*$/.test(n) ? n : `'${n.replace(/'/g, "''")}'`);
  const parts = f.split(/("(?:[^"]|"")*")/);
  return parts
    .map((part, i) => {
      if (i % 2 === 1) return part;
      return part.replace(/('(?:[^']|'')+'|[A-Za-z_À-ỹ][\w.À-ỹ]*)!/g, (whole, name: string) => {
        const plain = name.replace(/^'|'$/g, "").replace(/''/g, "'");
        return plain.toLowerCase() === oldName.toLowerCase() ? `${quote(newName)}!` : whole;
      });
    })
    .join("");
}

/** Dịch tham chiếu tương đối (không có $) khi chép/dán hoặc kéo điền công thức. */
export function offsetFormula(f: string, dr: number, dc: number): string {
  if (!dr && !dc) return f;
  const parts = f.split(/("(?:[^"]|"")*")/);
  return parts
    .map((part, i) => {
      if (i % 2 === 1) return part;
      return part.replace(REF_RE, (whole, sheetPrefix: string | undefined, d1: string, col: string, d2: string, row: string, offset: number, str: string) => {
        const before = str[offset - 1];
        if (before && /[\w.]/.test(before) && !sheetPrefix) return whole;
        let c = colIndex(col);
        let r = Number(row) - 1;
        if (c > 16383) return whole;
        if (!d1) c += dc;
        if (!d2) r += dr;
        if (c < 0 || r < 0) return `${sheetPrefix ?? ""}#REF!`;
        return `${sheetPrefix ?? ""}${d1}${colName(c)}${d2}${r + 1}`;
      });
    })
    .join("");
}
