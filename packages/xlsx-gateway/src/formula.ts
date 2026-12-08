import FormulaParser, { DepParser, FormulaError, type CellRef, type ParamObj, type RangeRef } from "fast-formula-parser";
import ReferenceFunctions from "fast-formula-parser/formulas/functions/reference";
import { parseDate, parseNumber } from "@taki/vn-tools";
import { dateToSerial } from "./format";
import { colIndex, colName, key, quoteSheet, typeOf, type CellModel, type CellValue, type SheetModel, type WorkbookModel } from "./model";

const FE = (FormulaParser as unknown as { FormulaError: typeof FormulaError }).FormulaError ?? FormulaError;

/**
 * INDEX của thư viện trả tham chiếu ô `{ref:{row,col}}` mà không mang tên trang tính của vùng nguồn,
 * nên `INDEX('Dữ liệu'!E2:E9;5)` gõ ở trang khác lại đọc ô của trang hiện tại. Gắn lại trang của vùng nguồn.
 */
type RefArg = { ref?: { sheet?: string }; refs?: Array<{ ref?: { sheet?: string } }> };
const NEED_CONTEXT = {
  INDEX: (ctx: unknown, ranges: unknown, ...rest: unknown[]) => {
    const res = ReferenceFunctions.INDEX(ctx, ranges, ...rest) as { ref?: { sheet?: string; row?: number } } | undefined;
    if (res && typeof res === "object" && res.ref && res.ref.row != null && res.ref.sheet == null) {
      const r = ranges as RefArg | null;
      const sheets = new Set((r?.refs ?? [r]).map((x) => x?.ref?.sheet).filter((x): x is string => !!x));
      if (sheets.size === 1) res.ref.sheet = [...sheets][0];
    }
    return res;
  },
};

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

/** Công thức trả về ngày (hàm ngoài cùng) → tự áp định dạng ngày như Excel khi ô chưa có định dạng. */
const DATE_FN_RE = /^\s*(TODAY|NOW|DATE|DATEVALUE|EDATE|EOMONTH|WORKDAY)\s*\(/i;

/** Giải tên định nghĩa sang tham chiếu ô/vùng (1-based) cho fast-formula-parser. */
function resolveName(model: WorkbookModel, name: string): CellRef | RangeRef | null {
  const ref = model.names?.[name.toLowerCase()];
  if (!ref) return null;
  const m = /^(?:'((?:[^']|'')+)'|([^!]+))!\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?$/.exec(ref.trim());
  if (!m) return null;
  const sheet = (m[1] ?? m[2]).replace(/''/g, "'");
  const from = { row: Number(m[4]), col: colIndex(m[3]) + 1 };
  if (!m[5]) return { sheet, ...from };
  return { sheet, from, to: { row: Number(m[6]), col: colIndex(m[5]) + 1 } };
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
  const onVariable = (name: string) => resolveName(model, name);
  const dep = new DepParser({ onVariable });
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
  // Ô còn lại sau Kahn = thành viên vòng + ô phụ thuộc vào vòng. Chỉ thành viên vòng thật (SCC) mới là #REF!;
  // ô phụ thuộc được tính sau, nhận lỗi lan truyền như Excel.
  const cycles: string[] = [];
  const done = new Set(order);
  const rest = nodes.map((_, i) => i).filter((i) => !done.has(i));
  const inCycle = new Set<number>();
  if (rest.length) {
    const restSet = new Set(rest);
    // Tarjan lặp (không đệ quy).
    let idx = 0;
    const num = new Map<number, number>();
    const low = new Map<number, number>();
    const stack: number[] = [];
    const onStack = new Set<number>();
    for (const start of rest) {
      if (num.has(start)) continue;
      const work: [number, number][] = [[start, 0]];
      num.set(start, idx);
      low.set(start, idx++);
      stack.push(start);
      onStack.add(start);
      while (work.length) {
        const top = work[work.length - 1];
        const [v, ei] = top;
        const deps = nodes[v].deps.filter((d) => restSet.has(d));
        if (ei < deps.length) {
          top[1]++;
          const w = deps[ei];
          if (!num.has(w)) {
            num.set(w, idx);
            low.set(w, idx++);
            stack.push(w);
            onStack.add(w);
            work.push([w, 0]);
          } else if (onStack.has(w)) low.set(v, Math.min(low.get(v)!, num.get(w)!));
        } else {
          work.pop();
          if (work.length) {
            const p = work[work.length - 1][0];
            low.set(p, Math.min(low.get(p)!, low.get(v)!));
          }
          if (low.get(v) === num.get(v)) {
            const comp: number[] = [];
            let w: number;
            do {
              w = stack.pop()!;
              onStack.delete(w);
              comp.push(w);
            } while (w !== v);
            if (comp.length > 1 || nodes[v].deps.includes(v)) comp.forEach((x) => inCycle.add(x));
          }
        }
      }
    }
    for (const i of inCycle) {
      const n = nodes[i];
      cycles.push(`${n.sheet.name}!${colName(n.c)}${n.r + 1}`);
      n.cell.v = "#REF!";
      n.cell.t = "e";
      n.cell.stale = false;
    }
    // Ô phụ thuộc vòng: sắp topo trên phần còn lại, coi thành viên vòng là đã xong.
    const indeg = new Map<number, number>();
    for (const i of rest) if (!inCycle.has(i)) indeg.set(i, nodes[i].deps.filter((d) => restSet.has(d) && !inCycle.has(d)).length);
    const q = [...indeg].filter(([, d]) => d === 0).map(([i]) => i);
    while (q.length) {
      const i = q.pop()!;
      order.push(i);
      for (const o of nodes[i].out) {
        if (!indeg.has(o)) continue;
        const d = indeg.get(o)! - 1;
        indeg.set(o, d);
        if (d === 0) q.push(o);
      }
    }
  }

  const cellValue = (s: SheetModel, r: number, c: number) => toParserValue(s.cells.get(key(r, c)));
  let current: SheetModel = model.sheets[0];
  const parser = new FormulaParser({
    functions: EXTRA_FUNCTIONS,
    functionsNeedContext: NEED_CONTEXT as never,
    onVariable,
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
      if (cell.v === "#NAME?" && cell.cached !== undefined && cell.cached !== null && cell.cached !== "#NAME?") {
        // Tên/hàm chưa giải được: giữ giá trị đã lưu trong tệp, đánh dấu chưa tính lại (không ghi đè cache bằng #NAME?).
        cell.v = cell.cached;
        cell.t = typeOf(cell.cached);
        cell.stale = true;
        stale++;
      } else if (cell.t === "n" && !cell.numFmt && DATE_FN_RE.test(cell.f!)) {
        cell.numFmt = /^\s*NOW\s*\(/i.test(cell.f!) ? "dd/mm/yyyy hh:mm" : "dd/mm/yyyy";
      }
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

/** Tham chiếu ô hoặc vùng: [Sheet!]A1 hoặc [Sheet!]A1:B2 (tiền tố sheet áp cho cả hai đầu). */
const RANGE_RE = /((?:'(?:[^']|'')+'|[A-Za-z_À-ỹ][\w.À-ỹ]*)!)?(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?::(\$?)([A-Za-z]{1,3})(\$?)(\d+))?(?![\w(!])/g;

/**
 * Dịch một đoạn [a, b] (chỉ số 0) khi chèn (delta>0) / xóa (delta<0) tại `at`.
 * Trả về null nếu toàn bộ đoạn bị xóa. Xóa một phần → co lại như Excel.
 */
export function shiftSpan(a: number, b: number, at: number, delta: number): [number, number] | null {
  if (delta > 0) return [a >= at ? a + delta : a, b >= at ? b + delta : b];
  const n = -delta;
  const end = at + n; // vùng xóa [at, end)
  if (a >= at && b < end) return null;
  const na = a < at ? a : a >= end ? a - n : at;
  const nb = b < at ? b : b >= end ? b - n : at - 1;
  return na > nb ? null : [na, nb];
}

/**
 * Dịch tham chiếu A1 trong công thức khi chèn (delta>0) hoặc xóa (delta<0) hàng/cột của `targetSheet`.
 * Bỏ qua chuỗi trong ngoặc kép. Vùng (A1:B5) được xử lý như một khối: xóa một phần thì co lại,
 * xóa toàn bộ → #REF!. Tiền tố sheet của đầu vùng áp cho cả đầu cuối.
 */
export function shiftFormula(f: string, opts: { formulaSheet: string; targetSheet: string; kind: "rows" | "cols"; at: number; delta: number }): string {
  const parts = f.split(/("(?:[^"]|"")*")/);
  return parts
    .map((part, i) => {
      if (i % 2 === 1) return part;
      return part.replace(
        RANGE_RE,
        (whole, sheetPrefix: string | undefined, d1: string, col: string, d2: string, row: string, e1: string | undefined, col2: string | undefined, e2: string | undefined, row2: string | undefined, offset: number, str: string) => {
          const before = str[offset - 1];
          if (before && /[\w.]/.test(before) && !sheetPrefix) return whole;
          const sheetName = sheetPrefix ? sheetPrefix.slice(0, -1).replace(/^'|'$/g, "").replace(/''/g, "'") : opts.formulaSheet;
          if (sheetName.toLowerCase() !== opts.targetSheet.toLowerCase()) return whole;
          const pre = sheetPrefix ?? "";
          let r1 = Number(row) - 1;
          let c1 = colIndex(col);
          let r2 = row2 !== undefined ? Number(row2) - 1 : r1;
          let c2 = col2 !== undefined ? colIndex(col2) : c1;
          if (c1 > 16383 || c2 > 16383) return whole;
          const isRange = row2 !== undefined;
          if (opts.kind === "rows") {
            const sp = shiftSpan(Math.min(r1, r2), Math.max(r1, r2), opts.at, opts.delta);
            if (!sp) return `${pre}#REF!`;
            [r1, r2] = r1 <= r2 ? sp : [sp[1], sp[0]];
          } else {
            const sp = shiftSpan(Math.min(c1, c2), Math.max(c1, c2), opts.at, opts.delta);
            if (!sp) return `${pre}#REF!`;
            [c1, c2] = c1 <= c2 ? sp : [sp[1], sp[0]];
          }
          const first = `${pre}${d1}${colName(c1)}${d2}${r1 + 1}`;
          return isRange ? `${first}:${e1 ?? ""}${colName(c2)}${e2 ?? ""}${r2 + 1}` : first;
        },
      );
    })
    .join("");
}

/** Đổi tên sheet trong mọi công thức tham chiếu sheet đó. */
export function renameSheetInFormula(f: string, oldName: string, newName: string): string {
  const parts = f.split(/("(?:[^"]|"")*")/);
  return parts
    .map((part, i) => {
      if (i % 2 === 1) return part;
      return part.replace(/('(?:[^']|'')+'|[A-Za-z_À-ỹ][\w.À-ỹ]*)!/g, (whole, name: string) => {
        const plain = name.replace(/^'|'$/g, "").replace(/''/g, "'");
        return plain.toLowerCase() === oldName.toLowerCase() ? `${quoteSheet(newName)}!` : whole;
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
