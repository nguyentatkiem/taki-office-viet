import type ExcelJS from "exceljs";
import { formatValue } from "./format";
import { key, parseRangeA1, type CellModel, type CfKind, type CfRule, type Range, type SheetModel } from "./model";

/* =====================================================================
 * Định dạng có điều kiện: chuyển đổi với ExcelJS và đánh giá để hiển thị.
 * ===================================================================== */

export const CF_LABEL: Record<CfKind, string> = {
  gt: "Lớn hơn",
  lt: "Nhỏ hơn",
  ge: "Lớn hơn hoặc bằng",
  le: "Nhỏ hơn hoặc bằng",
  between: "Nằm giữa",
  eq: "Bằng",
  ne: "Khác",
  dup: "Giá trị trùng lặp",
  unique: "Giá trị duy nhất",
  top: "N giá trị lớn nhất",
  bottom: "N giá trị nhỏ nhất",
  text: "Văn bản chứa",
  scale2: "Thang 2 màu",
  scale3: "Thang 3 màu",
  raw: "Quy tắc khác (giữ nguyên)",
};

const OPS: Partial<Record<CfKind, string>> = { gt: "greaterThan", lt: "lessThan", ge: "greaterThanOrEqual", le: "lessThanOrEqual", between: "between", eq: "equal", ne: "notEqual" };
const OPS_REV: Record<string, CfKind> = Object.fromEntries(Object.entries(OPS).map(([k, v]) => [v, k as CfKind]));

function argb(hex?: string) {
  return hex ? { argb: `FF${hex.replace("#", "").toUpperCase()}` } : undefined;
}
function hexOf(c: { argb?: string } | undefined): string | undefined {
  const a = c?.argb;
  if (!a || typeof a !== "string") return undefined;
  const h = a.length === 8 ? a.slice(2) : a;
  return /^[0-9a-f]{6}$/i.test(h) ? `#${h.toUpperCase()}` : undefined;
}

function firstCell(ref: string): string {
  const first = ref.split(/\s+/)[0].split(":")[0];
  return first.replace(/\$/g, "");
}
function absRef(ref: string): string {
  return ref
    .split(/\s+/)[0]
    .split(":")
    .map((p) => p.replace(/\$/g, "").replace(/^([A-Z]+)(\d+)$/i, "$$$1$$$2"))
    .join(":");
}

function num(v: unknown): number | string {
  if (typeof v === "number") return v;
  const s = String(v ?? "").trim();
  const n = Number(s);
  if (s !== "" && Number.isFinite(n)) return n;
  return s.replace(/^"|"$/g, "");
}

/** Đọc quy tắc từ worksheet ExcelJS. */
export function readCondFormats(ws: ExcelJS.Worksheet): CfRule[] {
  const out: CfRule[] = [];
  const list = ((ws as unknown as { conditionalFormattings?: { ref: string; rules: Record<string, unknown>[] }[] }).conditionalFormattings ?? []) as { ref: string; rules: Record<string, unknown>[] }[];
  for (const cf of list) {
    for (const rule of cf.rules ?? []) {
      const style = (rule.style ?? {}) as { fill?: { bgColor?: { argb?: string }; fgColor?: { argb?: string } }; font?: { color?: { argb?: string }; bold?: boolean } };
      const fmt = { fill: hexOf(style.fill?.bgColor) ?? hexOf(style.fill?.fgColor), color: hexOf(style.font?.color), bold: style.font?.bold || undefined };
      const f = (rule.formulae as unknown[] | undefined) ?? [];
      const base = { ref: cf.ref, raw: rule };
      const type = rule.type as string;
      // Toán hạng là công thức/tham chiếu (không phải số hay chuỗi trong ngoặc kép) → giữ nguyên dạng gốc để không biến thành chuỗi hằng.
      const formulaOperand = f.some((x) => typeof x !== "number" && !/^\s*"[\s\S]*"\s*$/.test(String(x ?? "")) && !Number.isFinite(Number(String(x ?? "").trim())));
      if (type === "cellIs" && OPS_REV[String(rule.operator)] && !formulaOperand) {
        out.push({ ...base, kind: OPS_REV[String(rule.operator)], values: f.map(num), ...fmt });
      } else if (type === "expression" && f.length === 1) {
        const m = /^COUNTIF\(\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?,\s*\$?[A-Z]+\$?\d+\)\s*([>=]+)\s*1$/i.exec(String(f[0]).replace(/^=/, ""));
        if (m) out.push({ ...base, kind: m[1] === ">" ? "dup" : "unique", values: [], ...fmt });
        else out.push({ ...base, kind: "raw", values: [] });
      } else if (type === "top10") {
        out.push({ ...base, kind: rule.bottom ? "bottom" : "top", values: [Number(rule.rank ?? 10)], percent: !!rule.percent, ...fmt });
      } else if (type === "containsText" && typeof rule.text === "string") {
        out.push({ ...base, kind: "text", values: [rule.text], ...fmt });
      } else if (type === "colorScale") {
        const colors = ((rule.color as { argb?: string }[]) ?? []).map((c) => hexOf(c)).filter((x): x is string => !!x);
        out.push({ ...base, kind: colors.length >= 3 ? "scale3" : "scale2", values: [], colors });
      } else out.push({ ...base, kind: "raw", values: [] });
    }
  }
  return out;
}

/** Quy tắc → đối tượng rule của ExcelJS. */
export function toExcelRule(r: CfRule, priority: number): Record<string, unknown> {
  if (r.kind === "raw") return { ...(r.raw as Record<string, unknown>), priority };
  const style = { ...(r.fill ? { fill: { type: "pattern", pattern: "solid", bgColor: argb(r.fill) } } : {}), ...(r.color || r.bold ? { font: { ...(r.color ? { color: argb(r.color) } : {}), ...(r.bold ? { bold: true } : {}) } } : {}) };
  const fv = (v: number | string) => (typeof v === "number" ? String(v) : `"${String(v).replace(/"/g, '""')}"`);
  switch (r.kind) {
    case "dup":
    case "unique":
      return { type: "expression", priority, formulae: [`COUNTIF(${absRef(r.ref)},${firstCell(r.ref)})${r.kind === "dup" ? ">" : "="}1`], style };
    case "top":
    case "bottom":
      return { type: "top10", priority, rank: Number(r.values[0] ?? 10), percent: !!r.percent, bottom: r.kind === "bottom", style };
    case "text":
      return { type: "containsText", operator: "containsText", priority, text: String(r.values[0] ?? ""), style };
    case "scale2":
    case "scale3": {
      const cols = r.colors?.length ? r.colors : r.kind === "scale3" ? ["#F8696B", "#FFEB84", "#63BE7B"] : ["#F8696B", "#63BE7B"];
      const cfvo = cols.length >= 3 ? [{ type: "min" }, { type: "percentile", value: 50 }, { type: "max" }] : [{ type: "min" }, { type: "max" }];
      return { type: "colorScale", priority, cfvo, color: cols.map((c) => argb(c)) };
    }
    default:
      return { type: "cellIs", operator: OPS[r.kind], priority, formulae: r.values.map(fv), style };
  }
}

/** Ghi toàn bộ quy tắc của model vào worksheet (thay thế quy tắc cũ). */
export function writeCondFormats(ws: ExcelJS.Worksheet, rules: CfRule[]) {
  const w = ws as unknown as { conditionalFormattings: unknown[]; addConditionalFormatting(cf: { ref: string; rules: unknown[] }): void };
  w.conditionalFormattings = [];
  rules.forEach((r, i) => w.addConditionalFormatting({ ref: r.ref, rules: [toExcelRule(r, i + 1)] }));
}

/* ---------- Đánh giá để hiển thị ---------- */

export interface CfStyle {
  fill?: string;
  color?: string;
  bold?: boolean;
}

function ranges(ref: string): Range[] {
  return ref
    .split(/\s+/)
    .map((p) => parseRangeA1(p.replace(/\$/g, "")))
    .filter((r): r is Range => !!r);
}
function inRanges(rs: Range[], r: number, c: number): boolean {
  return rs.some((x) => r >= x.r1 && r <= x.r2 && c >= x.c1 && c <= x.c2);
}
function eachCell(sheet: SheetModel, rs: Range[], fn: (cell: CellModel, r: number, c: number) => void) {
  for (const rg of rs) {
    const area = (rg.r2 - rg.r1 + 1) * (rg.c2 - rg.c1 + 1);
    if (area > sheet.cells.size) {
      for (const [k, cell] of sheet.cells) {
        const i = k.indexOf(",");
        const r = Number(k.slice(0, i));
        const c = Number(k.slice(i + 1));
        if (r >= rg.r1 && r <= rg.r2 && c >= rg.c1 && c <= rg.c2) fn(cell, r, c);
      }
    } else for (let r = rg.r1; r <= rg.r2; r++) for (let c = rg.c1; c <= rg.c2; c++) { const cell = sheet.cells.get(key(r, c)); if (cell) fn(cell, r, c); }
  }
}

function lerp(a: string, b: string, t: number): string {
  const pa = [1, 3, 5].map((i) => parseInt(a.slice(i, i + 2), 16));
  const pb = [1, 3, 5].map((i) => parseInt(b.slice(i, i + 2), 16));
  return `#${pa.map((x, i) => Math.round(x + (pb[i] - x) * t).toString(16).padStart(2, "0")).join("").toUpperCase()}`;
}

/** Tạo hàm đánh giá (thống kê vùng được tính sẵn một lần). */
export function cfEvaluator(sheet: SheetModel): ((r: number, c: number, cell: CellModel | undefined) => CfStyle | null) | null {
  const rules = (sheet.condFormats ?? []).filter((x) => x.kind !== "raw");
  if (!rules.length) return null;
  const prepared = rules.map((rule) => {
    const rs = ranges(rule.ref);
    const nums: number[] = [];
    const counts = new Map<string, number>();
    if (["scale2", "scale3", "top", "bottom"].includes(rule.kind)) eachCell(sheet, rs, (cell) => typeof cell.v === "number" && nums.push(cell.v));
    if (rule.kind === "dup" || rule.kind === "unique") eachCell(sheet, rs, (cell) => { const t = formatValue(cell).toLowerCase(); if (t) counts.set(t, (counts.get(t) ?? 0) + 1); });
    nums.sort((x, y) => x - y);
    let threshold = 0;
    if (rule.kind === "top" || rule.kind === "bottom") {
      const n = Math.max(1, rule.percent ? Math.ceil((nums.length * Number(rule.values[0] ?? 10)) / 100) : Number(rule.values[0] ?? 10));
      threshold = rule.kind === "top" ? nums[Math.max(0, nums.length - n)] : nums[Math.min(nums.length - 1, n - 1)];
    }
    return { rule, rs, nums, counts, threshold, min: nums[0], max: nums[nums.length - 1], mid: nums.length ? nums[Math.floor((nums.length - 1) / 2)] : 0 };
  });
  return (r, c, cell) => {
    let out: CfStyle | null = null;
    for (const p of prepared) {
      if (!inRanges(p.rs, r, c)) continue;
      const rule = p.rule;
      const v = cell?.v;
      let hit = false;
      let scale: string | undefined;
      switch (rule.kind) {
        case "gt": case "lt": case "ge": case "le": case "eq": case "ne": case "between": {
          if (v === null || v === undefined || v === "") break;
          const a = rule.values[0];
          const b = rule.values[1];
          const x = typeof a === "number" ? (typeof v === "number" ? v : NaN) : String(v).toLowerCase();
          const y = typeof a === "number" ? a : String(a ?? "").toLowerCase();
          if (typeof x === "number" && Number.isNaN(x)) break;
          hit = rule.kind === "gt" ? x > y : rule.kind === "lt" ? x < y : rule.kind === "ge" ? x >= y : rule.kind === "le" ? x <= y : rule.kind === "eq" ? x === y : rule.kind === "ne" ? x !== y : typeof v === "number" && typeof a === "number" && typeof b === "number" && v >= Math.min(a, b) && v <= Math.max(a, b);
          break;
        }
        case "dup": case "unique": {
          const t = cell ? formatValue(cell).toLowerCase() : "";
          if (t) hit = rule.kind === "dup" ? (p.counts.get(t) ?? 0) > 1 : (p.counts.get(t) ?? 0) === 1;
          break;
        }
        case "top": hit = typeof v === "number" && p.nums.length > 0 && v >= p.threshold; break;
        case "bottom": hit = typeof v === "number" && p.nums.length > 0 && v <= p.threshold; break;
        case "text": hit = !!cell && formatValue(cell).toLowerCase().includes(String(rule.values[0] ?? "").toLowerCase()) && String(rule.values[0] ?? "") !== ""; break;
        case "scale2": case "scale3": {
          if (typeof v !== "number" || !p.nums.length) break;
          const cols = rule.colors?.length ? rule.colors : rule.kind === "scale3" ? ["#F8696B", "#FFEB84", "#63BE7B"] : ["#F8696B", "#63BE7B"];
          if (cols.length >= 3) scale = v <= p.mid ? lerp(cols[0], cols[1], p.mid === p.min ? 1 : (v - p.min) / (p.mid - p.min)) : lerp(cols[1], cols[2], p.max === p.mid ? 1 : (v - p.mid) / (p.max - p.mid));
          else scale = lerp(cols[0], cols[1], p.max === p.min ? 1 : (v - p.min) / (p.max - p.min));
          break;
        }
      }
      if (!hit && !scale) continue;
      out ??= {};
      if (scale) out.fill ??= scale;
      else {
        if (rule.fill) out.fill ??= rule.fill;
        if (rule.color) out.color ??= rule.color;
        if (rule.bold) out.bold ??= true;
      }
    }
    return out;
  };
}

/** Dời tham chiếu quy tắc khi chèn/xóa hàng cột (mỗi vùng co/giãn như công thức). */
export function cfRefLabel(r: CfRule): string {
  return `${CF_LABEL[r.kind]}${r.values.length ? `: ${r.values.join(" – ")}` : ""} · ${r.ref}`;
}

