import type ExcelJS from "exceljs";
import { formatValue } from "./format";
import { key, parseRangeA1, rangeA1, type CellModel, type DvRule, type Range, type SheetModel, type WorkbookModel } from "./model";
import { parseSourceRef } from "./charts";

/* =====================================================================
 * Xác thực dữ liệu (XLS-07): đọc/ghi qua ExcelJS, kiểm tra khi nhập.
 * ===================================================================== */

export const DV_LABEL: Record<DvRule["type"], string> = {
  list: "Danh sách",
  whole: "Số nguyên",
  decimal: "Số thập phân",
  date: "Ngày",
  textLength: "Độ dài văn bản",
  custom: "Công thức (giữ nguyên)",
};

/** Gom các ô có cùng quy tắc thành vùng chữ nhật theo cột (ExcelJS tách mỗi ô một mục). */
export function readValidations(ws: ExcelJS.Worksheet): DvRule[] {
  const model = ((ws as unknown as { dataValidations?: { model?: Record<string, Record<string, unknown>> } }).dataValidations?.model ?? {}) as Record<string, Record<string, unknown>>;
  const groups = new Map<string, { rule: Record<string, unknown>; cells: [number, number][] }>();
  for (const [addr, rule] of Object.entries(model)) {
    if (!rule || !rule.type) continue;
    const sig = JSON.stringify(rule);
    const g = groups.get(sig) ?? { rule, cells: [] };
    const rg = parseRangeA1(addr.replace(/\$/g, "").replace(/^range:/, ""));
    if (rg) for (let r = rg.r1; r <= rg.r2; r++) for (let c = rg.c1; c <= rg.c2; c++) g.cells.push([r, c]);
    groups.set(sig, g);
  }
  const out: DvRule[] = [];
  for (const { rule, cells } of groups.values()) {
    // Gộp theo cột thành đoạn liên tiếp, rồi gộp các cột kề nhau có cùng đoạn.
    const byCol = new Map<number, number[]>();
    for (const [r, c] of cells) byCol.set(c, [...(byCol.get(c) ?? []), r]);
    const segs: Range[] = [];
    for (const [c, rows] of [...byCol.entries()].sort((a, b) => a[0] - b[0])) {
      rows.sort((a, b) => a - b);
      let s = rows[0];
      let prev = rows[0];
      for (const r of rows.slice(1).concat([Number.NaN])) {
        if (r === prev + 1) { prev = r; continue; }
        const last = segs.find((x) => x.r1 === s && x.r2 === prev && x.c2 === c - 1);
        if (last) last.c2 = c;
        else segs.push({ r1: s, c1: c, r2: prev, c2: c });
        s = r;
        prev = r;
      }
    }
    const ref = segs.map((x) => rangeA1(x)).join(" ");
    out.push({
      ref,
      type: (["list", "whole", "decimal", "date", "textLength"].includes(String(rule.type)) ? rule.type : "custom") as DvRule["type"],
      operator: rule.operator as DvRule["operator"],
      formulae: (rule.formulae as DvRule["formulae"]) ?? [],
      allowBlank: rule.allowBlank as boolean | undefined,
      showErrorMessage: rule.showErrorMessage as boolean | undefined,
      errorTitle: rule.errorTitle as string | undefined,
      error: rule.error as string | undefined,
      prompt: rule.prompt as string | undefined,
      rawType: ["list", "whole", "decimal", "date", "textLength"].includes(String(rule.type)) ? undefined : String(rule.type),
    });
  }
  return out;
}

export function writeValidations(ws: ExcelJS.Worksheet, rules: DvRule[]) {
  const dv = (ws as unknown as { dataValidations: { model: Record<string, unknown>; add(ref: string, v: unknown): void } }).dataValidations;
  dv.model = {};
  for (const r of rules) {
    const v: Record<string, unknown> = {
      type: r.rawType ?? r.type,
      allowBlank: r.allowBlank ?? true,
      formulae: r.formulae,
      showErrorMessage: r.showErrorMessage ?? true,
    };
    if (r.operator && r.type !== "list") v.operator = r.operator;
    if (r.error) v.error = r.error;
    if (r.errorTitle) v.errorTitle = r.errorTitle;
    if (r.prompt) { v.prompt = r.prompt; v.showInputMessage = true; }
    for (const part of r.ref.split(/\s+/).filter(Boolean)) dv.add(part, v);
  }
}

export function ruleAt(sheet: SheetModel, r: number, c: number): DvRule | null {
  for (const rule of sheet.validations ?? []) {
    for (const part of rule.ref.split(/\s+/)) {
      const rg = parseRangeA1(part.replace(/\$/g, ""));
      if (rg && r >= rg.r1 && r <= rg.r2 && c >= rg.c1 && c <= rg.c2) return rule;
    }
  }
  return null;
}

/** Danh sách lựa chọn của quy tắc "list": hằng "A,B,C" hoặc vùng ô. */
export function listOptions(rule: DvRule, model: WorkbookModel, sheet: SheetModel): string[] {
  const f = String(rule.formulae[0] ?? "").replace(/^=/, "");
  if (/^".*"$/.test(f)) return f.slice(1, -1).split(",").map((x) => x.trim()).filter(Boolean);
  const src = parseSourceRef(f, sheet.name);
  if (src) {
    const sh = model.sheets.find((s) => s.name.toLowerCase() === src.sheet.toLowerCase()) ?? sheet;
    const out: string[] = [];
    for (let r = src.range.r1; r <= Math.min(src.range.r2, src.range.r1 + 500); r++)
      for (let c = src.range.c1; c <= src.range.c2; c++) {
        const t = formatValue(sh.cells.get(key(r, c)));
        if (t) out.push(t);
      }
    return out;
  }
  if (model.names?.[f.toLowerCase()]) return listOptions({ ...rule, formulae: [model.names[f.toLowerCase()]] }, model, sheet);
  return f ? f.split(",").map((x) => x.trim()).filter(Boolean) : [];
}

function toNum(x: unknown): number | null {
  if (x instanceof Date) return x.getTime() / 86400000 + 25569;
  if (typeof x === "number") return x;
  const n = Number(String(x).replace(",", "."));
  return Number.isFinite(n) ? n : null;
}

function cmp(op: DvRule["operator"], v: number, a: number | null, b: number | null): boolean {
  if (a === null) return true;
  switch (op ?? "between") {
    case "between": return b === null ? v >= a : v >= Math.min(a, b) && v <= Math.max(a, b);
    case "notBetween": return b === null ? v < a : v < Math.min(a, b) || v > Math.max(a, b);
    case "equal": return v === a;
    case "notEqual": return v !== a;
    case "greaterThan": return v > a;
    case "lessThan": return v < a;
    case "greaterThanOrEqual": return v >= a;
    case "lessThanOrEqual": return v <= a;
  }
}

const OP_TEXT: Record<string, string> = { between: "trong khoảng", notBetween: "ngoài khoảng", equal: "bằng", notEqual: "khác", greaterThan: "lớn hơn", lessThan: "nhỏ hơn", greaterThanOrEqual: "≥", lessThanOrEqual: "≤" };

export function describeRule(rule: DvRule): string {
  if (rule.type === "list") return `Chọn từ danh sách: ${String(rule.formulae[0] ?? "").replace(/^"|"$/g, "")}`;
  if (rule.type === "custom") return "Quy tắc công thức (giữ nguyên, không kiểm khi nhập)";
  const vals = rule.formulae.map((f) => (f instanceof Date ? f.toLocaleDateString("vi-VN") : String(f))).join(" và ");
  return `${DV_LABEL[rule.type]} ${OP_TEXT[rule.operator ?? "between"]} ${vals}`;
}

/** Kiểm tra giá trị mới của ô; trả về thông báo lỗi hoặc null nếu hợp lệ. */
export function validateCell(rule: DvRule, cell: CellModel | undefined, model: WorkbookModel, sheet: SheetModel): string | null {
  if (rule.type === "custom") return null;
  const v = cell?.v;
  const blank = v === null || v === undefined || v === "";
  if (blank) return rule.allowBlank === false ? rule.error || "Ô này không được để trống." : null;
  if (cell?.f) return null;
  const fail = () => rule.error || `Giá trị không hợp lệ. Yêu cầu: ${describeRule(rule)}.`;
  switch (rule.type) {
    case "list": {
      const opts = listOptions(rule, model, sheet).map((x) => x.toLowerCase());
      return opts.includes(formatValue(cell!).toLowerCase()) ? null : fail();
    }
    case "whole": {
      if (typeof v !== "number" || !Number.isInteger(v)) return fail();
      return cmp(rule.operator, v, toNum(rule.formulae[0]), toNum(rule.formulae[1])) ? null : fail();
    }
    case "decimal": {
      if (typeof v !== "number") return fail();
      return cmp(rule.operator, v, toNum(rule.formulae[0]), toNum(rule.formulae[1])) ? null : fail();
    }
    case "date": {
      const n = toNum(v);
      if (!(v instanceof Date) && n === null) return fail();
      return cmp(rule.operator, n!, toNum(rule.formulae[0]), toNum(rule.formulae[1])) ? null : fail();
    }
    case "textLength": {
      const len = formatValue(cell!).length;
      return cmp(rule.operator, len, toNum(rule.formulae[0]), toNum(rule.formulae[1])) ? null : fail();
    }
  }
}

/** Trừ vùng `cut` khỏi danh sách vùng (sqref, cách nhau bởi khoảng trắng); trả sqref còn lại ("" nếu hết). */
export function subtractRef(ref: string, cut: Range): string {
  const out: Range[] = [];
  for (const part of ref.split(/\s+/).filter(Boolean)) {
    const g = parseRangeA1(part.replace(/\$/g, ""));
    if (!g) continue;
    if (g.r2 < cut.r1 || g.r1 > cut.r2 || g.c2 < cut.c1 || g.c1 > cut.c2) {
      out.push(g);
      continue;
    }
    // Tách phần không giao thành tối đa 4 hình chữ nhật: trên, dưới, trái, phải.
    if (g.r1 < cut.r1) out.push({ ...g, r2: cut.r1 - 1 });
    if (g.r2 > cut.r2) out.push({ ...g, r1: cut.r2 + 1 });
    const r1 = Math.max(g.r1, cut.r1), r2 = Math.min(g.r2, cut.r2);
    if (g.c1 < cut.c1) out.push({ r1, r2, c1: g.c1, c2: cut.c1 - 1 });
    if (g.c2 > cut.c2) out.push({ r1, r2, c1: cut.c2 + 1, c2: g.c2 });
  }
  return out.map((r) => rangeA1(r)).join(" ");
}
