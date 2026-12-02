import type ExcelJS from "exceljs";
import { formatValue } from "./format";
import { key, parseRangeA1, type CellModel, type CfDataBar, type CfIconSet, type CfKind, type CfRule, type CfValue, type Range, type SheetModel } from "./model";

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
  dataBar: "Thanh dữ liệu",
  iconSet: "Bộ biểu tượng",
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

function readCfvo(list: unknown): CfValue[] {
  return ((list as { type?: string; value?: unknown; gte?: boolean }[] | undefined) ?? []).map((c) => {
    const type = (["min", "max", "num", "percent", "percentile", "formula", "autoMin", "autoMax"].includes(String(c.type)) ? c.type : "num") as CfValue["type"];
    const v = c.value;
    return { type, ...(v !== undefined && v !== null && !(typeof v === "number" && Number.isNaN(v)) ? { value: typeof v === "number" ? v : String(v) } : {}), ...(c.gte === false ? { gte: false } : {}) };
  });
}
function writeCfvo(list: CfValue[]): Record<string, unknown>[] {
  return list.map((c) => ({ type: c.type, ...(c.value !== undefined ? { value: c.value } : {}), ...(c.gte === false ? { gte: false } : {}) }));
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
      const base = { ref: cf.ref, raw: rule, ...(typeof rule.priority === "number" ? { priority: rule.priority } : {}) };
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
        const scaleCfvo = readCfvo(rule.cfvo);
        out.push({ ...base, kind: colors.length >= 3 ? "scale3" : "scale2", values: [], colors, ...(scaleCfvo.length === colors.length && scaleCfvo.length ? { scaleCfvo } : {}) });
      } else if (type === "dataBar") {
        const cf = readCfvo(rule.cfvo);
        const same = rule.negativeBarColorSameAsPositive !== false;
        out.push({
          ...base,
          kind: "dataBar",
          values: [],
          bar: {
            color: hexOf(rule.color as { argb?: string }) ?? "#638EC6",
            // Không có phần mở rộng x14 → thanh Excel 2007 (luôn chuyển màu).
            gradient: rule.gradient !== false,
            border: !!rule.border || undefined,
            borderColor: hexOf(rule.borderColor as { argb?: string }),
            negColor: same ? undefined : hexOf(rule.negativeFillColor as { argb?: string }) ?? "#FF0000",
            axis: rule.axisPosition === "middle" || rule.axisPosition === "none" ? (rule.axisPosition as "middle" | "none") : "auto",
            axisColor: hexOf(rule.axisColor as { argb?: string }),
            min: cf[0] ?? { type: "autoMin" },
            max: cf[1] ?? { type: "autoMax" },
            hideValue: rule.showValue === false || undefined,
            direction: rule.direction === "rightToLeft" ? "rightToLeft" : undefined,
          },
        });
      } else if (type === "iconSet") {
        out.push({ ...base, kind: "iconSet", values: [], icons: { set: rule.iconSet === undefined || rule.iconSet === "3TrafficLights" ? "3TrafficLights1" : String(rule.iconSet), cfvo: readCfvo(rule.cfvo), reverse: !!rule.reverse || undefined, hideValue: rule.showValue === false || undefined } });
      } else out.push({ ...base, kind: "raw", values: [] });
    }
  }
  // Thứ tự xét = thứ tự ưu tiên (không phải thứ tự khối trong tệp); sắp ổn định.
  return out.map((r, i) => ({ r, i })).sort((a, b) => (a.r.priority ?? Infinity) - (b.r.priority ?? Infinity) || a.i - b.i).map((x) => x.r);
}

/** Ưu tiên khi ghi: giữ ưu tiên gốc nếu vẫn tăng dần theo danh sách, không thì đánh tiếp. Ghi lại vào quy tắc. */
export function assignPriorities(rules: CfRule[]): void {
  let prev = 0;
  for (const r of rules) {
    const p = r.priority !== undefined && r.priority > prev ? r.priority : prev + 1;
    r.priority = p;
    prev = p;
  }
}

/* ---------- Thanh dữ liệu và bộ biểu tượng ---------- */

export const DEFAULT_BAR: CfDataBar = { color: "#638EC6", gradient: true, axis: "auto", min: { type: "autoMin" }, max: { type: "autoMax" } };

export interface IconGlyph {
  shape: "arrow" | "circle" | "ring" | "diamond" | "triUp" | "triDown" | "dash" | "x" | "excl" | "check" | "flag" | "star" | "bars" | "quarter" | "boxes";
  color: string;
  /** Mũi tên: góc (độ, 0 = lên, 90 = phải, 180 = xuống). */
  angle?: number;
  /** Sao/ô/thanh/phần tư: mức tô (0..1). */
  level?: number;
  /** Biểu tượng có vòng tròn nền (3Symbols). */
  circled?: boolean;
}
const R_ = "#E0383E", Y_ = "#F7B500", G_ = "#21A366", K_ = "#404040", GR = "#8C8C8C", P_ = "#F4A6A6", B_ = "#4472C4";
const arrows = (cols: string[], angles: number[]): IconGlyph[] => angles.map((a, i) => ({ shape: "arrow", color: cols[i], angle: a }));
/** Biểu tượng theo bộ (chỉ số 0 = giá trị thấp nhất), như Excel. */
export const ICON_SETS: Record<string, IconGlyph[]> = {
  "3Arrows": arrows([R_, Y_, G_], [180, 90, 0]),
  "3ArrowsGray": arrows([GR, GR, GR], [180, 90, 0]),
  "4Arrows": arrows([R_, Y_, Y_, G_], [180, 135, 45, 0]),
  "4ArrowsGray": arrows([GR, GR, GR, GR], [180, 135, 45, 0]),
  "5Arrows": arrows([R_, Y_, Y_, Y_, G_], [180, 135, 90, 45, 0]),
  "5ArrowsGray": arrows([GR, GR, GR, GR, GR], [180, 135, 90, 45, 0]),
  "3TrafficLights1": [R_, Y_, G_].map((color) => ({ shape: "circle" as const, color })),
  "3TrafficLights2": [R_, Y_, G_].map((color) => ({ shape: "ring" as const, color })),
  "4TrafficLights": [K_, R_, Y_, G_].map((color) => ({ shape: "circle" as const, color })),
  "4RedToBlack": [K_, GR, P_, R_].map((color) => ({ shape: "circle" as const, color })),
  "3Signs": [{ shape: "diamond", color: R_ }, { shape: "triUp", color: Y_ }, { shape: "circle", color: G_ }],
  "3Symbols": [{ shape: "x", color: R_, circled: true }, { shape: "excl", color: Y_, circled: true }, { shape: "check", color: G_, circled: true }],
  "3Symbols2": [{ shape: "x", color: R_ }, { shape: "excl", color: Y_ }, { shape: "check", color: G_ }],
  "3Flags": [R_, Y_, G_].map((color) => ({ shape: "flag" as const, color })),
  "3Stars": [0, 0.5, 1].map((level) => ({ shape: "star" as const, color: Y_, level })),
  "3Triangles": [{ shape: "triDown", color: R_ }, { shape: "dash", color: Y_ }, { shape: "triUp", color: G_ }],
  "4Rating": [0.25, 0.5, 0.75, 1].map((level) => ({ shape: "bars" as const, color: B_, level })),
  "5Rating": [0, 0.25, 0.5, 0.75, 1].map((level) => ({ shape: "bars" as const, color: B_, level })),
  "5Quarters": [0, 0.25, 0.5, 0.75, 1].map((level) => ({ shape: "quarter" as const, color: K_, level })),
  "5Boxes": [0, 0.25, 0.5, 0.75, 1].map((level) => ({ shape: "boxes" as const, color: B_, level })),
};
export const ICON_SET_LABEL: Record<string, string> = {
  "3TrafficLights1": "3 đèn giao thông",
  "3TrafficLights2": "3 đèn giao thông (viền)",
  "4TrafficLights": "4 đèn giao thông",
  "3Arrows": "3 mũi tên màu",
  "3ArrowsGray": "3 mũi tên xám",
  "4Arrows": "4 mũi tên màu",
  "5Arrows": "5 mũi tên màu",
  "3Triangles": "3 tam giác",
  "3Symbols": "3 ký hiệu (khoanh tròn)",
  "3Symbols2": "3 ký hiệu",
  "3Signs": "3 biển báo",
  "3Flags": "3 lá cờ",
  "3Stars": "3 ngôi sao",
  "4Rating": "4 mức cột",
  "5Rating": "5 mức cột",
  "5Quarters": "5 phần tư",
  "5Boxes": "5 ô vuông",
  "4RedToBlack": "4 vòng đỏ → đen",
  "4ArrowsGray": "4 mũi tên xám",
  "5ArrowsGray": "5 mũi tên xám",
};
/** Mốc mặc định của Excel: phần trăm chia đều (0, 33, 67 / 0, 25, 50, 75 / 0, 20, 40, 60, 80). */
export function defaultIconCfvo(n: number): CfValue[] {
  return Array.from({ length: n }, (_, i) => ({ type: "percent" as const, value: Math.round((i * 100) / n) }));
}

/** Percentile kiểu Excel (PERCENTILE.INC) trên mảng đã sắp xếp. */
function percentileOf(sorted: number[], p: number): number {
  if (!sorted.length) return 0;
  const x = (Math.min(100, Math.max(0, p)) / 100) * (sorted.length - 1);
  const lo = Math.floor(x);
  const hi = Math.ceil(x);
  return sorted[lo] + (sorted[hi] - sorted[lo]) * (x - lo);
}
/** Giá trị số của một mốc trên tập số đã sắp xếp. */
export function cfvoNumber(cv: CfValue, sorted: number[]): number {
  const min = sorted[0] ?? 0;
  const max = sorted[sorted.length - 1] ?? 0;
  const val = typeof cv.value === "number" ? cv.value : Number(String(cv.value ?? "").replace(/^=/, ""));
  switch (cv.type) {
    case "min":
      return min;
    case "max":
      return max;
    case "autoMin":
      return Math.min(0, min);
    case "autoMax":
      return Math.max(0, max);
    case "percent":
      return min + ((max - min) * (Number.isFinite(val) ? val : 0)) / 100;
    case "percentile":
      return percentileOf(sorted, Number.isFinite(val) ? val : 50);
    default:
      // num / formula: chỉ hằng số mới tính được ở đây; công thức khác → NaN (bỏ mốc).
      return Number.isFinite(val) ? val : NaN;
  }
}

/** Chỉ số biểu tượng (0 = thấp nhất) theo các mốc; null khi không áp được. */
export function iconIndex(ic: CfIconSet, v: number, sorted: number[]): number | null {
  const n = ICON_SETS[ic.set]?.length ?? 3;
  const cfvo = ic.cfvo.length === n ? ic.cfvo : defaultIconCfvo(n);
  let idx = 0;
  for (let i = 1; i < n; i++) {
    const t = cfvoNumber(cfvo[i], sorted);
    if (Number.isNaN(t)) continue;
    if (cfvo[i].gte === false ? v > t : v >= t) idx = i;
  }
  return ic.reverse ? n - 1 - idx : idx;
}

export interface CfBar {
  /** Vị trí bắt đầu và độ rộng thanh (tỉ lệ 0..1 độ rộng ô). */
  start: number;
  width: number;
  color: string;
  gradient: boolean;
  border?: string;
  /** Vị trí trục (0..1) khi có giá trị âm. */
  axis?: number;
  axisColor?: string;
}

/** Hình học thanh dữ liệu cho giá trị v (Excel 2010: trục tự động khi có số âm). */
export function dataBarGeometry(b: NonNullable<CfRule["bar"]>, v: number, sorted: number[]): CfBar | null {
  let lo = cfvoNumber(b.min, sorted);
  let hi = cfvoNumber(b.max, sorted);
  if (!Number.isFinite(lo) || !Number.isFinite(hi)) return null;
  if (hi < lo) [lo, hi] = [hi, lo];
  const x = Math.min(hi, Math.max(lo, v));
  const neg = v < 0;
  const color = neg && b.negColor ? b.negColor : b.color;
  const border = b.border ? (neg && b.negColor ? b.negColor : b.borderColor ?? b.color) : undefined;
  const geo = (start: number, width: number, axis?: number): CfBar => ({ start, width: Math.max(0, width), color, gradient: b.gradient, ...(border ? { border } : {}), ...(axis !== undefined ? { axis, axisColor: b.axisColor ?? "#000000" } : {}) });
  if (b.axis === "middle") {
    const m = Math.max(Math.abs(lo), Math.abs(hi)) || 1;
    const w = (Math.abs(x) / m) * 0.5;
    return neg ? geo(0.5 - w, w, 0.5) : geo(0.5, w, 0.5);
  }
  if (b.axis === "auto" && lo < 0 && hi > 0) {
    const axis = -lo / (hi - lo);
    const w = Math.abs(x) / (hi - lo);
    return neg ? geo(axis - w, w, axis) : geo(axis, w, axis);
  }
  if (b.axis === "auto" && lo < 0 && hi <= 0) {
    // Toàn số âm: trục ở mép phải, thanh mọc sang trái — đối xứng với trường hợp toàn số dương.
    const span = hi - lo;
    const w = span === 0 ? 1 : (hi - x) / span;
    return geo(1 - Math.max(w, 0.02), Math.max(w, 0.02), 1);
  }
  // Không có trục (hoặc mọi giá trị cùng dấu): thanh từ mép trái theo tỉ lệ trong [lo, hi].
  const span = hi - lo;
  const w = span === 0 ? 1 : (x - lo) / span;
  return geo(0, Math.max(w, 0.02));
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
      const cfvo = r.scaleCfvo?.length === cols.length ? writeCfvo(r.scaleCfvo) : cols.length >= 3 ? [{ type: "min" }, { type: "percentile", value: 50 }, { type: "max" }] : [{ type: "min" }, { type: "max" }];
      return { type: "colorScale", priority, cfvo, color: cols.map((c) => argb(c)) };
    }
    case "dataBar": {
      const b = r.bar ?? DEFAULT_BAR;
      // Giữ thuộc tính gốc không mô hình hóa (minLength, x14Id…), ghi đè phần sửa được.
      const raw = (r.raw && (r.raw as { type?: string }).type === "dataBar" ? { ...(r.raw as Record<string, unknown>) } : {}) as Record<string, unknown>;
      // x14Id cũ: ExcelJS ghi tham chiếu nhưng không ghi lại khối x14 tương ứng → để ExcelJS tạo id mới.
      for (const k of ["borderColor", "negativeFillColor", "axisColor", "negativeBorderColor", "x14Id"]) delete raw[k];
      return {
        ...raw,
        type: "dataBar",
        priority,
        cfvo: writeCfvo([b.min, b.max]),
        color: argb(b.color),
        gradient: b.gradient,
        border: !!b.border,
        ...(b.border ? { borderColor: argb(b.borderColor ?? b.color) } : {}),
        negativeBarColorSameAsPositive: !b.negColor,
        ...(b.negColor ? { negativeFillColor: argb(b.negColor) } : {}),
        negativeBarBorderColorSameAsPositive: true,
        axisPosition: b.axis,
        ...(b.axisColor ? { axisColor: argb(b.axisColor) } : b.axis !== "none" ? { axisColor: { argb: "FF000000" } } : {}),
        direction: b.direction ?? "leftToRight",
        ...(b.hideValue ? { showValue: false } : {}),
      };
    }
    case "iconSet": {
      const ic = r.icons ?? { set: "3TrafficLights1", cfvo: [] };
      const n = ICON_SETS[ic.set]?.length ?? 3;
      const cfvo = ic.cfvo.length === n ? ic.cfvo : defaultIconCfvo(n);
      return { type: "iconSet", priority, iconSet: ic.set, cfvo: writeCfvo(cfvo), reverse: !!ic.reverse, showValue: !ic.hideValue };
    }
    default:
      return { type: "cellIs", operator: OPS[r.kind], priority, formulae: r.values.map(fv), style };
  }
}

/** Ghi toàn bộ quy tắc của model vào worksheet (thay thế quy tắc cũ). */
export function writeCondFormats(ws: ExcelJS.Worksheet, rules: CfRule[]) {
  const w = ws as unknown as { conditionalFormattings: unknown[]; addConditionalFormatting(cf: { ref: string; rules: unknown[] }): void };
  w.conditionalFormattings = [];
  assignPriorities(rules);
  rules.forEach((r) => w.addConditionalFormatting({ ref: r.ref, rules: [toExcelRule(r, r.priority!)] }));
}

/* ---------- Đánh giá để hiển thị ---------- */

export interface CfStyle {
  fill?: string;
  color?: string;
  bold?: boolean;
  bar?: CfBar;
  icon?: { set: string; index: number };
  /** Chỉ hiện thanh/biểu tượng, ẩn giá trị. */
  hideValue?: boolean;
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
    if (["scale2", "scale3", "top", "bottom", "dataBar", "iconSet"].includes(rule.kind)) eachCell(sheet, rs, (cell) => typeof cell.v === "number" && nums.push(cell.v));
    if (rule.kind === "dup" || rule.kind === "unique") eachCell(sheet, rs, (cell) => { const t = formatValue(cell).toLowerCase(); if (t) counts.set(t, (counts.get(t) ?? 0) + 1); });
    nums.sort((x, y) => x - y);
    let threshold = 0;
    if (rule.kind === "top" || rule.kind === "bottom") {
      // Như Excel: N% → lấy phần nguyên (ít nhất 1 mục).
      const n = Math.max(1, rule.percent ? Math.floor((nums.length * Number(rule.values[0] ?? 10)) / 100) : Number(rule.values[0] ?? 10));
      threshold = rule.kind === "top" ? nums[Math.max(0, nums.length - n)] : nums[Math.min(nums.length - 1, n - 1)];
    }
    return { rule, rs, nums, counts, threshold, min: nums[0], max: nums[nums.length - 1], mid: percentileOf(nums, 50) };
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
        case "dataBar": {
          if (typeof v !== "number" || !p.nums.length) break;
          const g = dataBarGeometry(rule.bar ?? DEFAULT_BAR, v, p.nums);
          if (g) {
            out ??= {};
            out.bar ??= g;
            if (rule.bar?.hideValue) out.hideValue = true;
          }
          if (g && rule.stopIfTrue) return out;
          continue;
        }
        case "iconSet": {
          if (typeof v !== "number" || !p.nums.length || !rule.icons) break;
          const idx = iconIndex(rule.icons, v, p.nums);
          if (idx !== null) {
            out ??= {};
            out.icon ??= { set: rule.icons.set, index: idx };
            if (rule.icons.hideValue) out.hideValue = true;
          }
          if (idx !== null && rule.stopIfTrue) return out;
          continue;
        }
        case "scale2": case "scale3": {
          if (typeof v !== "number" || !p.nums.length) break;
          const cols = rule.colors?.length ? rule.colors : rule.kind === "scale3" ? ["#F8696B", "#FFEB84", "#63BE7B"] : ["#F8696B", "#63BE7B"];
          if (rule.scaleCfvo?.length === cols.length) {
            const ts = rule.scaleCfvo.map((cv) => cfvoNumber(cv, p.nums));
            if (ts.some((t) => !Number.isFinite(t))) break;
            const clamp = (t: number) => Math.min(1, Math.max(0, t));
            if (cols.length >= 3) scale = v <= ts[1] ? lerp(cols[0], cols[1], ts[1] === ts[0] ? 1 : clamp((v - ts[0]) / (ts[1] - ts[0]))) : lerp(cols[1], cols[2], ts[2] === ts[1] ? 1 : clamp((v - ts[1]) / (ts[2] - ts[1])));
            else scale = lerp(cols[0], cols[1], ts[1] === ts[0] ? 1 : clamp((v - ts[0]) / (ts[1] - ts[0])));
            break;
          }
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
      if (rule.stopIfTrue) break;
    }
    return out;
  };
}

/** Dời tham chiếu quy tắc khi chèn/xóa hàng cột (mỗi vùng co/giãn như công thức). */
export function cfRefLabel(r: CfRule): string {
  if (r.kind === "iconSet" && r.icons) return `${CF_LABEL.iconSet}: ${ICON_SET_LABEL[r.icons.set] ?? r.icons.set} · ${r.ref}`;
  return `${CF_LABEL[r.kind]}${r.values.length ? `: ${r.values.join(" – ")}` : ""} · ${r.ref}`;
}

