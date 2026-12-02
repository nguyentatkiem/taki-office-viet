import type { CellModel, CellValue } from "./model";

/** Định dạng số có sẵn trên thanh công cụ (VN-02). */
export const NUM_FORMATS = {
  general: undefined as string | undefined,
  number: "#,##0",
  number2: "#,##0.00",
  vnd: '#,##0 "₫"',
  percent: "0%",
  percent2: "0.00%",
  date: "dd/mm/yyyy",
  datetime: "dd/mm/yyyy hh:mm",
  text: "@",
};

const pad = (n: number, w = 2) => String(n).padStart(w, "0");

export function isDateFormat(fmt: string | undefined): boolean {
  if (!fmt) return false;
  const stripped = fmt.replace(/"[^"]*"/g, "").replace(/\[[^\]]*\]/g, "").replace(/\\./g, "");
  return /[dy]/i.test(stripped) || (/m/i.test(stripped) && /[hs]/i.test(stripped)) || /^m+[/.\-]/i.test(stripped);
}

/** Serial Excel (hệ 1900) → Date UTC. */
export function serialToDate(serial: number): Date {
  return new Date(Date.UTC(1899, 11, 30) + Math.round(serial * 86400000));
}
export function dateToSerial(d: Date): number {
  return (d.getTime() - Date.UTC(1899, 11, 30)) / 86400000;
}

/** Định dạng ngày ngắn dựng sẵn (numFmtId 14) hiển thị theo locale hệ thống → dd/mm/yyyy ở vi-VN. */
const LOCALE_SHORT_DATE = new Set(["mm-dd-yy", "m/d/yy", "m/d/yyyy", "mm/dd/yy", "mm/dd/yyyy", "m-d-yy"]);

function formatDate(d: Date, fmt: string): string {
  if (LOCALE_SHORT_DATE.has(fmt.toLowerCase())) fmt = "dd/mm/yyyy";
  const f = fmt.replace(/"[^"]*"/g, "").replace(/\[[^\]]*\]/g, "").replace(/\\/g, "").toLowerCase();
  const hasTime = /h/.test(f);
  const Y = d.getUTCFullYear(), M = d.getUTCMonth() + 1, D = d.getUTCDate();
  // Token hóa: yyyy/yy, mm (tháng hoặc phút), dd, hh, ss.
  let out = "";
  const re = /(yyyy|yy|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s|am\/pm|.)/g;
  const tokens = f.match(re) ?? [];
  tokens.forEach((tok, i) => {
    const prev = tokens.slice(0, i).reverse().find((x) => /^[a-z]/.test(x));
    const next = tokens.slice(i + 1).find((x) => /^[a-z]/.test(x));
    switch (tok) {
      case "yyyy": out += Y; break;
      case "yy": out += pad(Y % 100); break;
      case "dd": out += pad(D); break;
      case "d": out += D; break;
      case "dddd": case "ddd": out += ["CN", "T2", "T3", "T4", "T5", "T6", "T7"][d.getUTCDay()]; break;
      case "hh": out += pad(d.getUTCHours()); break;
      case "h": out += d.getUTCHours(); break;
      case "ss": out += pad(d.getUTCSeconds()); break;
      case "s": out += d.getUTCSeconds(); break;
      case "mmmm": case "mmm": out += `Tháng ${M}`; break;
      case "mm":
      case "m": {
        const minute = (prev && prev.startsWith("h")) || (next && next.startsWith("s"));
        const val = minute ? d.getUTCMinutes() : M;
        out += tok === "mm" ? pad(val) : val;
        break;
      }
      default: out += tok;
    }
  });
  if (!out.trim()) return hasTime ? `${pad(D)}/${pad(M)}/${Y} ${pad(d.getUTCHours())}:${pad(d.getUTCMinutes())}` : `${pad(D)}/${pad(M)}/${Y}`;
  return out;
}

function groupVN(intPart: string): string {
  return intPart.replace(/\B(?=(\d{3})+(?!\d))/g, ".");
}

/** Tách một phần mẫu thành: chữ trước · khối số · chữ sau (bỏ ngoặc kép, \x, _x, [$₫-42A]). */
function splitSection(section: string): { pre: string; core: string; post: string } {
  let pre = "", core = "", post = "";
  let phase: "pre" | "core" | "post" = "pre";
  const push = (t: string, isNum: boolean) => {
    if (isNum) {
      if (phase === "post") { core += post.replace(/[^#0.,%]/g, ""); post = ""; }
      phase = "core";
      core += t;
    } else if (phase === "pre") pre += t;
    else { phase = "post"; post += t; }
  };
  for (let i = 0; i < section.length; i++) {
    const ch = section[i];
    if (ch === '"') {
      const j = section.indexOf('"', i + 1);
      push(section.slice(i + 1, j < 0 ? undefined : j), false);
      i = j < 0 ? section.length : j;
    } else if (ch === "\\") { push(section[i + 1] ?? "", false); i++; }
    else if (ch === "_") { push(" ", false); i++; }
    else if (ch === "*") { i++; }
    else if (ch === "[") {
      const j = section.indexOf("]", i);
      const inner = section.slice(i + 1, j < 0 ? undefined : j);
      const cur = /^\$([^-]*)/.exec(inner);
      if (cur) push(cur[1], false);
      i = j < 0 ? section.length : j;
    } else if (/[#0?]/.test(ch) || ((ch === "," || ch === ".") && /[#0?]/.test(section[i + 1] ?? "") && (phase as string) !== "pre") || (ch === "%" && (phase as string) === "core")) push(ch, true);
    else if ((ch === "," || ch === ".") && (phase as string) === "core") push(ch, true);
    else push(ch, false);
  }
  return { pre, core, post };
}

/** Định dạng số theo mẫu (#,##0.00 / 0% / ₫) với dấu phân cách vi-VN. */
function formatNumber(n: number, fmt: string): string {
  if (!Number.isFinite(n)) return String(n);
  const sections = fmt.split(";");
  let section = sections[0];
  let neg = n < 0;
  if (n < 0 && sections[1]) { section = sections[1]; neg = false; }
  else if (n === 0 && sections[2]) section = sections[2];
  const { pre, core, post } = splitSection(section);
  // Phần định dạng chỉ có chữ (ví dụ "–" cho số 0): hiển thị nguyên văn, không kèm số.
  if (!/[0#?]/.test(core)) return pre + post;
  const pct = core.includes("%") || post.includes("%");
  const decMatch = /\.([0#?]+)/.exec(core);
  const decimals = decMatch ? decMatch[1].length : 0;
  const grouping = /[#0?],[#0?]/.test(core);
  let v = Math.abs(n);
  if (pct) v *= 100;
  const [i, d] = v.toFixed(decimals).split(".");
  let s = (grouping ? groupVN(i) : i) + (d ? "," + d : "");
  if (core.includes("%")) s += "%";
  return (neg ? "-" : "") + pre + s + post;
}

function formatGeneral(n: number): string {
  if (Number.isInteger(n) && Math.abs(n) < 1e15) return String(n);
  const s = Math.abs(n) >= 1e11 || (Math.abs(n) < 1e-9 && n !== 0) ? n.toExponential(5) : String(Number(n.toPrecision(10)));
  return s.replace(".", ",");
}

/** Chuỗi hiển thị của giá trị theo numFmt, locale vi-VN. */
export function formatCellValue(v: CellValue, numFmt?: string): string {
  if (v === null || v === undefined) return "";
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  if (v instanceof Date) return formatDate(v, numFmt && isDateFormat(numFmt) ? numFmt : "dd/mm/yyyy");
  if (typeof v === "string") return v;
  if (!numFmt || numFmt === "General" || numFmt === "@") return formatGeneral(v);
  if (isDateFormat(numFmt)) return formatDate(serialToDate(v), numFmt);
  return formatNumber(v, numFmt);
}

export function formatValue(cell: CellModel | undefined): string {
  if (!cell) return "";
  return formatCellValue(cell.v, cell.numFmt);
}

/** Nội dung hiển thị trên thanh công thức (giá trị nhập lại được). */
export function editText(cell: CellModel | undefined): string {
  if (!cell) return "";
  if (cell.f) return "=" + cell.f;
  const v = cell.v;
  if (v === null) return "";
  if (v instanceof Date) return formatCellValue(v, cell.numFmt && isDateFormat(cell.numFmt) ? cell.numFmt : "dd/mm/yyyy");
  if (typeof v === "number") {
    if (cell.numFmt && isDateFormat(cell.numFmt)) return formatCellValue(v, cell.numFmt);
    const s = String(v).replace(".", ",");
    return cell.numFmt?.includes("%") ? `${String(Number((v * 100).toPrecision(12))).replace(".", ",")}%` : s;
  }
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  return v;
}
