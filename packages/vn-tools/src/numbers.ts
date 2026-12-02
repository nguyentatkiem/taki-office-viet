/** Định dạng tiền/số/ngày kiểu Việt Nam (VN-02). */
const nf = new Intl.NumberFormat("vi-VN");

export function formatNumberVN(n: number, fractionDigits?: number): string {
  if (fractionDigits === undefined) return nf.format(n);
  return new Intl.NumberFormat("vi-VN", { minimumFractionDigits: fractionDigits, maximumFractionDigits: fractionDigits }).format(n);
}

export function formatVND(n: number): string {
  return `${nf.format(Math.round(n))} ₫`;
}

export function formatDateVN(d: Date): string {
  const dd = String(d.getUTCDate()).padStart(2, "0");
  const mm = String(d.getUTCMonth() + 1).padStart(2, "0");
  return `${dd}/${mm}/${d.getUTCFullYear()}`;
}

export type NumberPolicy = "vi" | "en";
export type DatePolicy = "dmy" | "mdy" | "ymd";

export type ParseResult<T> = { ok: true; value: T } | { ok: false; reason: string };

/**
 * Đọc số theo chính sách: "vi" = dấu chấm phân nhóm, dấu phẩy thập phân (1.234.567,89);
 * "en" = dấu phẩy phân nhóm, dấu chấm thập phân. Chấp nhận ký hiệu ₫/đ/VND và dấu âm/ngoặc.
 */
export function parseNumber(raw: string, policy: NumberPolicy = "vi"): ParseResult<number> {
  let s = raw.trim().replace(/ /g, " ");
  if (!s) return { ok: false, reason: "empty" };
  let neg = false;
  if (/^\(.*\)$/.test(s)) {
    neg = true;
    s = s.slice(1, -1).trim();
  }
  s = s.replace(/(₫|vnđ|vnd|đ|d)$/i, "").replace(/^(₫|vnd)/i, "").trim();
  if (s.startsWith("-")) {
    neg = !neg;
    s = s.slice(1).trim();
  } else if (s.startsWith("+")) s = s.slice(1).trim();
  let pct = false;
  if (s.endsWith("%")) {
    pct = true;
    s = s.slice(0, -1).trim();
  }
  s = s.replace(/ /g, "");
  const group = policy === "vi" ? "." : ",";
  const dec = policy === "vi" ? "," : ".";
  const groupRe = new RegExp(`^\\d{1,3}(\\${group}\\d{3})+(\\${dec}\\d+)?$`);
  const plainRe = new RegExp(`^\\d+(\\${dec}\\d+)?$`);
  if (!groupRe.test(s) && !plainRe.test(s)) return { ok: false, reason: "pattern" };
  const normalized = s.split(group).join("").replace(dec, ".");
  let v = Number(normalized);
  if (!Number.isFinite(v)) return { ok: false, reason: "nan" };
  if (pct) v = v / 100;
  return { ok: true, value: neg ? -v : v };
}

/** Số nguyên VND (đơn vị nhỏ nhất). Từ chối số lẻ. */
export function parseIntegerVND(raw: string, policy: NumberPolicy = "vi"): ParseResult<number> {
  const r = parseNumber(raw, policy);
  if (!r.ok) return r;
  if (!Number.isInteger(r.value)) return { ok: false, reason: "notInteger" };
  return r;
}

/** Ngày có kiểm tra hợp lệ (31/02 bị từ chối). Trả về Date UTC 00:00. */
export function parseDate(raw: string, policy: DatePolicy = "dmy"): ParseResult<Date> {
  const s = raw.trim();
  const m = /^(\d{1,4})[/.\-](\d{1,2})[/.\-](\d{1,4})$/.exec(s);
  if (!m) return { ok: false, reason: "pattern" };
  let y: number, mo: number, d: number;
  const a = Number(m[1]), b = Number(m[2]), c = Number(m[3]);
  if (m[1].length === 4) {
    [y, mo, d] = [a, b, c];
  } else if (policy === "mdy") {
    [mo, d, y] = [a, b, c];
  } else {
    [d, mo, y] = [a, b, c];
  }
  if (m[3].length === 2 && m[1].length !== 4) y = 2000 + y;
  if (mo < 1 || mo > 12 || d < 1 || d > 31) return { ok: false, reason: "range" };
  const dt = new Date(Date.UTC(y, mo - 1, d));
  if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== mo - 1 || dt.getUTCDate() !== d) return { ok: false, reason: "invalidDate" };
  return { ok: true, value: dt };
}

/** Ngày có hai cách hiểu (03/04/26): cả dmy và mdy đều hợp lệ và khác nhau. */
export function isAmbiguousDate(raw: string): boolean {
  const a = parseDate(raw, "dmy");
  const b = parseDate(raw, "mdy");
  return a.ok && b.ok && a.value.getTime() !== b.value.getTime();
}

/** Số mơ hồ như "1.234" (một nghìn hai trăm ba tư hay 1,234?). */
export function isAmbiguousNumber(raw: string): boolean {
  const a = parseNumber(raw, "vi");
  const b = parseNumber(raw, "en");
  return a.ok && b.ok && a.value !== b.value;
}

/** Chuyển Date sang serial Excel (hệ 1900). */
export function dateToExcelSerial(d: Date): number {
  return Math.round((d.getTime() - Date.UTC(1899, 11, 30)) / 86400000);
}
