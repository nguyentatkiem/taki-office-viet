import { isAmbiguousDate, parseDate, parseNumber } from "@taki/vn-tools";
import { adapterById } from "./adapters";
import type { FileConfig, NormalizedRow, OrderStatus, RawTable, RowError } from "./types";
import { minorDigits } from "./types";

/** FNV-1a 32 bit — fingerprint ổn định của nội dung dòng. */
export function fnv1a(s: string): string {
  let h = 0x811c9dc5;
  for (let i = 0; i < s.length; i++) {
    h ^= s.charCodeAt(i);
    h = Math.imul(h, 0x01000193) >>> 0;
  }
  return h.toString(16).padStart(8, "0");
}

const pad = (n: number) => String(n).padStart(2, "0");
const iso = (d: Date) => `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`;

/** Ngày → yyyy-mm-dd. Nhận Date (XLSX), "dd/mm/yyyy [hh:mm]", "yyyy-mm-dd[ T]hh:mm:ss", serial Excel. */
export function toIsoDate(v: string | number | Date | null, policy: "dmy" | "mdy"): { ok: true; value: string } | { ok: false; reason: string } {
  if (v === null || v === "") return { ok: false, reason: "empty" };
  if (v instanceof Date) return isNaN(v.getTime()) ? { ok: false, reason: "invalidDate" } : { ok: true, value: iso(v) };
  if (typeof v === "number") {
    if (v > 20000 && v < 80000) return { ok: true, value: iso(new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 86400000)) };
    return { ok: false, reason: "invalidDate" };
  }
  const s = v.trim().replace(/\s+\d{1,2}:\d{2}(:\d{2})?(\s*(am|pm))?$/i, "").replace(/T.*$/, "");
  const r = parseDate(s, policy);
  return r.ok ? { ok: true, value: iso(r.value) } : { ok: false, reason: r.reason };
}

/** Số tiền → số nguyên đơn vị nhỏ nhất. VND ưu tiên kiểu Việt Nam (1.250.000), ngoại tệ ưu tiên kiểu quốc tế (12.50). */
export function toMinor(v: string | number | Date | null, currency: string): { ok: true; value: number } | { ok: false; reason: string } {
  if (v === null || v === "") return { ok: true, value: 0 };
  const d = minorDigits(currency);
  if (typeof v === "number") return Number.isFinite(v) ? { ok: true, value: Math.round(v * 10 ** d) } : { ok: false, reason: "number" };
  if (v instanceof Date) return { ok: false, reason: "number" };
  const s = v.replace(/[A-Za-z₫$€¥]+/g, "").trim();
  if (!s) return { ok: true, value: 0 };
  const order: ("vi" | "en")[] = d === 0 ? ["vi", "en"] : ["en", "vi"];
  for (const p of order) {
    const r = parseNumber(s, p);
    if (r.ok) return { ok: true, value: Math.round(r.value * 10 ** d) };
  }
  return { ok: false, reason: "number" };
}

/** Phân loại trạng thái đơn theo từ khóa (Việt/Anh). */
export function classifyStatus(raw: string): OrderStatus {
  const s = raw.trim().toLowerCase();
  if (!s) return "unknown";
  if (/(hủy|huỷ|cancel|trả hàng|hoàn trả toàn bộ|returned)/.test(s)) return "cancelled";
  if (/(hoàn thành|đã giao|đã nhận|completed|delivered|settled|đã quyết toán|đã thanh toán)/.test(s)) return "completed";
  if (/(chờ|đang|vận chuyển|chuẩn bị|pending|shipping|shipped|in transit|to ship|processing|awaiting)/.test(s)) return "pending";
  return "unknown";
}

export interface ApplyResult {
  rows: NormalizedRow[];
  errors: RowError[];
  /** Số giá trị ngày có hai cách hiểu (03/04/26) — UI phải yêu cầu xác nhận chính sách ngày. */
  ambiguousDates: number;
}

/** Chuẩn hóa các dòng của một tệp theo cấu hình đã xác nhận. Dòng thiếu cột bắt buộc → lỗi dòng, không đưa vào đối soát. */
export function applyMapping(table: RawTable, cfg: FileConfig): ApplyResult {
  const adapter = adapterById(cfg.schemaId);
  const m = cfg.mapping;
  const rows: NormalizedRow[] = [];
  const errors: RowError[] = [];
  let ambiguousDates = 0;
  // Ngày mơ hồ chỉ tính khi cột không có giá trị nào chứng minh thứ tự (ví dụ 28/01/2026 chỉ hợp lệ theo dd/mm).
  const dateCols = [m.orderDate, m.settleDate].filter((i): i is number => i !== undefined);
  const evident = new Set<number>();
  for (const ci of dateCols) {
    for (const r of table.rows) {
      const v = r.cells[ci];
      if (typeof v !== "string") continue;
      const d = v.trim().split(/\s+/)[0];
      if (parseDate(d, "dmy").ok !== parseDate(d, "mdy").ok) {
        evident.add(ci);
        break;
      }
    }
  }
  const col = (cells: RawTable["rows"][number]["cells"], i: number | undefined) => (i === undefined ? null : (cells[i] ?? null));
  const str = (v: string | number | Date | null) => (v === null ? "" : v instanceof Date ? iso(v) : String(v).trim());
  for (const r of table.rows) {
    const source = { fileId: table.fileId, fileName: table.fileName, sheet: table.sheet, lineNo: r.lineNo };
    const raw: Record<string, string> = {};
    table.header.forEach((h, i) => (raw[h || `Cột ${i + 1}`] = str(r.cells[i] ?? null)));
    const err = (field: string, value: string, reason: string) => errors.push({ source, field, value, reason });
    // Mã đơn luôn là chuỗi (giữ số 0 đầu, không thành số mũ).
    let orderId = str(col(r.cells, m.orderId));
    if (typeof col(r.cells, m.orderId) === "number") orderId = BigInt(Math.round(col(r.cells, m.orderId) as number)).toString();
    if (!orderId) {
      err("orderId", "", "Thiếu mã đơn");
      continue;
    }
    const currency = (str(col(r.cells, m.currency)) || cfg.currency || "VND").toUpperCase();
    const shop = str(col(r.cells, m.shop)) || cfg.shop || "(mặc định)";
    let bad = false;
    const money = (field: string, i: number | undefined) => {
      const v = col(r.cells, i);
      const x = toMinor(v, currency);
      if (!x.ok) {
        err(field, str(v), "Số tiền không hợp lệ");
        bad = true;
        return 0;
      }
      return x.value;
    };
    const date = (field: string, i: number | undefined, required: boolean) => {
      const v = col(r.cells, i);
      if (typeof v === "string" && i !== undefined && !evident.has(i) && isAmbiguousDate(v.trim().split(/\s+/)[0])) ambiguousDates++;
      const x = toIsoDate(v, cfg.datePolicy);
      if (!x.ok) {
        if (required || (v !== null && v !== "")) {
          err(field, str(v), x.reason === "empty" ? "Thiếu ngày" : "Ngày không hợp lệ");
          bad = true;
        }
        return null;
      }
      return x.value;
    };
    const feeCols = m.fee ?? [];
    let fees = 0;
    for (const fi of feeCols) {
      const f = money("fee", fi);
      // Phí luôn là chi phí (âm). Tệp có thể ghi dương hoặc âm tùy sàn; khoản dương ở sàn ghi phí âm là điều chỉnh/hoàn phí.
      if (adapter?.feesPositiveAreCosts === false && f > 0) fees += f;
      else fees -= Math.abs(f);
    }
    const statusRaw = str(col(r.cells, m.status));
    const refund = Math.abs(money("refund", m.refund));
    let row: NormalizedRow;
    if (cfg.role === "orders") {
      const amount = money("orderAmount", m.orderAmount);
      const od = date("orderDate", m.orderDate, true);
      if (bad) continue;
      row = { source, channel: cfg.channel, role: "orders", shop, orderId, kind: "order", amount, refund, fees, payout: null, currency, date: od, orderDate: od, status: classifyStatus(statusRaw), raw, fingerprint: "" };
    } else {
      const paid = m.paidAmount !== undefined ? money("paidAmount", m.paidAmount) : null;
      const payout = m.payout !== undefined ? money("payout", m.payout) : null;
      const sd = date("settleDate", m.settleDate, true);
      const od = date("orderDate", m.orderDate, false);
      if (bad) continue;
      // Thiếu số đã thanh toán gộp → suy từ thực nhận − phí.
      const amount = paid ?? (payout !== null ? payout - fees : 0);
      const kind = amount === 0 && fees !== 0 ? "fee" : refund > 0 && amount === 0 ? "refund" : "order";
      row = { source, channel: cfg.channel, role: "settlement", shop, orderId, kind, amount, refund, fees, payout, currency, date: sd, orderDate: od, status: "completed", raw, fingerprint: "" };
    }
    row.fingerprint = fnv1a([cfg.channel, cfg.role, orderId, ...Object.values(raw)].join("\u0001"));
    rows.push(row);
  }
  return { rows, errors, ambiguousDates };
}
