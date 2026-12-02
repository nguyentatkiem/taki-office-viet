/** Kiểu dữ liệu đối soát VN-06/VN-07. Mọi số tiền là số nguyên theo đơn vị nhỏ nhất của loại tiền. */

export type Channel = "shopee" | "tiktok";
export type Role = "orders" | "settlement";
export type Kind = "order" | "fee" | "refund" | "adjustment";
export type OrderStatus = "pending" | "completed" | "cancelled" | "unknown";

export const CHANNEL_LABEL: Record<Channel, string> = { shopee: "Shopee", tiktok: "TikTok Shop" };

/** Trường logic mà adapter ánh xạ từ cột nguồn. */
export type Field =
  | "orderId"
  | "shop"
  | "orderDate"
  | "orderAmount"
  | "refund"
  | "status"
  | "currency"
  | "settleDate"
  | "paidAmount"
  | "payout"
  | "fee";

/** Ánh xạ trường → chỉ số cột (fee có thể nhiều cột). */
export type Mapping = Partial<Record<Exclude<Field, "fee">, number>> & { fee?: number[] };

export interface SourceRef {
  fileId: string;
  fileName: string;
  sheet?: string;
  /** Dòng trong tệp nguồn (1-based, như Excel/trình soạn văn bản hiển thị). */
  lineNo: number;
}

export interface RawTable {
  fileId: string;
  fileName: string;
  sheet?: string;
  header: string[];
  rows: { cells: (string | number | Date | null)[]; lineNo: number }[];
}

export type DatePolicy = "dmy" | "mdy";

/** Cấu hình một tệp sau khi phát hiện + người dùng xác nhận. */
export interface FileConfig {
  schemaId: string;
  schemaVersion: number;
  channel: Channel;
  role: Role;
  mapping: Mapping;
  /** Loại tiền mặc định khi tệp không có cột tiền tệ. */
  currency: string;
  /** Tên shop mặc định khi tệp không có cột shop. */
  shop: string;
  datePolicy: DatePolicy;
}

export interface NormalizedRow {
  source: SourceRef;
  channel: Channel;
  role: Role;
  shop: string;
  orderId: string;
  kind: Kind;
  /** Số tiền (đơn vị nhỏ nhất): giá trị đơn với orders; số đã thanh toán với settlement. */
  amount: number;
  refund: number;
  /** Tổng phí (âm = chi phí). */
  fees: number;
  /** Số thực nhận do sàn khai báo (nếu có). */
  payout: number | null;
  currency: string;
  /** yyyy-mm-dd: ngày đặt (orders) hoặc ngày quyết toán (settlement). */
  date: string | null;
  orderDate: string | null;
  status: OrderStatus;
  raw: Record<string, string>;
  /** Fingerprint nội dung (không gồm tệp): trùng ở hai tệp khác nhau = cùng dữ liệu nhập hai lần. */
  fingerprint: string;
  /** Mã giao dịch nguồn nếu tệp có cột này. */
  txnId?: string;
}

export interface RowError {
  source: SourceRef;
  field: string;
  value: string;
  reason: string;
}

export interface Period {
  /** yyyy-mm-dd, bao gồm cả hai đầu. */
  from: string;
  to: string;
}

export type LineStatus = "Khớp" | "Lệch" | "Chờ quyết toán" | "Chưa đủ dữ liệu" | "Cần kiểm tra" | "Đã hủy";
export const LINE_STATUSES: LineStatus[] = ["Khớp", "Lệch", "Chờ quyết toán", "Chưa đủ dữ liệu", "Cần kiểm tra", "Đã hủy"];

export interface ReconLine {
  key: string;
  orderId: string;
  channel: Channel;
  shop: string;
  orderDate: string | null;
  currency: string;
  /** Giá trị đơn (gốc). null khi không có dòng đơn hàng. */
  orderAmount: number | null;
  refund: number;
  /** Kỳ vọng = giá trị đơn − hoàn. */
  expected: number | null;
  /** Đã thanh toán trong kỳ. null khi chưa có dòng quyết toán trong kỳ. */
  settled: number | null;
  fees: number;
  net: number | null;
  /** Chênh lệch = đã quyết toán − kỳ vọng; null khi thiếu một vế (không bao giờ coi là 0). */
  diff: number | null;
  status: LineStatus;
  note: string;
  sources: SourceRef[];
  /** Đơn đã hủy (kể cả khi vẫn có tiền quyết toán và trạng thái là "Lệch"). */
  cancelled?: boolean;
}

export interface ReviewItem {
  reason: string;
  shop?: string;
  orderId: string;
  channel: Channel;
  source: SourceRef;
  raw: Record<string, string>;
}

export interface Kpis {
  orderRevenue: number;
  paid: number;
  refundsAndCancels: number;
  /** Phí sàn và dịch vụ (dương = chi phí). */
  fees: number;
  /** Tổng chênh lệch các dòng có đủ hai vế. */
  diff: number;
  net: number;
  /** Lợi nhuận: chỉ có khi đã nhập chi phí và xác nhận quy tắc. */
  profit: number | null;
  profitNote: string;
  counts: Record<LineStatus, number>;
}

export interface Totals {
  orderAmount: number;
  refund: number;
  expected: number;
  settled: number;
  fees: number;
  net: number;
  diff: number;
}

export interface ReconOptions {
  period: Period;
  currency: string;
  /** Rỗng = tất cả kênh/shop. */
  channels?: Channel[];
  shops?: string[];
  costs?: { amount: number; confirmed: boolean };
}

export interface ReconResult {
  options: ReconOptions;
  lines: ReconLine[];
  review: ReviewItem[];
  kpis: Kpis;
  totals: Totals;
  files: { fileId: string; fileName: string; schemaId: string; schemaVersion: number; channel: Channel; role: Role; mapping: Mapping; header: string[]; rows: number; errors: number }[];
  errors: RowError[];
  /** Thời điểm chốt kết quả (snapshot). */
  createdAt: string;
}

export const MINOR_DIGITS: Record<string, number> = { VND: 0, USD: 2, EUR: 2, CNY: 2, THB: 2, SGD: 2, JPY: 0, KRW: 0 };
export function minorDigits(currency: string): number {
  return MINOR_DIGITS[currency.toUpperCase()] ?? 2;
}
