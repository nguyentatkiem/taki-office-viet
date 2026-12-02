import { foldForSearch } from "@taki/vn-tools";
import type { Channel, Field, Mapping, Role } from "./types";

/**
 * Adapter theo sàn và loại tệp. QUAN TRỌNG: danh sách tên cột được xây dựng từ tệp mẫu hư cấu
 * (taki/examples/recon) và các tên cột thường gặp; CHƯA được đối chiếu với tệp xuất chính thức hiện hành
 * của Shopee/TikTok Shop. Người dùng luôn phải xác nhận ánh xạ cột trước khi đối soát.
 */
export interface Adapter {
  id: string;
  schemaVersion: number;
  channel: Channel;
  role: Role;
  label: string;
  required: Exclude<Field, "fee">[];
  /** Cần ít nhất một trong các trường này. */
  requiredAny?: Exclude<Field, "fee">[];
  synonyms: Partial<Record<Field, string[]>>;
  /** Cụm từ đặc trưng giúp phân biệt sàn. */
  markers: string[];
  /** Phí trong tệp ghi số dương nghĩa là chi phí. */
  feesPositiveAreCosts: boolean;
}

const COMMON: Partial<Record<Field, string[]>> = {
  orderId: ["mã đơn hàng", "mã đơn", "order id", "order sn", "order number", "mã vận đơn đơn hàng"],
  shop: ["tên shop", "shop", "cửa hàng", "shop name", "store", "seller"],
  orderDate: ["ngày đặt hàng", "ngày đặt", "thời gian đặt hàng", "order create time", "order creation date", "created time", "order date"],
  orderAmount: ["tổng giá trị đơn hàng", "giá trị đơn hàng", "tổng tiền", "tổng giá trị", "order amount", "order total", "total amount"],
  refund: ["số tiền hoàn", "tiền hoàn", "hoàn tiền", "refund amount", "refund"],
  status: ["trạng thái đơn hàng", "trạng thái", "order status", "status"],
  currency: ["tiền tệ", "loại tiền", "currency"],
  settleDate: ["ngày quyết toán", "ngày thanh toán", "ngày hoàn thành thanh toán", "settlement time", "settlement date", "payout date", "paid time"],
  paidAmount: ["số tiền đã thanh toán", "đã thanh toán", "người mua thanh toán", "tổng tiền đã thanh toán", "settlement amount", "paid amount", "gross settlement", "revenue"],
  payout: ["số tiền thực nhận", "thực nhận", "doanh thu đã quyết toán", "số tiền quyết toán", "payout amount", "net settlement", "total settlement amount", "net amount"],
  fee: ["phí cố định", "phí thanh toán", "phí dịch vụ", "phí giao dịch", "phí hoa hồng", "phí sàn", "commission fee", "transaction fee", "service fee", "platform fee", "fixed fee", "payment fee"],
};

function merge(extra: Partial<Record<Field, string[]>>): Partial<Record<Field, string[]>> {
  const out: Partial<Record<Field, string[]>> = {};
  for (const k of Object.keys({ ...COMMON, ...extra }) as Field[]) out[k] = [...(extra[k] ?? []), ...(COMMON[k] ?? [])];
  return out;
}

export const ADAPTERS: Adapter[] = [
  {
    id: "shopee-orders",
    schemaVersion: 1,
    channel: "shopee",
    role: "orders",
    label: "Shopee · Đơn hàng",
    required: ["orderId", "orderAmount", "orderDate"],
    synonyms: merge({ orderId: ["mã đơn hàng shopee"], orderAmount: ["tổng giá bán (sản phẩm)"] }),
    markers: ["shopee", "mã đơn hàng", "tổng giá trị đơn hàng", "người mua"],
    feesPositiveAreCosts: true,
  },
  {
    id: "shopee-income",
    schemaVersion: 1,
    channel: "shopee",
    role: "settlement",
    label: "Shopee · Doanh thu đã quyết toán",
    required: ["orderId", "settleDate"],
    requiredAny: ["paidAmount", "payout"],
    synonyms: merge({}),
    markers: ["shopee", "doanh thu đã quyết toán", "ngày quyết toán", "phí cố định"],
    feesPositiveAreCosts: true,
  },
  {
    id: "tiktok-orders",
    schemaVersion: 1,
    channel: "tiktok",
    role: "orders",
    label: "TikTok Shop · Đơn hàng",
    required: ["orderId", "orderAmount", "orderDate"],
    synonyms: merge({ orderAmount: ["order amount", "sku subtotal after discount"] }),
    markers: ["tiktok", "order create time", "order id", "order amount"],
    feesPositiveAreCosts: false,
  },
  {
    id: "tiktok-settlement",
    schemaVersion: 1,
    channel: "tiktok",
    role: "settlement",
    label: "TikTok Shop · Quyết toán",
    required: ["orderId", "settleDate"],
    requiredAny: ["paidAmount", "payout"],
    synonyms: merge({}),
    markers: ["tiktok", "settlement time", "total settlement amount", "transaction fee"],
    feesPositiveAreCosts: false,
  },
];

export function adapterById(id: string): Adapter | undefined {
  return ADAPTERS.find((a) => a.id === id);
}

const norm = (s: string) => foldForSearch(String(s ?? "")).replace(/[\s_:()\-./]+/g, " ").trim();

/** Ánh xạ cột tự động theo danh sách đồng nghĩa (khớp chính xác trước, sau đó khớp tiền tố). */
export function autoMap(header: string[], adapter: Adapter): Mapping {
  const H = header.map(norm);
  const used = new Set<number>();
  const mapping: Mapping = {};
  const find = (names: string[]) => {
    const ns = names.map(norm);
    let idx = H.findIndex((h, i) => !used.has(i) && ns.includes(h));
    if (idx < 0) idx = H.findIndex((h, i) => !used.has(i) && ns.some((n) => n.length >= 4 && (h.startsWith(n) || h.endsWith(n))));
    return idx;
  };
  const order: Field[] = ["orderId", "orderDate", "settleDate", "payout", "paidAmount", "orderAmount", "refund", "status", "currency", "shop"];
  for (const f of order) {
    const syn = adapter.synonyms[f];
    if (!syn) continue;
    const i = find(syn);
    if (i >= 0) {
      (mapping as Record<string, number>)[f] = i;
      used.add(i);
    }
  }
  const feeNames = (adapter.synonyms.fee ?? []).map(norm);
  const fees = H.map((h, i) => ({ h, i })).filter(({ h, i }) => !used.has(i) && feeNames.some((n) => h === n || h.includes(n) || (h.startsWith("phi ") && n.startsWith("phi "))));
  if (fees.length) mapping.fee = fees.map((f) => f.i);
  return mapping;
}

export function missingRequired(mapping: Mapping, adapter: Adapter): string[] {
  const miss: string[] = adapter.required.filter((f) => mapping[f] === undefined);
  if (adapter.requiredAny && !adapter.requiredAny.some((f) => mapping[f] !== undefined)) miss.push(adapter.requiredAny.join("|"));
  return miss;
}

export interface SchemaCandidate {
  schemaId: string;
  schemaVersion: number;
  channel: Channel;
  role: Role;
  label: string;
  confidence: number;
  mapping: Mapping;
  missing: string[];
}

export interface Detection {
  best: SchemaCandidate | null;
  candidates: SchemaCandidate[];
  /** true → phải mở màn hình mapping cho người dùng xác nhận. */
  ambiguous: boolean;
  reasons: string[];
}

/** Nhận diện schema từ dòng tiêu đề (và tên tệp làm gợi ý sàn). */
export function detectSchema(header: string[], fileName = ""): Detection {
  const H = header.map(norm).join(" | ") + " | " + norm(fileName);
  const candidates = ADAPTERS.map((a) => {
    const mapping = autoMap(header, a);
    const missing = missingRequired(mapping, a);
    const reqTotal = a.required.length + (a.requiredAny ? 1 : 0);
    const coverage = (reqTotal - missing.length) / reqTotal;
    const markers = a.markers.filter((m) => H.includes(norm(m))).length / a.markers.length;
    // Vai trò: tệp quyết toán có ngày quyết toán/thực nhận; tệp đơn hàng thì không.
    const settleish = mapping.settleDate !== undefined || mapping.payout !== undefined;
    const roleFit = (a.role === "settlement") === settleish ? 1 : 0;
    const confidence = Math.round((coverage * 0.6 + markers * 0.25 + roleFit * 0.15) * 100) / 100;
    return { schemaId: a.id, schemaVersion: a.schemaVersion, channel: a.channel, role: a.role, label: a.label, confidence, mapping, missing };
  }).sort((x, y) => y.confidence - x.confidence);
  const [b, second] = candidates;
  const reasons: string[] = [];
  if (!b || b.missing.length) reasons.push("Thiếu cột bắt buộc: " + (b?.missing.join(", ") ?? "?"));
  if (b && second && b.confidence - second.confidence < 0.1) reasons.push(`Không chắc sàn/loại tệp (${b.label} hay ${second.label})`);
  if (b && b.confidence < 0.75) reasons.push("Độ tin cậy nhận diện thấp");
  return { best: b ?? null, candidates, ambiguous: reasons.length > 0, reasons };
}

export const FIELD_LABEL: Record<Field, string> = {
  orderId: "Mã đơn hàng",
  shop: "Shop",
  orderDate: "Ngày đặt hàng",
  orderAmount: "Giá trị đơn",
  refund: "Số tiền hoàn",
  status: "Trạng thái",
  currency: "Loại tiền",
  settleDate: "Ngày quyết toán",
  paidAmount: "Đã thanh toán",
  payout: "Thực nhận",
  fee: "Phí sàn/dịch vụ",
};
