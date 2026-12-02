import type { Channel, Kpis, LineStatus, NormalizedRow, ReconLine, ReconOptions, ReconResult, ReviewItem, RowError, Totals } from "./types";
import { LINE_STATUSES } from "./types";

const inPeriod = (d: string | null, p: ReconOptions["period"]) => !!d && d >= p.from && d <= p.to;
const DEFAULT_SHOP = "(mặc định)";
/** Đơn đã hủy — kể cả khi bị chuyển sang "Lệch" vì vẫn có tiền quyết toán. */
export const isCancelled = (l: ReconLine) => l.cancelled === true || l.status === "Đã hủy";
const fmtDate = (d: string | null) => (d ? `${d.slice(8, 10)}/${d.slice(5, 7)}/${d.slice(0, 4)}` : "?");

export interface ReconInput {
  rows: NormalizedRow[];
  errors?: RowError[];
  files?: ReconResult["files"];
}

/**
 * Đối soát theo quy tắc VN-06:
 * - Khóa: kênh + mã đơn (chuỗi); shop dùng để phân biệt khi cùng mã đơn ở nhiều shop.
 * - Trùng hoàn toàn (cùng nguồn + fingerprint) → loại, đưa vào "Dòng cần kiểm tra". Cùng mã đơn nhưng nội dung khác ở tệp đơn hàng → chưa chắc → "Cần kiểm tra".
 * - Chênh lệch = đã quyết toán trong kỳ − kỳ vọng (giá trị đơn − hoàn), chỉ khi cùng kỳ, cùng nguồn (kênh) và cùng loại tiền.
 * - Thiếu một vế → diff = null ("Chưa đủ dữ liệu" hoặc "Chờ quyết toán" theo trạng thái khai báo), không bao giờ coi là 0.
 */
export function reconcile(input: ReconInput, opts: ReconOptions): ReconResult {
  const review: ReviewItem[] = [];
  const wantCh = opts.channels?.length ? new Set(opts.channels) : null;
  const wantShop = opts.shops?.length ? new Set(opts.shops) : null;
  // Lọc shop áp dụng SAU khi ghép: quyết toán phải được ghép với đơn của đúng shop trước, kể cả khi người dùng chỉ xem một shop.
  const keepShop = (shop: string) => !wantShop || wantShop.has(shop);
  const flag = (r: NormalizedRow, reason: string, shop = r.shop) => {
    if (keepShop(shop)) review.push({ reason, shop, orderId: r.orderId, channel: r.channel, source: r.source, raw: r.raw });
  };
  const rows = input.rows.filter((r) => !wantCh || wantCh.has(r.channel));
  /** Shop của dòng quyết toán chỉ có nghĩa khi tệp có cột shop hoặc người dùng nhập shop cho tệp. */
  const shopKnown = (r: NormalizedRow) => r.shop !== DEFAULT_SHOP && r.shop !== "";

  // 1) Trùng hoàn toàn. Khóa gồm tệp nguồn: cùng nội dung ở hai tệp khác nhau = nhập trùng → loại.
  //    Hai dòng giống hệt trong CÙNG một tệp vẫn được tính (có thể là hai giao dịch thật), chỉ gắn cờ — trừ khi trùng mã giao dịch nguồn
  //    (tệp đơn hàng: mã đơn là mã giao dịch; tệp quyết toán: cột "Mã giao dịch" nếu có).
  const seen = new Map<string, NormalizedRow>();
  const unique: NormalizedRow[] = [];
  const txnOf = (r: NormalizedRow) => (r.role === "orders" ? r.orderId : r.txnId);
  for (const r of rows) {
    const k = `${r.channel}|${r.role}|${r.fingerprint}`;
    const first = seen.get(k);
    if (first) {
      const sameFile = first.source.fileId === r.source.fileId;
      if (!sameFile || (txnOf(r) && txnOf(r) === txnOf(first))) {
        flag(r, `Dòng trùng hoàn toàn với dòng ${first.source.lineNo} (${first.source.fileName}) — đã loại khỏi tính toán`);
        continue;
      }
      flag(r, `Dòng giống hệt dòng ${first.source.lineNo} trong cùng tệp (không có mã giao dịch chung) — vẫn tính, cần kiểm tra`);
    } else seen.set(k, r);
    unique.push(r);
  }

  // 2) Gom đơn hàng; cùng mã đơn + shop nhưng khác nội dung → cần kiểm tra
  const orders = new Map<string, NormalizedRow[]>();
  for (const r of unique.filter((x) => x.role === "orders")) {
    const k = `${r.channel}|${r.shop}|${r.orderId}`;
    orders.set(k, [...(orders.get(k) ?? []), r]);
  }
  const byChannelId = new Map<string, string[]>();
  const shopOfKey = (k: string) => orders.get(k)![0].shop;
  for (const [k, g] of orders) {
    const ck = `${g[0].channel}|${g[0].orderId}`;
    byChannelId.set(ck, [...(byChannelId.get(ck) ?? []), k]);
  }

  // 3) Gán dòng quyết toán cho đơn (trên toàn bộ shop)
  const settleOf = new Map<string, NormalizedRow[]>();
  const orphans = new Map<string, NormalizedRow[]>();
  for (const s of unique.filter((x) => x.role === "settlement")) {
    const cands = byChannelId.get(`${s.channel}|${s.orderId}`) ?? [];
    let key: string | undefined;
    if (shopKnown(s)) {
      // Quyết toán có shop: chỉ ghép với đơn cùng shop.
      key = cands.find((k) => shopOfKey(k) === s.shop);
      if (!key && cands.length) flag(s, `Mã đơn chỉ có ở shop khác (${cands.map((k) => shopOfKey(k)).join(", ")}), không ghép với dòng quyết toán của shop ${s.shop}`);
    } else if (cands.length === 1) key = cands[0];
    else if (cands.length > 1) {
      const shops = cands.map((k) => shopOfKey(k));
      if (shops.some(keepShop)) review.push({ reason: "Mã đơn có ở nhiều shop, không xác định được dòng quyết toán thuộc shop nào", shop: shops.join(", "), orderId: s.orderId, channel: s.channel, source: s.source, raw: s.raw });
      continue;
    }
    if (key) settleOf.set(key, [...(settleOf.get(key) ?? []), s]);
    else {
      const ok = `${s.channel}|${s.shop}|${s.orderId}`;
      orphans.set(ok, [...(orphans.get(ok) ?? []), s]);
    }
  }

  const lines: ReconLine[] = [];
  for (const [key, group] of orders) {
    const o = group[0];
    if (!keepShop(o.shop)) continue;
    const settles = settleOf.get(key) ?? [];
    if (!inPeriod(o.orderDate, opts.period)) {
      for (const s of settles.filter((x) => inPeriod(x.date, opts.period))) flag(s, `Quyết toán trong kỳ cho đơn đặt ngoài kỳ (${fmtDate(o.orderDate)}) — không tính vào kỳ này`, o.shop);
      continue;
    }
    const sources = [...group.map((g) => g.source), ...settles.map((s) => s.source)];
    const line: ReconLine = { key, orderId: o.orderId, channel: o.channel, shop: o.shop, orderDate: o.orderDate, currency: o.currency, orderAmount: o.amount, refund: 0, expected: null, settled: null, fees: 0, net: null, diff: null, status: "Chưa đủ dữ liệu", note: "", sources };
    lines.push(line);
    if (group.length > 1) {
      line.status = "Cần kiểm tra";
      line.note = `Mã đơn xuất hiện ${group.length} lần với nội dung khác nhau`;
      line.orderAmount = null;
      for (const g of group) flag(g, line.note);
      continue;
    }
    const inP = settles.filter((s) => inPeriod(s.date, opts.period));
    const later = settles.filter((s) => s.date && s.date > opts.period.to);
    const earlier = settles.filter((s) => s.date && s.date < opts.period.from);
    for (const s of earlier) flag(s, `Ngày quyết toán (${fmtDate(s.date)}) trước kỳ đối soát`, o.shop);
    const otherCur = inP.filter((s) => s.currency !== o.currency);
    if (otherCur.length) {
      line.status = "Cần kiểm tra";
      line.note = `Quyết toán bằng ${otherCur[0].currency}, đơn bằng ${o.currency} — không so sánh khác đơn vị tiền`;
      for (const s of otherCur) flag(s, line.note, o.shop);
      continue;
    }
    const settleRefund = inP.reduce((a, s) => a + s.refund, 0);
    line.refund = o.refund || settleRefund;
    line.fees = o.fees + inP.reduce((a, s) => a + s.fees, 0);
    if (o.status === "cancelled") {
      line.cancelled = true;
      line.expected = 0;
      line.status = "Đã hủy";
      line.note = "Đơn đã hủy";
      if (inP.length) {
        line.settled = inP.reduce((a, s) => a + s.amount, 0);
        line.diff = line.settled;
        line.net = line.settled + line.fees;
        if (line.settled !== 0) {
          line.status = "Lệch";
          line.note = "Đơn đã hủy nhưng vẫn có tiền quyết toán";
        }
      }
      continue;
    }
    line.expected = o.amount - line.refund;
    if (!inP.length) {
      if (later.length) {
        line.status = "Chờ quyết toán";
        line.note = `Quyết toán ngày ${fmtDate(later[0].date)} (ngoài kỳ)`;
      } else if (o.status === "pending") {
        line.status = "Chờ quyết toán";
        line.note = "Đơn đang xử lý, chưa có quyết toán";
      } else {
        line.status = "Chưa đủ dữ liệu";
        line.note = o.status === "completed" ? "Đơn đã hoàn thành nhưng chưa có dòng quyết toán" : "Không có dòng quyết toán";
      }
      continue;
    }
    line.settled = inP.reduce((a, s) => a + s.amount, 0);
    const payouts = inP.map((s) => s.payout);
    line.net = payouts.every((p) => p !== null) ? (payouts as number[]).reduce((a, b) => a + b, 0) : line.settled + line.fees;
    line.diff = line.settled - line.expected;
    line.status = line.diff === 0 ? "Khớp" : "Lệch";
    if (line.refund && line.refund < o.amount) line.note = "Hoàn tiền một phần";
    if (later.length) line.note = [line.note, `Còn quyết toán ngày ${fmtDate(later[0].date)} ngoài kỳ`].filter(Boolean).join(" · ");
  }

  // 4) Quyết toán không có đơn → thiếu vế kỳ vọng
  for (const [, group] of orphans) {
    const inP = group.filter((s) => inPeriod(s.date, opts.period));
    if (!inP.length) continue;
    const s = inP[0];
    if (!keepShop(s.shop)) continue;
    const settled = inP.reduce((a, x) => a + x.amount, 0);
    const fees = inP.reduce((a, x) => a + x.fees, 0);
    lines.push({ key: `${s.channel}|${shopKnown(s) ? s.shop : "?"}|${s.orderId}`, orderId: s.orderId, channel: s.channel, shop: s.shop, orderDate: s.orderDate, currency: s.currency, orderAmount: null, refund: inP.reduce((a, x) => a + x.refund, 0), expected: null, settled, fees, net: settled + fees, diff: null, status: "Chưa đủ dữ liệu", note: "Có quyết toán nhưng không có dòng đơn hàng", sources: inP.map((x) => x.source) });
  }

  lines.sort((a, b) => (a.orderDate ?? "").localeCompare(b.orderDate ?? "") || a.orderId.localeCompare(b.orderId));
  for (const l of lines)
    if (l.currency !== opts.currency && l.status !== "Cần kiểm tra") {
      l.status = "Cần kiểm tra";
      l.note = [l.note, `Đơn vị tiền ${l.currency} — không cộng vào tổng ${opts.currency}`].filter(Boolean).join(" · ");
    }

  const totals = computeTotals(lines, opts.currency);
  const kpis = computeKpis(lines, opts);
  return { options: structuredClone(opts), lines, review, kpis, totals, files: input.files ?? [], errors: input.errors ?? [], createdAt: new Date().toISOString() };
}

/** Tổng = cộng đúng các dòng chi tiết cùng loại tiền đối soát (bảng tổng khớp dòng chi tiết). */
export function computeTotals(lines: ReconLine[], currency: string): Totals {
  const t: Totals = { orderAmount: 0, refund: 0, expected: 0, settled: 0, fees: 0, net: 0, diff: 0 };
  for (const l of lines.filter((x) => x.currency === currency)) {
    t.orderAmount += l.orderAmount ?? 0;
    t.refund += l.refund;
    t.expected += l.expected ?? 0;
    t.settled += l.settled ?? 0;
    t.fees += l.fees;
    t.net += l.net ?? 0;
    t.diff += l.diff ?? 0;
  }
  return t;
}

export function computeKpis(lines: ReconLine[], opts: ReconOptions): Kpis {
  const L = lines.filter((x) => x.currency === opts.currency);
  const counts = Object.fromEntries(LINE_STATUSES.map((s) => [s, 0])) as Record<LineStatus, number>;
  for (const l of lines) counts[l.status]++;
  const sum = (f: (l: ReconLine) => number) => L.reduce((a, l) => a + f(l), 0);
  const net = sum((l) => l.net ?? 0);
  const costsOk = !!opts.costs && opts.costs.confirmed && Number.isFinite(opts.costs.amount);
  return {
    orderRevenue: sum((l) => (isCancelled(l) ? 0 : l.orderAmount ?? 0)),
    paid: sum((l) => l.settled ?? 0),
    refundsAndCancels: sum((l) => (isCancelled(l) ? l.orderAmount ?? 0 : l.refund)),
    fees: -sum((l) => l.fees),
    diff: sum((l) => l.diff ?? 0),
    net,
    profit: costsOk ? net - opts.costs!.amount : null,
    profitNote: costsOk ? "Lợi nhuận = Thực nhận − Chi phí đã nhập" : "Chưa tính lợi nhuận: cần nhập đủ chi phí và xác nhận quy tắc",
    counts,
  };
}

export function channelsOf(rows: NormalizedRow[]): Channel[] {
  return [...new Set(rows.map((r) => r.channel))];
}
export function shopsOf(rows: NormalizedRow[]): string[] {
  return [...new Set(rows.filter((r) => r.role === "orders").map((r) => r.shop))].sort();
}
