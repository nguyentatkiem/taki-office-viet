// Hồi quy cho các lỗi do review phát hiện (đối soát). Dữ liệu hư cấu.
import ExcelJS from "exceljs";
import { describe, expect, it } from "vitest";
import { applyMapping, buildReportPptx, detectSchema, exportWorkbook, readTable, reconcile, toMinor, type FileConfig, type NormalizedRow } from "@taki/recon";

const enc = (s: string) => new TextEncoder().encode(s);
async function load(name: string, csv: string, fileId = name) {
  const t = await readTable(enc(csv), name, { fileId });
  const b = detectSchema(t.header, name).best!;
  const cfg: FileConfig = { schemaId: b.schemaId, schemaVersion: b.schemaVersion, channel: b.channel, role: b.role, mapping: b.mapping, currency: "VND", shop: "", datePolicy: "dmy" };
  return applyMapping(t, cfg);
}
const period = { from: "2026-01-01", to: "2026-01-31" };

describe("toMinor — tiền VND không bao giờ tự nhân/chia", () => {
  it.each([
    ["1.250.000", 1250000],
    ["1,250,000", 1250000],
    ["250,000", 250000],
    ["12,500", 12500],
    ["1 250 000", 1250000],
    ["₫1.250.000", 1250000],
    ["VND 250,000", 250000],
    ["(50.000)", -50000],
    ["−50.000", -50000],
    ["-", 0],
    ["—", 0],
    ["1.250.000,00", 1250000],
  ])("VND %s → %d", (s, v) => expect(toMinor(s, "VND")).toEqual({ ok: true, value: v }));
  it.each(["12,5", "0,5", "12.5", "1,250,000.50", "1250000.5"])("VND %s → mơ hồ", (s) => expect(toMinor(s, "VND")).toEqual({ ok: false, reason: "ambiguous" }));
  it("số thực không nguyên ở cột VND → mơ hồ", () => expect(toMinor(12.5, "VND").ok).toBe(false));
  it.each([
    ["12.50", 1250],
    ["1,250.00", 125000],
    ["1.250,00", 125000],
    ["$12.50", 1250],
  ])("USD %s → %d", (s, v) => expect(toMinor(s, "USD")).toEqual({ ok: true, value: v }));
  it("USD một dấu + 3 chữ số là mơ hồ", () => expect(toMinor("1,250", "USD").ok).toBe(false));
  it("số mơ hồ → dòng lỗi cần kiểm tra, không vào đối soát", async () => {
    const r = await load("shopee-don-hang.csv", "Mã đơn hàng;Ngày đặt hàng;Trạng thái đơn hàng;Tổng giá trị đơn hàng\nX1;01/01/2026;Hoàn thành;12,5\n");
    expect(r.rows).toHaveLength(0);
    expect(r.errors[0].reason).toContain("mơ hồ");
  });
});

const ORD = `Mã đơn hàng;Tên shop;Ngày đặt hàng;Trạng thái đơn hàng;Tổng giá trị đơn hàng;Số tiền hoàn
A1;Shop A;01/01/2026;Hoàn thành;100.000;0
A1;Shop B;02/01/2026;Hoàn thành;200.000;0
C1;Shop A;03/01/2026;Đã hủy;300.000;0
D1;Shop A;04/01/2026;Hoàn thành;400.000;-
`;
const SET = `Mã đơn hàng;Tên shop;Ngày quyết toán;Số tiền đã thanh toán;Phí cố định;Số tiền thực nhận
A1;Shop A;05/01/2026;100.000;1.000;99.000
A1;Shop B;05/01/2026;200.000;2.000;198.000
C1;Shop A;06/01/2026;300.000;0;300.000
D1;Shop A;06/01/2026;400.000;-;400.000
`;

describe("đối soát — shop, hủy, trùng", () => {
  it("dấu '-' ở cột tùy chọn = trống, không làm mất dòng", async () => {
    const o = await load("shopee-don-hang.csv", ORD);
    const s = await load("shopee-doanh-thu.csv", SET);
    expect(o.errors).toEqual([]);
    expect(s.errors).toEqual([]);
    expect(o.rows.find((r) => r.orderId === "D1")!.refund).toBe(0);
  });
  it("lọc shop: quyết toán Shop B không bị ghép vào đơn Shop A", async () => {
    const rows = [...(await load("shopee-don-hang.csv", ORD)).rows, ...(await load("shopee-doanh-thu.csv", SET)).rows];
    const res = reconcile({ rows }, { period, currency: "VND", shops: ["Shop A"] });
    const a1 = res.lines.find((l) => l.orderId === "A1")!;
    expect([a1.shop, a1.settled, a1.diff, a1.status]).toEqual(["Shop A", 100000, 0, "Khớp"]);
    expect(res.lines.every((l) => l.shop === "Shop A")).toBe(true);
  });
  it("quyết toán có shop không khớp đơn chỉ có ở shop khác → không ghép", async () => {
    const o = await load("shopee-don-hang.csv", "Mã đơn hàng;Tên shop;Ngày đặt hàng;Trạng thái đơn hàng;Tổng giá trị đơn hàng\nZ1;Shop A;01/01/2026;Hoàn thành;100.000\n");
    const s = await load("shopee-doanh-thu.csv", "Mã đơn hàng;Tên shop;Ngày quyết toán;Số tiền đã thanh toán;Số tiền thực nhận\nZ1;Shop B;05/01/2026;100.000;100.000\n");
    const res = reconcile({ rows: [...o.rows, ...s.rows] }, { period, currency: "VND" });
    const za = res.lines.find((l) => l.orderId === "Z1" && l.shop === "Shop A")!;
    expect([za.settled, za.diff]).toEqual([null, null]);
    expect(res.review.some((r) => r.reason.includes("shop khác"))).toBe(true);
  });
  it("đơn hủy vẫn có tiền quyết toán: không tính doanh thu, tính vào hoàn/hủy", async () => {
    const rows = [...(await load("shopee-don-hang.csv", ORD)).rows, ...(await load("shopee-doanh-thu.csv", SET)).rows];
    const res = reconcile({ rows }, { period, currency: "VND" });
    const c1 = res.lines.find((l) => l.orderId === "C1")!;
    expect([c1.status, c1.cancelled]).toEqual(["Lệch", true]);
    expect(res.kpis.orderRevenue).toBe(100000 + 200000 + 400000);
    expect(res.kpis.refundsAndCancels).toBe(300000);
    const pptx = await buildReportPptx(res, {});
    expect(pptx.byteLength).toBeGreaterThan(1000);
  });
  const settleRow = (fileId: string, lineNo: number, txnId?: string): NormalizedRow => ({
    source: { fileId, fileName: fileId, lineNo },
    channel: "shopee",
    role: "settlement",
    shop: "(mặc định)",
    orderId: "F1",
    kind: "fee",
    amount: 0,
    refund: 0,
    fees: -5000,
    payout: null,
    currency: "VND",
    date: "2026-01-05",
    orderDate: null,
    status: "completed",
    raw: { a: "F1", b: "-5000" },
    fingerprint: "same",
    txnId,
  });
  const order: NormalizedRow = { ...settleRow("o.csv", 2), role: "orders", kind: "order", amount: 100000, fees: 0, orderDate: "2026-01-02", fingerprint: "o" };
  it("hai dòng giống hệt trong cùng tệp (không có mã giao dịch) → vẫn tính cả hai, gắn cờ", () => {
    const res = reconcile({ rows: [order, settleRow("s.csv", 2), settleRow("s.csv", 3)] }, { period, currency: "VND" });
    expect(res.lines[0].fees).toBe(-10000);
    expect(res.review.some((r) => r.reason.includes("vẫn tính"))).toBe(true);
  });
  it("cùng mã giao dịch trong cùng tệp, hoặc cùng nội dung ở hai tệp → loại", () => {
    const a = reconcile({ rows: [order, settleRow("s.csv", 2, "T1"), settleRow("s.csv", 3, "T1")] }, { period, currency: "VND" });
    expect(a.lines[0].fees).toBe(-5000);
    const b = reconcile({ rows: [order, settleRow("s1.csv", 2), settleRow("s2.csv", 2)] }, { period, currency: "VND" });
    expect(b.lines[0].fees).toBe(-5000);
    expect(b.review.some((r) => r.reason.includes("đã loại"))).toBe(true);
  });
});

describe("đọc tệp và xuất", () => {
  it("XLSX có dòng tiêu đề báo cáo phía trên → tìm đúng dòng tiêu đề", async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("Income");
    ws.addRow(["Báo cáo thu nhập — Shop hư cấu"]);
    ws.addRow(["Từ 01/01/2026 đến 31/01/2026"]);
    ws.addRow([]);
    ws.addRow(["Mã đơn hàng", "Ngày quyết toán", "Số tiền đã thanh toán", "Phí cố định", "Số tiền thực nhận"]);
    ws.addRow(["A1", new Date(Date.UTC(2026, 0, 5)), 100000, 1000, 99000]);
    const t = await readTable(new Uint8Array(await wb.xlsx.writeBuffer()), "shopee-income.xlsx");
    expect(t.header[0]).toBe("Mã đơn hàng");
    expect(t.headerLineNo).toBe(4);
    expect(t.rows).toHaveLength(1);
    const t2 = await readTable(new Uint8Array(await wb.xlsx.writeBuffer()), "shopee-income.xlsx", { headerRow: 1 });
    expect(t2.header[0]).toContain("Báo cáo");
  });
  it("CSV có dòng tiêu đề báo cáo phía trên", async () => {
    const t = await readTable(enc("Báo cáo đơn hàng\nMã đơn hàng;Ngày đặt hàng;Tổng giá trị đơn hàng\nX1;01/01/2026;1.000\n"), "x.csv");
    expect([t.header[0], t.headerLineNo, t.rows.length]).toEqual(["Mã đơn hàng", 2, 1]);
  });
  it("sheet Chi tiết: ngày đặt là ngày Excel thật, định dạng dd/mm/yyyy", async () => {
    const rows = [...(await load("shopee-don-hang.csv", ORD)).rows, ...(await load("shopee-doanh-thu.csv", SET)).rows];
    const out = await exportWorkbook(reconcile({ rows }, { period, currency: "VND" }));
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(out.buffer as ArrayBuffer);
    const c = wb.getWorksheet("Chi tiết")!.getRow(2).getCell(4);
    expect(c.value).toBeInstanceOf(Date);
    expect((c.value as Date).toISOString().slice(0, 10)).toBe("2026-01-01");
    expect(c.numFmt).toBe("dd/mm/yyyy");
  });
});
