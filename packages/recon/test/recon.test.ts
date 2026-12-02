import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync, readdirSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import ExcelJS from "exceljs";
import { beforeAll, describe, expect, it } from "vitest";
import { applyMapping, buildReportPptx, detectSchema, exportWorkbook, readTable, reconcile, SHEET_NAMES, type FileConfig, type NormalizedRow, type ReconResult, type RowError } from "../src/index";

const dir = path.join(__dirname, "../../../taki/examples/recon");
const FILES = ["shopee-don-hang-2026-01.csv", "shopee-doanh-thu-da-quyet-toan-2026-01.csv", "tiktok-orders-2026-01.csv", "tiktok-settlement-2026-01.xlsx"];
const JAN = { from: "2026-01-01", to: "2026-01-31" };

async function load(names: string[]) {
  const rows: NormalizedRow[] = [];
  const errors: RowError[] = [];
  const files: ReconResult["files"] = [];
  for (const n of names) {
    const t = await readTable(new Uint8Array(readFileSync(path.join(dir, n))), n);
    const d = detectSchema(t.header, n);
    const b = d.best!;
    const cfg: FileConfig = { schemaId: b.schemaId, schemaVersion: b.schemaVersion, channel: b.channel, role: b.role, mapping: b.mapping, currency: "VND", shop: "", datePolicy: "dmy" };
    const r = applyMapping(t, cfg);
    rows.push(...r.rows);
    errors.push(...r.errors);
    files.push({ fileId: n, fileName: n, schemaId: b.schemaId, schemaVersion: b.schemaVersion, channel: b.channel, role: b.role, mapping: b.mapping, header: t.header, rows: t.rows.length, errors: r.errors.length });
  }
  return { rows, errors, files };
}

let result: ReconResult;
const line = (id: string) => result.lines.find((l) => l.orderId === id)!;

beforeAll(async () => {
  result = reconcile(await load(FILES), { period: JAN, currency: "VND" });
});

describe("nhận diện schema", () => {
  it("nhận đúng sàn và loại tệp cho 4 tệp mẫu", async () => {
    const got: string[] = [];
    for (const n of FILES) {
      const t = await readTable(new Uint8Array(readFileSync(path.join(dir, n))), n);
      got.push(detectSchema(t.header, n).best!.schemaId);
    }
    expect(got).toEqual(["shopee-orders", "shopee-income", "tiktok-orders", "tiktok-settlement"]);
  });
  it("thiếu cột bắt buộc → mơ hồ, mở màn mapping", () => {
    const d = detectSchema(["Mã đơn hàng", "Ghi chú"], "x.csv");
    expect(d.ambiguous).toBe(true);
    expect(d.reasons.join(" ")).toContain("Thiếu cột bắt buộc");
  });
});

describe("quy tắc đối soát", () => {
  it("FLOW-05: dự kiến 1.100.000, quyết toán 1.050.000 → −50.000", () => {
    const l = line("2601050002SP");
    expect([l.expected, l.settled, l.diff, l.status]).toEqual([1100000, 1050000, -50000, "Lệch"]);
  });
  it("khớp và phí: thực nhận = đã thanh toán + phí", () => {
    const l = line("2601010001SP");
    expect([l.diff, l.fees, l.net, l.status]).toEqual([0, -37500, 1212500, "Khớp"]);
  });
  it("hoàn một phần: kỳ vọng = giá trị − hoàn", () => {
    const l = line("2601080003SP");
    expect([l.expected, l.settled, l.diff, l.status]).toEqual([300000, 300000, 0, "Khớp"]);
    expect(l.note).toContain("Hoàn tiền một phần");
  });
  it("chuyển kỳ: quyết toán tháng sau → Chờ quyết toán, không có chênh lệch", () => {
    const l = line("2601280004SP");
    expect([l.status, l.diff, l.settled]).toEqual(["Chờ quyết toán", null, null]);
    expect(l.note).toContain("ngoài kỳ");
  });
  it("dòng trùng hoàn toàn bị loại và đưa vào kiểm tra", () => {
    const l = line("2601120005SP");
    expect([l.expected, l.diff, l.status]).toEqual([800000, 0, "Khớp"]);
    expect(result.review.some((r) => r.orderId === "2601120005SP" && r.reason.includes("trùng hoàn toàn"))).toBe(true);
  });
  it("phí ghi số âm vẫn là chi phí", () => {
    expect(line("2601150006SP").fees).toBe(-15000);
  });
  it("thiếu một vế: không đổi thành 0", () => {
    expect([line("2601200007SP").status, line("2601200007SP").diff]).toEqual(["Chờ quyết toán", null]);
    expect([line("2601220008SP").status, line("2601220008SP").diff]).toEqual(["Chưa đủ dữ liệu", null]);
    const orphan = line("579201119999");
    expect([orphan.status, orphan.expected, orphan.diff]).toEqual(["Chưa đủ dữ liệu", null, null]);
  });
  it("đơn hủy", () => {
    expect(line("2601230009SP").status).toBe("Đã hủy");
  });
  it("nhiều shop và mã có số 0 đầu giữ dạng chuỗi", () => {
    expect(line("2601100010SP").shop).toBe("Minh An Outlet");
    expect(line("0002601110SP").diff).toBe(0);
  });
  it("khác loại tiền: không so sánh, không cộng vào tổng VND", () => {
    const l = line("579201110002");
    expect(l.status).toBe("Cần kiểm tra");
    expect(l.currency).toBe("USD");
    expect(l.settled).toBe(1250);
  });
  it("TikTok XLSX: lệch −20.000", () => {
    expect(line("579201110003").diff).toBe(-20000);
    expect(line("579201110001").status).toBe("Khớp");
  });
  it("tổng bằng tổng các dòng chi tiết cùng loại tiền", () => {
    const vnd = result.lines.filter((l) => l.currency === "VND");
    expect(result.totals.diff).toBe(vnd.reduce((a, l) => a + (l.diff ?? 0), 0));
    expect(result.totals.settled).toBe(vnd.reduce((a, l) => a + (l.settled ?? 0), 0));
    expect(result.kpis.diff).toBe(-70000);
  });
  it("lọc theo shop", async () => {
    const r = reconcile(await load(FILES.slice(0, 2)), { period: JAN, currency: "VND", shops: ["Minh An Outlet"] });
    expect(r.lines.map((l) => l.orderId).sort()).toEqual(["0002601110SP", "2601100010SP"]);
  });
  it("lợi nhuận chỉ khi nhập chi phí và xác nhận quy tắc", async () => {
    const data = await load(FILES);
    expect(reconcile(data, { period: JAN, currency: "VND", costs: { amount: 1000000, confirmed: false } }).kpis.profit).toBeNull();
    const r = reconcile(data, { period: JAN, currency: "VND", costs: { amount: 1000000, confirmed: true } });
    expect(r.kpis.profit).toBe(r.kpis.net - 1000000);
  });
  it("cùng mã đơn khác nội dung → Cần kiểm tra", () => {
    const base = { source: { fileId: "a", fileName: "a.csv", lineNo: 2 }, channel: "shopee" as const, role: "orders" as const, shop: "S", orderId: "X1", kind: "order" as const, refund: 0, fees: 0, payout: null, currency: "VND", date: "2026-01-02", orderDate: "2026-01-02", status: "completed" as const, raw: {} };
    const r = reconcile({ rows: [{ ...base, amount: 100, fingerprint: "a" }, { ...base, amount: 200, fingerprint: "b", source: { ...base.source, lineNo: 3 } }] }, { period: JAN, currency: "VND" });
    expect(r.lines[0].status).toBe("Cần kiểm tra");
    expect(r.review.length).toBe(2);
  });
});

describe("ngày mơ hồ", () => {
  it("03/04/26 được đếm và đọc theo chính sách đã chọn", async () => {
    const n = "shopee-ngay-mo-ho.csv";
    const t = await readTable(new Uint8Array(readFileSync(path.join(dir, n))), n);
    const b = detectSchema(t.header, n).best!;
    const cfg = (p: "dmy" | "mdy"): FileConfig => ({ schemaId: b.schemaId, schemaVersion: 1, channel: b.channel, role: b.role, mapping: b.mapping, currency: "VND", shop: "", datePolicy: p });
    const a = applyMapping(t, cfg("dmy"));
    expect(a.ambiguousDates).toBe(1);
    expect(a.rows[0].orderDate).toBe("2026-04-03");
    expect(applyMapping(t, cfg("mdy")).rows[0].orderDate).toBe("2026-03-04");
  });
  it("dòng tiền sai → lỗi dòng có số dòng nguồn", async () => {
    const csv = "﻿Mã đơn hàng;Ngày đặt hàng;Tổng giá trị đơn hàng\r\nA1;01/01/2026;1.2.3\r\n";
    const t = await readTable(new TextEncoder().encode(csv), "shopee-loi.csv");
    const b = detectSchema(t.header, "shopee-loi.csv").best!;
    const r = applyMapping(t, { schemaId: b.schemaId, schemaVersion: 1, channel: b.channel, role: b.role, mapping: b.mapping, currency: "VND", shop: "", datePolicy: "dmy" });
    expect(r.rows.length).toBe(0);
    expect(r.errors[0]).toMatchObject({ field: "orderAmount", value: "1.2.3" });
    expect(r.errors[0].source.lineNo).toBe(2);
  });
});

describe("xuất", () => {
  it("XLSX có đúng bốn sheet, tổng khớp", async () => {
    const bytes = await exportWorkbook(result);
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer);
    expect(wb.worksheets.map((w) => w.name)).toEqual([...SHEET_NAMES]);
    const detail = wb.getWorksheet("Chi tiết")!;
    const last = detail.getRow(detail.rowCount);
    expect(last.getCell(12).value).toBe(-70000);
    expect(detail.getRow(2).getCell(15).value).toMatch(/\.csv:\d+|\.xlsx(\[.*\])?:\d+/);
    expect(wb.getWorksheet("Dòng cần kiểm tra")!.rowCount).toBeGreaterThan(1);
  });
  it("PPTX mở được bằng LibreOffice, có KPI và dòng nguồn", async () => {
    const bytes = await buildReportPptx(result, { profileName: "Công ty Minh An (mẫu)" });
    let hasSoffice = true;
    try {
      execFileSync("soffice", ["--version"], { stdio: "ignore" });
    } catch {
      hasSoffice = false;
    }
    expect(bytes.byteLength).toBeGreaterThan(10000);
    if (!hasSoffice) return;
    const d = mkdtempSync(path.join(os.tmpdir(), "recon-pptx-"));
    const f = path.join(d, "bao-cao.pptx");
    writeFileSync(f, bytes);
    execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${d}/lo`, "--convert-to", "pdf", "--outdir", d, f], { stdio: "ignore", timeout: 120000 });
    const pdf = readdirSync(d).find((n) => n.endsWith(".pdf"))!;
    const text = execFileSync("pdftotext", [path.join(d, pdf), "-"]).toString();
    expect(text).toContain("Nguồn:");
    expect(text).toContain("-70.000");
    expect(text).toContain("Chênh lệch");
  }, 180000);
});

describe("ngày mơ hồ theo cột", () => {
  it("cột có 28/01/2026 chứng minh dd/mm → không báo mơ hồ", async () => {
    const n = "shopee-don-hang-2026-01.csv";
    const t = await readTable(new Uint8Array(readFileSync(path.join(dir, n))), n);
    const b = detectSchema(t.header, n).best!;
    const r = applyMapping(t, { schemaId: b.schemaId, schemaVersion: 1, channel: b.channel, role: b.role, mapping: b.mapping, currency: "VND", shop: "", datePolicy: "dmy" });
    expect(r.ambiguousDates).toBe(0);
  });
});
