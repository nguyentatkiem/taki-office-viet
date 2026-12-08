import ExcelJS from "exceljs";
import { describe, expect, it } from "vitest";
import { key, loadXlsx, saveXlsx } from "../src/index";

async function reopen(bytes: Uint8Array) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer);
  return wb;
}
const bytesOf = async (wb: ExcelJS.Workbook) => new Uint8Array((await wb.xlsx.writeBuffer()) as ArrayBuffer);

/** Sổ có nhiều ô cùng một kiểu (cùng chỉ số s="…" trong tệp) — ExcelJS đọc chúng thành một đối tượng style dùng chung. */
async function sharedStyleBook() {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("Nhân viên");
  const border = { top: { style: "thin" }, bottom: { style: "thin" }, left: { style: "thin" }, right: { style: "thin" } } as ExcelJS.Borders;
  ["Nguyễn Văn An", "Trần Thị Bích", "Lê Hoàng Phúc", "Phạm Thu Hằng"].forEach((name, i) => {
    const a = ws.getCell(i + 1, 1);
    a.value = name;
    a.border = border;
    const b = ws.getCell(i + 1, 2);
    b.value = 1000000 * (i + 1);
    b.numFmt = "#,##0";
    b.border = border;
  });
  const bytes = await bytesOf(wb);
  // Điều kiện tiên quyết của hồi quy: sau khi đọc, các ô thật sự dùng chung đối tượng style.
  const check = await reopen(bytes);
  const s = check.getWorksheet("Nhân viên")!;
  expect(s.getCell("A1").style).toBe(s.getCell("A3").style);
  return bytes;
}

describe("đổi kiểu một ô không lan sang ô dùng chung kiểu (kiểm thử thủ công 07/12/2026)", () => {
  it("in đậm A2 chỉ làm A2 đậm", async () => {
    const { model, handle } = await loadXlsx(await sharedStyleBook());
    const sh = model.sheets[0];
    const a2 = sh.cells.get(key(1, 0))!;
    sh.cells.set(key(1, 0), { ...a2, style: { ...a2.style, bold: true }, styleChanged: true });
    const ws = (await reopen(await saveXlsx(model, handle))).getWorksheet("Nhân viên")!;
    expect(ws.getCell("A2").font?.bold).toBe(true);
    for (const ref of ["A1", "A3", "A4", "B1", "B2"]) expect(ws.getCell(ref).font?.bold ?? false, ref).toBe(false);
    // Kiểu khác của ô chưa sửa vẫn giữ nguyên.
    expect(ws.getCell("A3").border?.left?.style).toBe("thin");
    expect(ws.getCell("A2").border?.left?.style).toBe("thin");
  });

  it("đổi định dạng số của B2 chỉ đổi B2", async () => {
    const { model, handle } = await loadXlsx(await sharedStyleBook());
    const sh = model.sheets[0];
    const b2 = sh.cells.get(key(1, 1))!;
    sh.cells.set(key(1, 1), { ...b2, numFmt: '#,##0 "₫"' });
    const ws = (await reopen(await saveXlsx(model, handle))).getWorksheet("Nhân viên")!;
    expect(ws.getCell("B2").numFmt).toBe('#,##0 "₫"');
    for (const ref of ["B1", "B3", "B4"]) expect(ws.getCell(ref).numFmt, ref).toBe("#,##0");
  });
});

describe("cảnh báo ghi chú ô sẽ mất khi lưu", () => {
  it("tệp có ghi chú → commentsMayBeLost", async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("Doanh thu");
    ws.getCell("A1").value = 823000000;
    ws.getCell("A1").note = "Số liệu tạm tính, chờ kế toán xác nhận.";
    const { warnings } = await loadXlsx(await bytesOf(wb));
    expect(warnings).toContain("commentsMayBeLost");
  });
  it("tệp không có ghi chú → không cảnh báo", async () => {
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet("Doanh thu").getCell("A1").value = 1;
    const { warnings } = await loadXlsx(await bytesOf(wb));
    expect(warnings).not.toContain("commentsMayBeLost");
  });
});
