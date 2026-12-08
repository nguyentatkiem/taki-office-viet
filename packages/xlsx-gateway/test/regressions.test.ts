import ExcelJS from "exceljs";
import { describe, expect, it } from "vitest";
import { cloneWorkbook, csvToModel, deleteRows, insertRows, key, loadXlsx, recalc, saveXlsx, shiftFormula, sortRange, type CellModel, type WorkbookModel } from "../src/index";

const shift = (f: string, formulaSheet: string, targetSheet: string, at: number, delta: number, kind: "rows" | "cols" = "rows") => shiftFormula(f, { formulaSheet, targetSheet, kind, at, delta });

async function reopen(bytes: Uint8Array) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer);
  return wb;
}
const bytesOf = async (wb: ExcelJS.Workbook) => new Uint8Array((await wb.xlsx.writeBuffer()) as ArrayBuffer);

describe("shiftFormula — vùng tham chiếu (review #1, #2)", () => {
  it("vùng sang sheet khác dời cả hai đầu khi chèn hàng ở sheet đó", () => {
    expect(shift("VLOOKUP(A1,'Dữ liệu'!A2:D5,2,0)", "Tổng hợp", "Dữ liệu", 2, 1)).toBe("VLOOKUP(A1,'Dữ liệu'!A2:D6,2,0)");
    expect(shift("SUM('Dữ liệu'!D3:D4)", "Tổng hợp", "Dữ liệu", 1, 1)).toBe("SUM('Dữ liệu'!D4:D5)");
  });
  it("chèn/xóa ở sheet công thức không đụng vùng của sheet khác", () => {
    expect(shift("SUM(Data!B2:B10)", "Sum", "Sum", 0, 3)).toBe("SUM(Data!B2:B10)");
    expect(shift("'Dữ liệu'!A2:D5", "Tổng hợp", "Tổng hợp", 2, -1)).toBe("'Dữ liệu'!A2:D5");
  });
  it("xóa hàng đầu/cuối của vùng thì co vùng, không ra #REF!", () => {
    expect(shift("SUM(D2:D5)", "S", "S", 1, -1)).toBe("SUM(D2:D4)"); // xóa hàng 2
    expect(shift("SUM(D2:D5)", "S", "S", 4, -1)).toBe("SUM(D2:D4)"); // xóa hàng 5
    expect(shift("SUM(D2:D5)", "S", "S", 2, -1)).toBe("SUM(D2:D4)"); // xóa giữa
    expect(shift("SUM(D2:D5)", "S", "S", 1, -4)).toBe("SUM(#REF!)"); // xóa toàn bộ
    expect(shift("D3+1", "S", "S", 2, -1)).toBe("#REF!+1");
  });
  it("cột: vùng ngang co lại khi xóa cột", () => {
    expect(shift("SUM(B1:E1)", "S", "S", 1, -2, "cols")).toBe("SUM(B1:C1)");
    expect(shift("SUM($B$1:E1)", "S", "S", 0, 1, "cols")).toBe("SUM($C$1:F1)");
  });
  it("giá trị đúng sau khi xóa hàng đầu vùng", () => {
    const m: WorkbookModel = { activeSheet: 0, sheets: [] };
    const wb = { ...m };
    const s = { name: "S", state: "visible" as const, protected: false, cells: new Map<string, CellModel>(), rowCount: 20, colCount: 5, colWidths: {}, rowHeights: {}, frozen: { rows: 0, cols: 0 }, merges: [], ops: [] };
    [10000, 50000, 60000, 50000].forEach((v, i) => s.cells.set(key(i + 1, 3), { v, t: "n" }));
    s.cells.set(key(6, 3), { v: null, t: "n", f: "SUM(D2:D5)" });
    wb.sheets = [s];
    deleteRows(wb, s, 1, 1);
    recalc(wb);
    expect(s.cells.get(key(5, 3))?.f).toBe("SUM(D2:D4)");
    expect(s.cells.get(key(5, 3))?.v).toBe(160000);
  });
});

describe("sortRange dời công thức theo hàng (review #3)", () => {
  it("công thức tương đối đi theo hàng sau khi sắp xếp", () => {
    const s = { name: "S", state: "visible" as const, protected: false, cells: new Map<string, CellModel>(), rowCount: 20, colCount: 5, colWidths: {}, rowHeights: {}, frozen: { rows: 0, cols: 0 }, merges: [], ops: [] };
    const rows: [string, number, number][] = [["Táo", 2, 50000], ["Bưởi", 1, 50000], ["Cam", 3, 10000]];
    rows.forEach(([n, q, p], i) => {
      s.cells.set(key(i + 1, 0), { v: n, t: "s" });
      s.cells.set(key(i + 1, 1), { v: q, t: "n" });
      s.cells.set(key(i + 1, 2), { v: p, t: "n" });
      s.cells.set(key(i + 1, 3), { v: null, t: "n", f: `B${i + 2}*C${i + 2}` });
    });
    const wb: WorkbookModel = { activeSheet: 0, sheets: [s] };
    sortRange(s, { r1: 1, c1: 0, r2: 3, c2: 3 }, 0, "asc", false);
    recalc(wb);
    expect(s.cells.get(key(1, 0))?.v).toBe("Bưởi");
    expect(s.cells.get(key(1, 3))?.f).toBe("B2*C2");
    expect(s.cells.get(key(1, 3))?.v).toBe(50000);
    expect(s.cells.get(key(2, 3))?.v).toBe(30000); // Cam
    expect(s.cells.get(key(3, 3))?.v).toBe(100000); // Táo
  });
});

describe("lưu giữ ô không sửa (review #4)", () => {
  it("siêu liên kết và rich text của ô không sửa được giữ nguyên", async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("S");
    ws.getCell("A1").value = { text: "Trang chủ", hyperlink: "https://example.com/" };
    ws.getCell("A2").value = { richText: [{ text: "Đậm", font: { bold: true } }, { text: " thường" }] };
    ws.getCell("B1").value = 1;
    const { model, handle } = await loadXlsx(await bytesOf(wb));
    model.sheets[0].cells.set(key(0, 1), { v: 2, t: "n" }); // sửa ô khác
    const out = await reopen(await saveXlsx(model, handle));
    const a1 = out.getWorksheet("S")!.getCell("A1").value as { hyperlink?: string };
    expect(a1.hyperlink).toBe("https://example.com/");
    const a2 = out.getWorksheet("S")!.getCell("A2").value as { richText?: { font?: { bold?: boolean } }[] };
    expect(a2.richText?.[0]?.font?.bold).toBe(true);
    expect(out.getWorksheet("S")!.getCell("B1").value).toBe(2);
  });
  it("ô đã sửa thì ghi giá trị mới (không giữ liên kết cũ)", async () => {
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet("S").getCell("A1").value = { text: "Cũ", hyperlink: "https://example.com/" };
    const { model, handle } = await loadXlsx(await bytesOf(wb));
    model.sheets[0].cells.set(key(0, 0), { v: "Mới", t: "s" });
    const out = await reopen(await saveXlsx(model, handle));
    expect(out.getWorksheet("S")!.getCell("A1").value).toBe("Mới");
  });
});

describe("vùng gộp khi chèn/xóa hàng (review #5)", () => {
  it("chèn hàng phía trên dời vùng gộp và giữ sau khi lưu", async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("S");
    ws.getCell("A9").value = "Gộp";
    ws.mergeCells("A9:C9");
    ws.getCell("A1").value = "x";
    const { model, handle } = await loadXlsx(await bytesOf(wb));
    const s = model.sheets[0];
    insertRows(model, s, 2, 1);
    expect(s.merges).toEqual(["A10:C10"]);
    const out = await reopen(await saveXlsx(cloneWorkbook(model), handle));
    const m = (out.getWorksheet("S")!.model as unknown as { merges: string[] }).merges;
    expect(m).toEqual(["A10:C10"]);
    expect(out.getWorksheet("S")!.getCell("A10").value).toBe("Gộp");
  });
  it("xóa một hàng của vùng gộp nhiều hàng thì co lại; xóa hết thì bỏ", async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("S");
    ws.getCell("B2").value = "Khối";
    ws.mergeCells("B2:C4");
    ws.getCell("A7").value = "Dòng";
    ws.mergeCells("A7:B7");
    const { model, handle } = await loadXlsx(await bytesOf(wb));
    const s = model.sheets[0];
    deleteRows(model, s, 1, 1); // xóa hàng 2 (ô chính) → khối co B2:C3
    deleteRows(model, s, 5, 1); // xóa hàng 7 cũ (nay là 6) → bỏ A6:B6
    expect(s.merges).toEqual(["B2:C3"]);
    const out = await reopen(await saveXlsx(cloneWorkbook(model), handle));
    expect((out.getWorksheet("S")!.model as unknown as { merges: string[] }).merges).toEqual(["B2:C3"]);
  });
});

describe("tên định nghĩa và cache (review #6)", () => {
  it("=Tong tính theo tên định nghĩa", async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("Dữ liệu");
    [100000, 90000].forEach((v, i) => (ws.getCell(i + 1, 1).value = v));
    wb.definedNames.add("'Dữ liệu'!$A$1:$A$2", "Tong");
    ws.getCell("B1").value = { formula: "SUM(Tong)", result: 0 };
    ws.getCell("B2").value = { formula: "Tong2", result: 190000 } as ExcelJS.CellFormulaValue;
    const { model } = await loadXlsx(await bytesOf(wb));
    const s = model.sheets[0];
    expect(s.cells.get(key(0, 1))?.v).toBe(190000);
    // Tên không giải được: giữ cache của tệp, đánh dấu chưa tính lại thay vì ghi #NAME?
    expect(s.cells.get(key(1, 1))?.v).toBe(190000);
    expect(s.cells.get(key(1, 1))?.stale).toBe(true);
  });
});

describe("vòng tham chiếu chỉ báo ô trong vòng", () => {
  it("ô phụ thuộc vòng không bị liệt kê là vòng", () => {
    const s = { name: "S", state: "visible" as const, protected: false, cells: new Map<string, CellModel>(), rowCount: 20, colCount: 5, colWidths: {}, rowHeights: {}, frozen: { rows: 0, cols: 0 }, merges: [], ops: [] };
    s.cells.set(key(0, 0), { v: null, t: "n", f: "B1" });
    s.cells.set(key(0, 1), { v: null, t: "n", f: "A1" });
    s.cells.set(key(9, 0), { v: null, t: "n", f: "A1*2" });
    s.cells.set(key(9, 1), { v: null, t: "n", f: "1+1" });
    const r = recalc({ activeSheet: 0, sheets: [s] });
    expect(r.cycles.sort()).toEqual(["S!A1", "S!B1"]);
    expect(s.cells.get(key(9, 0))?.t).toBe("e"); // lỗi lan truyền
    expect(s.cells.get(key(9, 1))?.v).toBe(2);
  });
});

describe("công thức ngày có định dạng ngày", () => {
  it("=DATE(2026;1;15) hiển thị dạng ngày", () => {
    const s = { name: "S", state: "visible" as const, protected: false, cells: new Map<string, CellModel>(), rowCount: 20, colCount: 5, colWidths: {}, rowHeights: {}, frozen: { rows: 0, cols: 0 }, merges: [], ops: [] };
    s.cells.set(key(0, 0), { v: null, t: "n", f: "DATE(2026,1,15)" });
    s.cells.set(key(0, 1), { v: null, t: "n", f: "SUM(1,2)" });
    recalc({ activeSheet: 0, sheets: [s] });
    expect(s.cells.get(key(0, 0))?.numFmt).toBe("dd/mm/yyyy");
    expect(s.cells.get(key(0, 1))?.numFmt).toBeUndefined();
  });
});

describe("lưu không làm đổi model (review #13)", () => {
  it("saveXlsx trên cloneWorkbook giữ ops trong model đang sửa; lưu lặp lại cho cùng kết quả", async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("S");
    ws.getCell("A1").value = "a";
    ws.getCell("A2").value = "b";
    const orig = await bytesOf(wb);
    const { model } = await loadXlsx(orig);
    insertRows(model, model.sheets[0], 1, 1);
    const save = async () => {
      const base = (await loadXlsx(orig)).handle;
      return reopen(await saveXlsx(cloneWorkbook(model), base));
    };
    const a = await save();
    expect(model.sheets[0].ops.length).toBe(1);
    const b = await save();
    for (const x of [a, b]) {
      expect(x.getWorksheet("S")!.getCell("A1").value).toBe("a");
      expect(x.getWorksheet("S")!.getCell("A2").value).toBe(null);
      expect(x.getWorksheet("S")!.getCell("A3").value).toBe("b");
    }
  });
});

describe("CSV một cột giữ dòng trống, số dòng lỗi đúng", () => {
  it("dòng trống ở giữa là hàng trống; dòng lỗi báo đúng dòng nguồn dù có ô nhiều dòng", () => {
    const csv = 'Ghi chú;Số\r\n"dòng 1\r\ntiếp";1\r\n\r\nx;bad\r\n';
    const r = csvToModel(new TextEncoder().encode(csv), { schema: [{ name: "Ghi chú", type: "text" }, { name: "Số", type: "number" }] });
    expect(r.result.rejectedRows.map((x) => x.line)).toEqual([5]);
    const one = csvToModel(new TextEncoder().encode("Tên\na\n\nb\n"), { schema: [{ name: "Tên", type: "text" }] });
    const s = one.model.sheets[0];
    expect(s.cells.get(key(1, 0))?.v).toBe("a");
    expect(s.cells.get(key(2, 0))?.v ?? null).toBe(null);
    expect(s.cells.get(key(3, 0))?.v).toBe("b");
  });
});

describe("tên định nghĩa dời theo chèn hàng", () => {
  it("=Tong vẫn đúng sau khi chèn hàng vào vùng của tên", async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("Dữ liệu");
    [100000, 90000].forEach((v, i) => (ws.getCell(i + 1, 1).value = v));
    wb.definedNames.add("'Dữ liệu'!$A$1:$A$2", "Tong");
    ws.getCell("C1").value = { formula: "SUM(Tong)", result: 190000 };
    const { model } = await loadXlsx(await bytesOf(wb));
    insertRows(model, model.sheets[0], 0, 1);
    recalc(model);
    expect(model.names?.tong).toBe("'Dữ liệu'!$A$2:$A$3");
    expect(model.sheets[0].cells.get(key(1, 2))?.v).toBe(190000);
  });
});

describe("nhập CSV tự giãn cột", () => {
  it("cột chữ dài rộng hơn mặc định, cột ngắn giữ mặc định", async () => {
    const { csvToModel } = await import("../src/csv");
    const csv = "SKU;Tên hàng\r\n0010;Tai nghe chụp tai không dây chống ồn\r\n";
    const { model } = csvToModel(new TextEncoder().encode(csv), { hasHeader: true });
    const s = model.sheets[0];
    expect(s.colWidths[1]).toBeGreaterThan(200);
    expect(s.colWidths[0]).toBeUndefined();
  });
});

describe("INDEX trên vùng của trang tính khác", () => {
  it("trả giá trị của trang nguồn, không phải ô cùng địa chỉ ở trang đang tính", async () => {
    const { newSheet } = await import("../src/model");
    const data = newSheet("Đơn hàng");
    const names = ["Bàn", "Ghế", "Tủ", "Sofa"];
    names.forEach((n, i) => {
      data.cells.set(key(i + 1, 4), { v: n, t: "s" }); // E2:E5
      data.cells.set(key(i + 1, 10), { v: (i + 1) * 100 + (i === 2 ? 1000 : 0), t: "n" }); // K2:K5, max ở dòng 3
    });
    const sum = newSheet("Tổng hợp");
    sum.cells.set(key(4, 4), { v: "Ô trùng địa chỉ ở trang hiện tại", t: "s" }); // E5 của trang Tổng hợp
    const f = {
      a: "INDEX('Đơn hàng'!E2:E5,4)",
      b: "INDEX('Đơn hàng'!E2:E5,MATCH(MAX('Đơn hàng'!K2:K5),'Đơn hàng'!K2:K5,0))",
      c: "INDEX('Đơn hàng'!A2:K5,2,5)",
      d: "INDEX(E1:E5,5)",
      e: "SUM(INDEX('Đơn hàng'!K2:K5,0,1))",
    };
    Object.values(f).forEach((x, i) => sum.cells.set(key(10 + i, 0), { v: null, t: "n", f: x }));
    recalc({ activeSheet: 1, sheets: [data, sum] });
    const v = (i: number) => sum.cells.get(key(10 + i, 0))?.v;
    expect(v(0)).toBe("Sofa");
    expect(v(1)).toBe("Tủ");
    expect(v(2)).toBe("Ghế");
    expect(v(3)).toBe("Ô trùng địa chỉ ở trang hiện tại"); // vùng không ghi trang → trang hiện tại như cũ
    expect(v(4)).toBe(100 + 200 + 1300 + 400);
  });
});
