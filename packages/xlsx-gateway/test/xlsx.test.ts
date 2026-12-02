import ExcelJS from "exceljs";
import { describe, expect, it } from "vitest";
import {
  csvToModel,
  deleteRows,
  editText,
  formatCellValue,
  formatValue,
  insertRows,
  key,
  loadXlsx,
  modelSheetToCsv,
  newWorkbook,
  parseInput,
  readSummary,
  recalc,
  renameSheet,
  saveXlsx,
  shiftFormula,
  sortRange,
} from "../src/index";

async function fixture(): Promise<Uint8Array> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("Dữ liệu");
  ws.getCell("A1").value = "Mã";
  ws.getCell("A2").value = "00027";
  ws.getCell("B1").value = "Tiền";
  ws.getCell("B2").value = 1000;
  ws.getCell("B3").value = 2500;
  ws.getCell("B4").value = { formula: "SUM(B2:B3)", result: 0 } as ExcelJS.CellFormulaValue;
  ws.getCell("C1").value = "Đẹp";
  ws.getCell("C1").font = { bold: true, color: { argb: "FFFF0000" } };
  ws.getCell("C1").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFFF00" } };
  ws.getCell("D1").value = { formula: "FOOBAR(1)", result: 42 } as ExcelJS.CellFormulaValue;
  const hidden = wb.addWorksheet("Ẩn", { state: "hidden" });
  hidden.getCell("A1").value = "bí mật";
  const s3 = wb.addWorksheet("Tham chiếu");
  s3.getCell("A1").value = { formula: "'Dữ liệu'!B4*2", result: 0 } as ExcelJS.CellFormulaValue;
  wb.definedNames.add("'Dữ liệu'!$B$2:$B$3", "TienHang");
  return new Uint8Array((await wb.xlsx.writeBuffer()) as ArrayBuffer);
}

describe("xlsx round trip", () => {
  it("giữ kiểu, sheet ẩn, công thức, style ô chưa sửa", async () => {
    const { model, handle, warnings } = await loadXlsx(await fixture());
    const s = model.sheets[0];
    expect(s.cells.get(key(1, 0))).toMatchObject({ v: "00027", t: "s" });
    expect(s.cells.get(key(3, 1))).toMatchObject({ v: 3500, f: "SUM(B2:B3)" });
    expect(model.sheets[2].cells.get(key(0, 0))?.v).toBe(7000);
    // Hàm chưa hỗ trợ giữ cache và gắn stale.
    expect(s.cells.get(key(0, 3))).toMatchObject({ v: 42, stale: true });
    expect(warnings).toContain("staleFormulas");
    expect(model.sheets[1].state).toBe("hidden");

    // Sửa: đổi giá trị, đổi tên sheet → công thức tham chiếu được cập nhật.
    s.cells.set(key(2, 1), parseInput("4.000")!);
    renameSheet(model, s, "Bảng chính");
    recalc(model);
    expect(model.sheets[2].cells.get(key(0, 0))?.f).toBe("'Bảng chính'!B4*2");
    const out = await saveXlsx(model, handle);

    const re = await loadXlsx(out);
    expect(re.model.sheets.map((x) => x.name)).toEqual(["Bảng chính", "Ẩn", "Tham chiếu"]);
    expect(re.model.sheets[1].state).toBe("hidden");
    expect(re.model.sheets[1].cells.get(key(0, 0))?.v).toBe("bí mật");
    const s2 = re.model.sheets[0];
    expect(s2.cells.get(key(1, 0))).toMatchObject({ v: "00027", t: "s" });
    expect(s2.cells.get(key(3, 1))).toMatchObject({ v: 5000, f: "SUM(B2:B3)" });
    expect(re.model.sheets[2].cells.get(key(0, 0))?.v).toBe(10000);
    expect(s2.cells.get(key(0, 2))?.style).toMatchObject({ bold: true, color: "#FF0000", fill: "#FFFF00" });
    // Tên định nghĩa được giữ.
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(out.buffer as ArrayBuffer);
    expect(JSON.stringify(wb.definedNames.model)).toContain("TienHang");
  });

  it("chèn hàng dịch công thức và giữ style ô", async () => {
    const { model, handle } = await loadXlsx(await fixture());
    const s = model.sheets[0];
    insertRows(model, s, 0, 2);
    expect(s.cells.get(key(5, 1))?.f).toBe("SUM(B4:B5)");
    expect(model.sheets[2].cells.get(key(0, 0))?.f).toBe("'Dữ liệu'!B6*2");
    recalc(model);
    const re = await loadXlsx(await saveXlsx(model, handle));
    expect(re.model.sheets[0].cells.get(key(5, 1))?.v).toBe(3500);
    expect(re.model.sheets[0].cells.get(key(2, 2))?.style?.bold).toBe(true);
  });

  it("workbook mới lưu được", async () => {
    const m = newWorkbook();
    m.sheets[0].cells.set(key(0, 0), parseInput("=1+2")!);
    recalc(m);
    const re = await loadXlsx(await saveXlsx(m));
    expect(re.model.sheets[0].name).toBe("Trang tính 1");
    expect(re.model.sheets[0].cells.get(key(0, 0))?.v).toBe(3);
  });

  it("readSummary", async () => {
    const sum = await readSummary(await fixture());
    expect(sum.sheets[0]).toMatchObject({ name: "Dữ liệu", rows: 4, cols: 4 });
    expect(sum.sheets[0].sample[1][0]).toBe("00027");
  });
});

describe("công thức", () => {
  const wb = () => {
    const m = newWorkbook();
    const s = m.sheets[0];
    const set = (a: string, t: string) => {
      const c = a.charCodeAt(0) - 65;
      const r = Number(a.slice(1)) - 1;
      s.cells.set(key(r, c), parseInput(t)!);
    };
    return { m, s, set };
  };
  it("lỗi #DIV/0!, #REF!, #NAME?, vòng tham chiếu", () => {
    const { m, s, set } = wb();
    set("A1", "10");
    set("A2", "0");
    set("B1", "=A1/A2");
    set("B2", "=#REF!+1");
    set("B3", "=KHONGCO(1)");
    set("C1", "=C2+1");
    set("C2", "=C1+1");
    set("B4", "=IFERROR(A1/A2;0)".replace(";", ","));
    const r = recalc(m);
    expect(s.cells.get(key(0, 1))?.v).toBe("#DIV/0!");
    expect(s.cells.get(key(1, 1))?.v).toBe("#REF!");
    expect(s.cells.get(key(2, 1))?.v).toBe("#NAME?");
    expect(s.cells.get(key(0, 2))?.v).toBe("#REF!");
    expect(r.cycles.length).toBe(2);
    expect(s.cells.get(key(3, 1))?.v).toBe(0);
  });
  it("SUMIFS, COUNTIFS, MATCH, VLOOKUP, MAX", () => {
    const { m, s, set } = wb();
    set("A1", "Hà Nội"); set("B1", "100");
    set("A2", "HCM"); set("B2", "200");
    set("A3", "Hà Nội"); set("B3", "300");
    set("C1", '=SUMIFS(B1:B3,A1:A3,"Hà Nội")');
    set("C2", '=COUNTIFS(A1:A3,"Hà Nội",B1:B3,">150")');
    set("C3", '=MATCH("HCM",A1:A3,0)');
    set("C4", '=VLOOKUP("HCM",A1:B3,2,FALSE)');
    set("C5", "=MAX(B1:B3)-MIN(B1:B3)");
    set("C6", '=SUMIF(A1:A3,"Hà*",B1:B3)');
    recalc(m);
    expect([0, 1, 2, 3, 4, 5].map((r) => s.cells.get(key(r, 2))?.v)).toEqual([400, 1, 2, 200, 200, 400]);
  });
  it("SUM 10.000 dòng đủ nhanh, chuỗi phụ thuộc dài không tràn stack", () => {
    const { m, s } = wb();
    for (let r = 0; r < 10000; r++) s.cells.set(key(r, 0), { v: r + 1, t: "n" });
    for (let r = 0; r < 10000; r++) s.cells.set(key(r, 1), r === 0 ? { v: null, t: "n", f: "A1" } : { v: null, t: "n", f: `B${r}+A${r + 1}` });
    s.cells.set(key(0, 2), { v: null, t: "n", f: "SUM(A1:A10000)" });
    s.rowCount = 10050;
    const t0 = Date.now();
    recalc(m);
    expect(s.cells.get(key(0, 2))?.v).toBe(50005000);
    expect(s.cells.get(key(9999, 1))?.v).toBe(50005000);
    expect(Date.now() - t0).toBeLessThan(10000);
  });
  it("shiftFormula bỏ qua chuỗi và hàm LOG10", () => {
    expect(shiftFormula('LOG10(A5)&"A5"', { formulaSheet: "S", targetSheet: "S", kind: "rows", at: 2, delta: 1 })).toBe('LOG10(A6)&"A5"');
    expect(shiftFormula("SUM(A1:A3)", { formulaSheet: "S", targetSheet: "S", kind: "rows", at: 1, delta: -1 })).toBe("SUM(A1:A2)");
    expect(shiftFormula("A2*2+Khac!A5", { formulaSheet: "S", targetSheet: "S", kind: "rows", at: 1, delta: -1 })).toBe("#REF!*2+Khac!A5");
  });
});

describe("nhập liệu và định dạng vi-VN", () => {
  it("parseInput", () => {
    expect(parseInput("00027")).toMatchObject({ v: "00027", t: "s" });
    expect(parseInput("1.250.000")).toMatchObject({ v: 1250000, t: "n", numFmt: "#,##0" });
    expect(parseInput("12,5%")).toMatchObject({ v: 0.125, numFmt: "0%" });
    expect((parseInput("04/05/2026")!.v as Date).toISOString().slice(0, 10)).toBe("2026-05-04");
    expect(parseInput("31/02/2026")).toMatchObject({ t: "s" });
    expect(parseInput("'=1+1")).toMatchObject({ v: "=1+1", t: "s" });
  });
  it("formatCellValue", () => {
    expect(formatCellValue(1250000, '#,##0 "₫"')).toBe("1.250.000 ₫");
    expect(formatCellValue(1234.5, "#,##0.00")).toBe("1.234,50");
    expect(formatCellValue(0.125, "0.0%")).toBe("12,5%");
    expect(formatCellValue(new Date(Date.UTC(2026, 4, 4)), "dd/mm/yyyy")).toBe("04/05/2026");
    expect(formatCellValue(46146, "dd/mm/yyyy")).toBe("04/05/2026");
    expect(formatCellValue(-50000, "#,##0")).toBe("-50.000");
    expect(formatCellValue(0.1 + 0.2)).toBe("0,3");
    expect(editText({ v: 1234.5, t: "n" })).toBe("1234,5");
  });
  it("sortRange có header", () => {
    const m = newWorkbook();
    const s = m.sheets[0];
    ["Tên", "Bình", "An", "Đức", "Châu"].forEach((v, r) => s.cells.set(key(r, 0), { v, t: "s" }));
    [0, 2, 1, 4, 3].forEach((v, r) => r && s.cells.set(key(r, 1), { v, t: "n" }));
    sortRange(s, { r1: 0, c1: 0, r2: 4, c2: 1 }, 0, "asc", true);
    expect([0, 1, 2, 3, 4].map((r) => s.cells.get(key(r, 0))?.v)).toEqual(["Tên", "An", "Bình", "Châu", "Đức"]);
    expect(s.cells.get(key(1, 1))?.v).toBe(1);
  });
  it("deleteRows", () => {
    const m = newWorkbook();
    const s = m.sheets[0];
    s.cells.set(key(0, 0), { v: 1, t: "n" });
    s.cells.set(key(2, 0), { v: 3, t: "n" });
    s.cells.set(key(3, 0), { v: null, t: "n", f: "A3*2" });
    deleteRows(m, s, 1, 1);
    expect(s.cells.get(key(1, 0))?.v).toBe(3);
    expect(s.cells.get(key(2, 0))?.f).toBe("A2*2");
  });
});

describe("CSV FLOW-02", () => {
  const src = "﻿Mã đơn;Ngày;Số tiền;Trạng thái\r\n00027;04/05/2026;1.250.000;Đã thanh toán\r\n00028;31/02/2026;1.2.3;Lỗi\r\n";
  it("CSV → XLSX giữ mã, ngày, số nguyên không ký hiệu ₫", async () => {
    const out = csvToModel(new TextEncoder().encode(src), {
      rejectedSheet: true,
      schema: [
        { name: "Mã đơn", type: "text" },
        { name: "Ngày", type: "date", datePolicy: "dmy" },
        { name: "Số tiền", type: "integerVND", numberPolicy: "vi" },
        { name: "Trạng thái", type: "text" },
      ],
    });
    expect(out.delimiter).toBe(";");
    expect(out.result.importedCount).toBe(1);
    expect(out.model.sheets.map((s) => s.name)).toEqual(["Trang tính 1", "Dòng lỗi"]);
    const re = await loadXlsx(await saveXlsx(out.model));
    const s = re.model.sheets[0];
    expect(s.cells.get(key(1, 0))).toMatchObject({ v: "00027", t: "s" });
    expect((s.cells.get(key(1, 1))!.v as Date).toISOString().slice(0, 10)).toBe("2026-05-04");
    expect(s.cells.get(key(1, 2))!.v).toBe(1250000);
    expect(typeof s.cells.get(key(1, 2))!.v).toBe("number");
    expect(formatValue(s.cells.get(key(1, 2)))).toBe("1.250.000 ₫");
    expect(re.model.sheets[1].cells.get(key(1, 0))?.v).toBe(3);
  });
  it("gợi ý schema tự động giữ mã là văn bản", () => {
    const out = csvToModel(new TextEncoder().encode(src));
    expect(out.schema[0].type).toBe("text");
    expect(out.model.sheets[0].cells.get(key(1, 0))?.v).toBe("00027");
  });
  it("xuất CSV có BOM và cảnh báo công thức", () => {
    const m = newWorkbook();
    const s = m.sheets[0];
    s.cells.set(key(0, 0), { v: "Tên;x", t: "s" });
    s.cells.set(key(0, 1), { v: "=HYPERLINK(1)", t: "s" });
    s.cells.set(key(0, 2), { v: 3, t: "n", f: "1+2" });
    const r = modelSheetToCsv(s, { delimiter: ";" });
    expect([...r.bytes.slice(0, 3)]).toEqual([0xef, 0xbb, 0xbf]);
    expect(new TextDecoder().decode(r.bytes.slice(3))).toBe('"Tên;x";=HYPERLINK(1);3\r\n');
    expect(r.injectionWarnings).toEqual(["B1"]);
    expect(r.formulaCells).toBe(1);
  });
});

import { offsetFormula } from "../src/index";
describe("offsetFormula + merges", () => {
  it("dịch tham chiếu tương đối", () => {
    expect(offsetFormula("SUM(A1:B2)+$C$3+C$4+$D5", 2, 1)).toBe("SUM(B3:C4)+$C$3+D$4+$D7");
    expect(offsetFormula("A1", -1, 0)).toBe("#REF!");
  });
  it("gộp ô ghi vào tệp", async () => {
    const m = newWorkbook();
    m.sheets[0].cells.set(key(0, 0), { v: "Tiêu đề", t: "s" });
    m.sheets[0].merges.push("A1:C1");
    const re = await loadXlsx(await saveXlsx(m));
    expect(re.model.sheets[0].merges).toEqual(["A1:C1"]);
  });
});
describe("ngày dựng sẵn theo locale", () => {
  it("mm-dd-yy (id 14) hiển thị dd/mm/yyyy", () => {
    expect(formatCellValue(new Date(Date.UTC(2026, 0, 4)), "mm-dd-yy")).toBe("04/01/2026");
  });
});

describe("định dạng 3 phần", () => {
  it("số 0 dùng phần thứ ba chỉ có chữ", async () => {
    const { formatCellValue } = await import("../src/format");
    expect(formatCellValue(0, '#,##0;-#,##0;"–"')).toBe("–");
    expect(formatCellValue(-1500, '#,##0;-#,##0;"–"')).toBe("-1.500");
    expect(formatCellValue(1250000, '#,##0;-#,##0;"–"')).toBe("1.250.000");
  });
});
