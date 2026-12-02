import ExcelJS from "exceljs";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import {
  cloneSheet,
  cloneWorkbook,
  drawingAtRisk,
  insertRows,
  key,
  loadXlsx,
  newChart,
  newWorkbook,
  parseRangeA1,
  quoteSheet,
  recalc,
  refreshChartCaches,
  removeDuplicates,
  renameSheet,
  saveXlsx,
  subtractRef,
} from "../src/index";

const bytesOf = async (wb: ExcelJS.Workbook) => new Uint8Array((await wb.xlsx.writeBuffer()) as ArrayBuffer);
const part = async (b: Uint8Array, p: string) => (await JSZip.loadAsync(b)).file(p)?.async("string");

/** Tệp hư cấu: dữ liệu A1:C6, CF công thức trên C2:C6, DV danh sách A10:A20, biểu đồ cột B2:C6. */
async function fixture(): Promise<Uint8Array> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("Doanh thu");
  ws.addRow(["Tháng", "A", "B"]);
  for (let i = 1; i <= 5; i++) ws.addRow([`T${i}`, i * 10, i * 5]);
  ws.addConditionalFormatting({ ref: "C2:C6", rules: [{ type: "expression", priority: 1, formulae: ["$C2>$B2/3"], style: { fill: { type: "pattern", pattern: "solid", bgColor: { argb: "FFFFC7CE" } } } }] });
  ws.addConditionalFormatting({ ref: "B2:B6", rules: [{ type: "cellIs", operator: "greaterThan", priority: 2, formulae: ["$B$1"], style: { font: { bold: true } } }] });
  ws.addConditionalFormatting({ ref: "B8:B9", rules: [{ type: "dataBar", priority: 3, cfvo: [{ type: "min" }, { type: "max" }], color: { argb: "FF638EC6" } } as unknown as ExcelJS.ConditionalFormattingRule] });
  for (let r = 10; r <= 20; r++) ws.getCell(`A${r}`).dataValidation = { type: "list", allowBlank: true, formulae: ["$A$2:$A$6"] };
  const base = await loadXlsx(await bytesOf(wb));
  base.model.sheets[0].charts = [newChart("A1:C6", parseRangeA1("A1:C6")!, "col", "DT")];
  return saveXlsx(cloneWorkbook(base.model), base.handle);
}

describe("review X2 — xlsx-gateway", () => {
  it("#2 nhân bản sheet: không dùng chung mảng biểu đồ/CF/DV; bản sao ghi đủ CF + DV + biểu đồ", async () => {
    const r = await loadXlsx(await fixture());
    const m = r.model;
    const src = m.sheets[0];
    expect(src.charts?.[0].srcXml).toBeTruthy();
    const dup = cloneSheet(src, "Bản sao");
    m.sheets.splice(1, 0, dup);
    expect(dup.charts).not.toBe(src.charts);
    expect(dup.charts![0]).not.toBe(src.charts![0]);
    expect(dup.charts![0].id).not.toBe(src.charts![0].id);
    expect(dup.condFormats).not.toBe(src.condFormats);
    expect(dup.validations).not.toBe(src.validations);
    // Biểu đồ của bản sao trỏ vào chính bản sao.
    expect(dup.charts![0].srcXml).toContain("'Bản sao'!");
    insertRows(m, dup, 0, 2);
    expect(src.condFormats!.map((c) => c.ref)).toEqual(expect.arrayContaining(["C2:C6"]));
    expect(src.charts![0].anchor.from.r).toBe(dup.charts![0].anchor.from.r - 2);
    const out = await saveXlsx(cloneWorkbook(m), r.handle);
    const z = await JSZip.loadAsync(out);
    const sheets = Object.keys(z.files).filter((n) => /^xl\/worksheets\/sheet\d+\.xml$/.test(n));
    expect(sheets.length).toBe(2);
    for (const n of sheets) {
      const x = await z.file(n)!.async("string");
      expect((x.match(/<conditionalFormatting/g) ?? []).length).toBe(3);
      expect(x).toContain("<dataValidation ");
      // <drawing> là con trực tiếp của worksheet, sau pageMargins — không lọt vào extLst của dataBar.
      expect(x.indexOf("<drawing ")).toBeGreaterThan(x.lastIndexOf("</conditionalFormatting>"));
      expect(x.indexOf("<drawing ")).toBeGreaterThan(x.indexOf("<pageMargins"));
    }
    expect(Object.keys(z.files).filter((n) => /^xl\/charts\/chart\d+\.xml$/.test(n)).length).toBe(2);
  });

  it("#3 xóa trùng lặp: công thức đi theo hàng bị dời lên", () => {
    const wb = newWorkbook();
    const s = wb.sheets[0];
    [["k", 1], ["k", 2], ["m", 3]].forEach(([k, v], i) => {
      s.cells.set(key(i, 0), { v: k, t: "s" });
      s.cells.set(key(i, 1), { v: v as number, t: "n" });
      s.cells.set(key(i, 2), { v: null, t: "n", f: `B${i + 1}*10` });
    });
    const res = removeDuplicates(s, parseRangeA1("A1:C3")!, [0], false);
    for (const e of res.edits) if (e.after) s.cells.set(e.k, e.after); else s.cells.delete(e.k);
    recalc(wb);
    expect(res.removed).toBe(1);
    expect(s.cells.get(key(1, 2))?.f).toBe("B2*10");
    expect(s.cells.get(key(1, 2))?.v).toBe(30);
  });

  it("#4 chèn hàng: công thức CF/DV dời theo, toán hạng tham chiếu của cellIs không thành chuỗi", async () => {
    const r = await loadXlsx(await fixture());
    insertRows(r.model, r.model.sheets[0], 0, 3);
    const x = (await part(await saveXlsx(cloneWorkbook(r.model), r.handle), "xl/worksheets/sheet1.xml"))!;
    expect(x).toMatch(/<conditionalFormatting sqref="C5:C9">[\s\S]*?<formula>\$C5&gt;\$B5\/3<\/formula>/);
    expect(x).toMatch(/<conditionalFormatting sqref="B5:B9">[\s\S]*?<formula>\$B\$4<\/formula>/);
    expect(x).toMatch(/<dataValidation [^>]*sqref="A13:A23"[\s\S]*?<formula1>\$A\$5:\$A\$9<\/formula1>/);
  });

  it("đổi tên sheet: công thức DV trỏ sang sheet được đổi tên theo", async () => {
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet("Nguồn").getCell("A1").value = "x";
    wb.addWorksheet("Nhập").getCell("B2").dataValidation = { type: "list", allowBlank: true, formulae: ["Nguồn!$A$1:$A$3"] };
    const r = await loadXlsx(await bytesOf(wb));
    renameSheet(r.model, r.model.sheets[0], "R1C1");
    expect(r.model.sheets[1].validations![0].formulae[0]).toBe("'R1C1'!$A$1:$A$3");
  });

  it("quoteSheet: tên giống ô A1/R1C1, TRUE hoặc có ký tự đặc biệt phải có nháy", () => {
    for (const n of ["A1", "XFD100", "R1C1", "RC", "R2", "C3", "R", "C", "TRUE", "Lan's", "Doanh thu", "Bảng", "1Q"]) expect(quoteSheet(n)).toMatch(/^'.*'$/);
    for (const n of ["Sheet1", "Data", "Q1_2026", "ABCD1"]) expect(quoteSheet(n)).toBe(n);
  });

  it("biểu đồ không sửa nhưng ô nguồn đổi: numCache/strCache cập nhật tại chỗ", async () => {
    const r = await loadXlsx(await fixture());
    const s = r.model.sheets[0];
    const xml0 = s.charts![0].srcXml!;
    // Không đổi gì → giữ nguyên từng byte.
    expect(refreshChartCaches(xml0, r.model, s.name)).toBe(xml0);
    s.cells.set(key(1, 1), { v: 999, t: "n" });
    s.cells.set(key(2, 0), { v: "Tháng 2", t: "s" });
    const out = await saveXlsx(cloneWorkbook(r.model), r.handle);
    const c = (await part(out, "xl/charts/chart1.xml"))!;
    expect(c).toContain("<c:v>999</c:v>");
    expect(c).toContain("<c:v>Tháng 2</c:v>");
    // XML vẫn cân thẻ: mỗi numRef/strRef đóng đúng một lần.
    expect((c.match(/<c:numRef>/g) ?? []).length).toBe((c.match(/<\/c:numRef>/g) ?? []).length);
    expect((c.match(/<c:strRef>/g) ?? []).length).toBe((c.match(/<\/c:strRef>/g) ?? []).length);
    expect(Math.abs(c.length - xml0.length)).toBeLessThan(80);
  });

  it("phần phụ của biểu đồ (userShapes → ảnh) được chép kèm quan hệ", async () => {
    const z = await JSZip.loadAsync(await fixture());
    const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
    z.file("xl/media/us1.png", PNG, { base64: true });
    z.file("xl/drawings/drawingUS1.xml", `<?xml version="1.0" encoding="UTF-8"?><c:userShapes xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>`);
    z.file("xl/drawings/_rels/drawingUS1.xml.rels", `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/us1.png"/></Relationships>`);
    z.file("xl/charts/_rels/chart1.xml.rels", `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartUserShapes" Target="../drawings/drawingUS1.xml"/></Relationships>`);
    const ct = await z.file("[Content_Types].xml")!.async("string");
    if (!/Extension="png"/.test(ct)) z.file("[Content_Types].xml", ct.replace("</Types>", '<Default Extension="png" ContentType="image/png"/></Types>'));
    const src = new Uint8Array(await z.generateAsync({ type: "uint8array" }));
    const r = await loadXlsx(src);
    const ch = r.model.sheets[0].charts![0];
    expect(ch.srcXml).toBeTruthy();
    expect(ch.srcParts![0].nested?.[0].b64).toBe(true);
    const out = await JSZip.loadAsync(await saveXlsx(cloneWorkbook(r.model), r.handle));
    const rels = await out.file("xl/charts/_rels/chart1.xml.rels")!.async("string");
    const us = /Target="([^"]+)"/.exec(rels)![1];
    const usRels = await out.file(`xl/charts/_rels/${us}.rels`)?.async("string");
    expect(usRels).toBeTruthy();
    const img = /Target="([^"]+)"/.exec(usRels!)![1];
    expect(await out.file(`xl/charts/${img}`)!.async("base64")).toBe(PNG);
  });

  it("cảnh báo drawingsMayBeLost chỉ khi có đối tượng thật sự sẽ mất", async () => {
    const r = await loadXlsx(await fixture());
    expect(r.warnings).not.toContain("drawingsMayBeLost");
    const sp = `<xdr:wsDr xmlns:xdr="x"><xdr:twoCellAnchor><xdr:from/><xdr:sp><xdr:nvSpPr/></xdr:sp><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`;
    const chart = `<xdr:wsDr xmlns:xdr="x"><xdr:twoCellAnchor><xdr:graphicFrame><a:graphic><a:graphicData><c:chart r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame></xdr:twoCellAnchor><xdr:oneCellAnchor><xdr:pic/></xdr:oneCellAnchor></xdr:wsDr>`;
    expect(drawingAtRisk(sp)).toBe(true);
    expect(drawingAtRisk(chart)).toBe(false);
  });

  it("subtractRef: cắt phần giao, giữ phần còn lại", () => {
    expect(subtractRef("A1:C3", parseRangeA1("B2")!)).toBe("A1:C1 A3:C3 A2 C2");
    expect(subtractRef("A1:A5 C1:C5", parseRangeA1("A1:A5")!)).toBe("C1:C5");
    expect(subtractRef("A1:A5", parseRangeA1("A1:A5")!)).toBe("");
  });
});
