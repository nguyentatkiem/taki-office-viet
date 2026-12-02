import { execFileSync } from "node:child_process";
import { mkdtempSync, readdirSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import {
  applyBorders,
  cfEvaluator,
  chartData,
  chartSvg,
  columnSummary,
  deleteDefinedName,
  dependents,
  errorRows,
  insertRows,
  key,
  listNames,
  loadXlsx,
  newChart,
  newWorkbook,
  precedents,
  rangeStats,
  removeDuplicates,
  renameSheet,
  saveXlsx,
  setDefinedName,
  textToColumns,
  trimNormalize,
  validateCell,
  type CellModel,
  type SheetModel,
  type WorkbookModel,
} from "../src/index";

function put(s: SheetModel, r: number, c: number, v: CellModel["v"], f?: string) {
  s.cells.set(key(r, c), { v, t: typeof v === "number" ? "n" : "s", f });
}

function sales(): WorkbookModel {
  const wb = newWorkbook();
  const s = wb.sheets[0];
  s.name = "Doanh thu";
  [["Kênh bán hàng", "Doanh thu (triệu đồng)"], ["Cửa hàng", 1280], ["Thương mại điện tử", 2450], ["Đại lý", 980], ["Bán trực tiếp", 640]].forEach((row, r) => row.forEach((v, c) => put(s, r, c, v)));
  return wb;
}

const hasSoffice = (() => {
  try {
    execFileSync("soffice", ["--version"], { stdio: "ignore" });
    execFileSync("pdftotext", ["-v"], { stdio: "ignore" });
    return true;
  } catch {
    return false;
  }
})();

function libreText(bytes: Uint8Array): string {
  const dir = mkdtempSync(path.join(os.tmpdir(), "xls-chart-"));
  const f = path.join(dir, "bieu-do.xlsx");
  writeFileSync(f, bytes);
  execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${dir}/lo`, "--convert-to", "pdf", "--outdir", dir, f], { stdio: "ignore", timeout: 120000 });
  const pdf = readdirSync(dir).find((n) => n.endsWith(".pdf"))!;
  return execFileSync("pdftotext", [path.join(dir, pdf), "-"]).toString();
}

describe("biểu đồ", () => {
  it("tạo → lưu → mở lại giữ loại, vùng nguồn, tiêu đề", async () => {
    const wb = sales();
    const s = wb.sheets[0];
    const ch = newChart("'Doanh thu'!A1:B5", { r1: 0, c1: 0, r2: 4, c2: 1 }, "col", "Doanh thu theo kênh");
    s.charts = [ch];
    const data = chartData(wb, s, ch);
    expect(data.series).toHaveLength(1);
    expect(data.series[0].name).toBe("Doanh thu (triệu đồng)");
    expect(data.series[0].cats).toEqual(["Cửa hàng", "Thương mại điện tử", "Đại lý", "Bán trực tiếp"]);
    expect(chartSvg(ch, data, 480, 300)).toContain("Doanh thu theo kênh");
    const bytes = await saveXlsx(wb);
    const zip = await JSZip.loadAsync(bytes);
    expect(zip.file("xl/charts/chart1.xml")).toBeTruthy();
    const ct = await zip.file("[Content_Types].xml")!.async("string");
    expect(ct).toContain("/xl/charts/chart1.xml");
    expect(ct).toContain("/xl/drawings/drawing1.xml");
    const sheetXml = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
    expect(sheetXml).toMatch(/<drawing r:id="rId\d+"\/>/);
    const re = await loadXlsx(bytes);
    const c2 = re.model.sheets[0].charts![0];
    expect(c2.type).toBe("col");
    expect(c2.title).toBe("Doanh thu theo kênh");
    expect(c2.source.replace(/\$/g, "")).toBe("'Doanh thu'!A1:B5");
    expect(c2.anchor).toEqual(ch.anchor);
    expect(re.warnings).not.toContain("chartsMayBeLost");
  });

  it.runIf(hasSoffice)("LibreOffice mở được và hiển thị tiêu đề, nhãn danh mục", async () => {
    const wb = sales();
    wb.sheets[0].charts = [newChart("'Doanh thu'!A1:B5", { r1: 0, c1: 0, r2: 4, c2: 1 }, "col", "Doanh thu Hà Nội Q1")];
    const txt = libreText(await saveXlsx(wb));
    expect(txt).toContain("Doanh thu Hà Nội Q1");
    expect(txt).toContain("Đại lý");
  }, 180000);

  it.runIf(hasSoffice)("biểu đồ tròn, đường, kết hợp đều mở được", async () => {
    const wb = sales();
    const s = wb.sheets[0];
    put(s, 0, 2, "Chi phí");
    [400, 900, 300, 200].forEach((v, i) => put(s, i + 1, 2, v));
    s.charts = [
      { ...newChart("'Doanh thu'!A1:B5", { r1: 0, c1: 0, r2: 4, c2: 1 }, "pie", "Tỷ trọng kênh"), anchor: { from: { r: 6, c: 0 }, to: { r: 18, c: 5 } } },
      { ...newChart("'Doanh thu'!A1:C5", { r1: 0, c1: 0, r2: 4, c2: 2 }, "combo", "Doanh thu và chi phí"), anchor: { from: { r: 20, c: 0 }, to: { r: 34, c: 6 } } },
    ];
    const txt = libreText(await saveXlsx(wb));
    expect(txt).toContain("Tỷ trọng kênh");
    expect(txt).toContain("Doanh thu và chi phí");
  }, 180000);

  it("biểu đồ gốc không sửa được ghi nguyên văn (từng byte)", async () => {
    const wb = sales();
    wb.sheets[0].charts = [newChart("'Doanh thu'!A1:B5", { r1: 0, c1: 0, r2: 4, c2: 1 }, "line", "Gốc")];
    const zip = await JSZip.loadAsync(await saveXlsx(wb));
    // Giả lập biểu đồ do Excel tạo: có phần style riêng và thuộc tính lạ.
    let xml = await zip.file("xl/charts/chart1.xml")!.async("string");
    xml = xml.replace("<c:roundedCorners", '<c:date1904 val="0"/><c:lang val="vi-VN"/><c:roundedCorners');
    zip.file("xl/charts/chart1.xml", xml);
    zip.file("xl/charts/style1.xml", '<?xml version="1.0"?><cs:chartStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" id="201"/>');
    zip.file("xl/charts/_rels/chart1.xml.rels", '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2011/relationships/chartStyle" Target="style1.xml"/></Relationships>');
    const orig = await zip.generateAsync({ type: "uint8array" });
    const re = await loadXlsx(orig);
    const s = re.model.sheets[0];
    put(s, 20, 5, 9999); // sửa ô ngoài vùng nguồn, không sửa biểu đồ
    const out = await JSZip.loadAsync(await saveXlsx(re.model, re.handle));
    expect(await out.file("xl/charts/chart1.xml")!.async("string")).toBe(xml);
    // Ô nguồn đổi → chỉ giá trị đệm đổi, phần còn lại (date1904, lang…) giữ nguyên.
    put(s, 1, 1, 9999);
    const out2 = await JSZip.loadAsync(await saveXlsx(re.model, re.handle));
    const x2 = await out2.file("xl/charts/chart1.xml")!.async("string");
    expect(x2).toContain("<c:v>9999</c:v>");
    expect(x2).toContain('<c:lang val="vi-VN"/>');
    const rels = await out.file("xl/charts/_rels/chart1.xml.rels")!.async("string");
    expect(rels).toContain("chartStyle");
    const target = /Target="([^"]+)"/.exec(rels)![1];
    expect(await out.file(`xl/charts/${target}`)!.async("string")).toContain("chartStyle");
  });

  it("chèn hàng dời neo và vùng nguồn; đổi tên sheet cập nhật nguồn", () => {
    const wb = sales();
    const s = wb.sheets[0];
    s.charts = [newChart("'Doanh thu'!A1:B5", { r1: 0, c1: 0, r2: 4, c2: 1 }, "col")];
    const from = s.charts[0].anchor.from.r;
    insertRows(wb, s, 0, 2);
    expect(s.charts[0].source.replace(/\$/g, "")).toBe("'Doanh thu'!A3:B7");
    expect(s.charts[0].anchor.from.r).toBe(from + 2);
    renameSheet(wb, s, "Kênh");
    expect(s.charts[0].source.replace(/\$/g, "")).toBe("'Kênh'!A3:B7");
  });
});

describe("định dạng có điều kiện", () => {
  it("lưu → mở lại giữ quy tắc (kể cả trùng lặp) và tô đúng ô", async () => {
    const wb = sales();
    const s = wb.sheets[0];
    put(s, 5, 0, "Đại lý");
    s.condFormats = [
      { ref: "B2:B5", kind: "gt", values: [1000], fill: "#FFC7CE", color: "#9C0006" },
      { ref: "A2:A6", kind: "dup", values: [], fill: "#FFEB9C" },
      { ref: "B2:B5", kind: "scale3", values: [] },
    ];
    s.cfChanged = true;
    const re = await loadXlsx(await saveXlsx(wb));
    const cf = re.model.sheets[0].condFormats!;
    expect(cf.map((r) => r.kind)).toEqual(["gt", "dup", "scale3"]);
    expect(cf[0].values).toEqual([1000]);
    const ev = cfEvaluator(re.model.sheets[0])!;
    const g = (r: number, c: number) => ev(r, c, re.model.sheets[0].cells.get(key(r, c)));
    expect(g(2, 1)?.color).toBe("#9C0006"); // 2450 > 1000
    expect(g(3, 1)?.color).toBeUndefined(); // 980
    expect(g(3, 0)?.fill).toBe("#FFEB9C"); // "Đại lý" trùng
    expect(g(1, 0)?.fill).toBeUndefined();
    expect(g(4, 1)?.fill).toMatch(/^#/); // thang màu
    expect(re.warnings).not.toContain("conditionalFormatsMayChange");
  });
});

describe("xác thực dữ liệu", () => {
  it("lưu → mở lại; kiểm tra danh sách và số nguyên", async () => {
    const wb = newWorkbook();
    const s = wb.sheets[0];
    s.validations = [
      { ref: "C2:C20", type: "list", formulae: ['"Hà Nội,Đà Nẵng,TP.HCM"'], allowBlank: true, showErrorMessage: true, error: "Chọn tỉnh trong danh sách" },
      { ref: "D2:D20", type: "whole", operator: "between", formulae: [1, 100], showErrorMessage: true },
    ];
    s.dvChanged = true;
    const re = await loadXlsx(await saveXlsx(wb));
    const dv = re.model.sheets[0].validations!;
    expect(dv.map((r) => r.ref).sort()).toEqual(["C2:C20", "D2:D20"]);
    const list = dv.find((r) => r.type === "list")!;
    expect(validateCell(list, { v: "Đà Nẵng", t: "s" }, re.model, re.model.sheets[0])).toBeNull();
    expect(validateCell(list, { v: "Huế", t: "s" }, re.model, re.model.sheets[0])).toBe("Chọn tỉnh trong danh sách");
    const whole = dv.find((r) => r.type === "whole")!;
    expect(validateCell(whole, { v: 50, t: "n" }, re.model, re.model.sheets[0])).toBeNull();
    expect(validateCell(whole, { v: 101, t: "n" }, re.model, re.model.sheets[0])).toMatch(/không hợp lệ/);
    expect(validateCell(whole, { v: 2.5, t: "n" }, re.model, re.model.sheets[0])).toMatch(/không hợp lệ/);
  });
});

describe("viền ô", () => {
  it("viền ngoài vùng được lưu", async () => {
    const wb = sales();
    const s = wb.sheets[0];
    for (const e of applyBorders(s, { r1: 0, c1: 0, r2: 4, c2: 1 }, "outer")) if (e.after) s.cells.set(e.k, e.after);
    const re = await loadXlsx(await saveXlsx(wb));
    const rs = re.model.sheets[0];
    expect(rs.cells.get(key(0, 0))!.style!.border).toEqual({ top: "thin", left: "thin" });
    expect(rs.cells.get(key(4, 1))!.style!.border).toEqual({ bottom: "thin", right: "thin" });
    expect(rs.cells.get(key(2, 0))!.style!.border).toEqual({ left: "thin" });
  });
});

describe("công cụ dữ liệu", () => {
  it("văn bản thành cột: tiếng Việt, mã giữ số 0, số kiểu Việt, báo xung đột", () => {
    const wb = newWorkbook();
    const s = wb.sheets[0];
    put(s, 0, 0, "Nguyễn Văn An;00027;1.250.000");
    put(s, 1, 0, "Trần Thị Bình;00028;300.000");
    put(s, 1, 2, "đang có");
    const r = textToColumns(s, 0, 0, 1, { mode: "delimiter", delimiter: ";" });
    expect(r.maxParts).toBe(3);
    expect(r.conflicts).toEqual(["C2"]);
    for (const e of r.edits) if (e.after) s.cells.set(e.k, e.after); else s.cells.delete(e.k);
    expect(s.cells.get(key(0, 0))!.v).toBe("Nguyễn Văn An");
    expect(s.cells.get(key(0, 1))!.v).toBe("00027");
    expect(s.cells.get(key(0, 2))!.v).toBe(1250000);
  });

  it("loại bỏ trùng theo cột khóa, giữ dòng đầu, không phân biệt hoa thường/NFD", () => {
    const wb = newWorkbook();
    const s = wb.sheets[0];
    [["Mã", "Tên"], ["A1", "Hà Nội"], ["A2", "Đà Nẵng"], ["A1", "hà nội trùng"], ["a2", "Đà Nẵng 2"], ["A3", "Huế"]].forEach((row, r) => row.forEach((v, c) => put(s, r, c, v)));
    const res = removeDuplicates(s, { r1: 0, c1: 0, r2: 5, c2: 1 }, [0], true);
    expect(res.removed).toBe(2);
    for (const e of res.edits) if (e.after) s.cells.set(e.k, e.after); else s.cells.delete(e.k);
    expect([1, 2, 3].map((r) => s.cells.get(key(r, 1))?.v)).toEqual(["Hà Nội", "Đà Nẵng", "Huế"]);
    expect(s.cells.get(key(4, 0))).toBeUndefined();
  });

  it("chuẩn hóa khoảng trắng và Unicode NFC", () => {
    const wb = newWorkbook();
    const s = wb.sheets[0];
    put(s, 0, 0, "  Công ty   TNHH  Hòa Bình  ");
    const r = trimNormalize(s, { r1: 0, c1: 0, r2: 10, c2: 5 });
    expect(r.changed).toBe(1);
    expect(r.edits[0].after!.v).toBe("Công ty TNHH Hòa Bình");
  });

  it("dòng lỗi, thống kê và tóm tắt cột", () => {
    const wb = sales();
    const s = wb.sheets[0];
    put(s, 5, 0, "Khác");
    put(s, 5, 1, "1.000");
    s.cells.set(key(6, 1), { v: "#DIV/0!", t: "e", f: "1/0" });
    const errs = errorRows(s, { r1: 0, c1: 0, r2: 6, c2: 1 }, true);
    expect(errs.map((e) => e.r)).toEqual([5, 6]);
    expect(errs[0].reasons[0]).toContain("số đang lưu dạng văn bản");
    const st = rangeStats(s, { r1: 1, c1: 1, r2: 4, c2: 1 });
    expect(st).toMatchObject({ count: 4, sum: 5350, min: 640, max: 2450, median: 1130 });
    expect(st.stdev!).toBeCloseTo(786.4, 0);
    const sum = columnSummary(s, { r1: 0, c1: 0, r2: 4, c2: 1 }, true);
    expect(sum.map((c) => c.kind)).toEqual(["Văn bản", "Số"]);
  });
});

describe("tên định nghĩa và truy vết", () => {
  it("thêm/sửa/xóa tên, lưu và mở lại; truy vết nguồn/phụ thuộc", async () => {
    const wb = sales();
    const s = wb.sheets[0];
    expect(setDefinedName(wb, "TongDoanhThu", "'Doanh thu'!$B$2:$B$5")).toBeNull();
    expect(setDefinedName(wb, "A1", "'Doanh thu'!$B$2")).toMatch(/địa chỉ ô/);
    expect(setDefinedName(wb, "Kenh", "'Doanh thu'!$A$2:$A$5")).toBeNull();
    put(s, 6, 1, null, "SUM(TongDoanhThu)");
    put(s, 7, 1, null, "B2*2");
    expect(precedents(wb, s, 6, 1)[0].label).toContain("TongDoanhThu");
    expect(dependents(wb, s, 1, 1).map((d) => d.label).sort()).toEqual(["B7", "B8"]);
    deleteDefinedName(wb, "Kenh");
    const re = await loadXlsx(await saveXlsx(wb));
    expect(listNames(re.model)).toEqual([{ name: "TongDoanhThu", ref: "'Doanh thu'!$B$2:$B$5" }]);
    expect(re.model.sheets[0].cells.get(key(6, 1))!.v).toBe(5350);
  });
});

describe("bộ lọc lưu vào tệp", () => {
  it("AutoFilter, điều kiện lọc và hàng ẩn được ghi và đọc lại", async () => {
    const wb = sales();
    const s = wb.sheets[0];
    s.autoFilter = "A1:B5";
    s.filterCols = { 0: { values: ["Cửa hàng", "Đại lý"] } };
    s.filterHidden = [2, 4];
    s.autoFilterChanged = true;
    const bytes = await saveXlsx(wb);
    const xml = await (await JSZip.loadAsync(bytes)).file("xl/worksheets/sheet1.xml")!.async("string");
    expect(xml).toMatch(/<autoFilter ref="A1:B5"><filterColumn colId="0"><filters><filter val="Cửa hàng"\/><filter val="Đại lý"\/><\/filters><\/filterColumn><\/autoFilter>/);
    expect(xml).toMatch(/<row r="3"[^>]*hidden="1"/);
    const re = await loadXlsx(bytes);
    expect(re.model.sheets[0].autoFilter).toBe("A1:B5");
    expect(re.model.sheets[0].filterCols).toEqual({ 0: { values: ["Cửa hàng", "Đại lý"] } });
  });
});
