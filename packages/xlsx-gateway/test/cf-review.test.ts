// Hồi quy rà soát định dạng có điều kiện: một extLst, thứ tự ưu tiên + stopIfTrue, lưu không sửa giữ gte/showValue,
// 3TrafficLights mặc định, thanh toàn số âm, trung vị thang 3 màu, N% như Excel. Dữ liệu hư cấu.
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { cfEvaluator, dataBarGeometry, key, loadXlsx, newWorkbook, saveXlsx, type CfRule } from "../src";

const sx = async (b: Uint8Array) => (await JSZip.loadAsync(b)).file("xl/worksheets/sheet1.xml")!.async("string");
async function withCf(cf: string, dxfs: string[], values = [1, 2, 3, 4, 5]) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("S");
  values.forEach((v, i) => (ws.getCell(`A${i + 1}`).value = v));
  const z = await JSZip.loadAsync(new Uint8Array(await wb.xlsx.writeBuffer()));
  z.file("xl/worksheets/sheet1.xml", (await z.file("xl/worksheets/sheet1.xml")!.async("string")).replace("</sheetData>", "</sheetData>" + cf));
  let st = await z.file("xl/styles.xml")!.async("string");
  st = st.replace(/<dxfs[^>]*\/>|<dxfs[\s\S]*?<\/dxfs>/, `<dxfs count="${dxfs.length}">${dxfs.map((c) => `<dxf><fill><patternFill patternType="solid"><bgColor rgb="FF${c}"/></patternFill></fill></dxf>`).join("")}</dxfs>`);
  z.file("xl/styles.xml", st);
  return z.generateAsync({ type: "uint8array" });
}

describe("Rà soát định dạng có điều kiện", () => {
  it("thanh chuyển màu: mỗi cfRule đúng một extLst; lưu nhiều vòng không nhân khối x14; showValue giữ", async () => {
    const wb = newWorkbook();
    const s = wb.sheets[0];
    for (let i = 0; i < 5; i++) s.cells.set(key(i, 0), { v: i - 2, t: "n" });
    s.condFormats = [
      { ref: "A1:A5", kind: "dataBar", values: [], bar: { color: "#638EC6", gradient: true, axis: "auto", negColor: "#FF0000", min: { type: "autoMin" }, max: { type: "autoMax" }, hideValue: true } },
      { ref: "A1:A5", kind: "dataBar", values: [], bar: { color: "#00FF00", gradient: false, axis: "auto", min: { type: "min" }, max: { type: "max" } } },
    ];
    s.cfChanged = true;
    let bytes = await saveXlsx(wb);
    for (let k = 0; k < 3; k++) {
      const x = await sx(bytes);
      for (const r of x.match(/<cfRule\b[\s\S]*?<\/cfRule>/g)!) expect(r.match(/<extLst>/g)).toHaveLength(1);
      expect(x.match(/<x14:cfRule\b/g)).toHaveLength(2);
      expect(x.match(/showValue="0"/g)).toHaveLength(1);
      const l = await loadXlsx(bytes);
      if (k === 1) {
        l.model.sheets[0].condFormats![0].bar!.color = "#FF00FF";
        l.model.sheets[0].cfChanged = true;
      }
      bytes = await saveXlsx(l.model, l.handle);
    }
  });

  it("thứ tự theo ưu tiên (không theo thứ tự khối) và stopIfTrue: đọc, hiển thị, ghi lại", async () => {
    const b = await withCf(
      `<conditionalFormatting sqref="A1"><cfRule type="cellIs" dxfId="0" priority="2" operator="greaterThan"><formula>1</formula></cfRule></conditionalFormatting><conditionalFormatting sqref="A1"><cfRule type="cellIs" dxfId="1" priority="1" stopIfTrue="1" operator="greaterThan"><formula>2</formula></cfRule></conditionalFormatting>`,
      ["FF0000", "00FF00"],
      [5],
    );
    const l = await loadXlsx(b);
    const s = l.model.sheets[0];
    expect(s.condFormats!.map((r) => [r.priority, !!r.stopIfTrue])).toEqual([[1, true], [2, false]]);
    expect(cfEvaluator(s)!(0, 0, s.cells.get(key(0, 0)))?.fill?.toUpperCase()).toBe("#00FF00");
    s.cfChanged = true;
    const x = await sx(await saveXlsx(l.model, l.handle));
    expect(x).toMatch(/<cfRule[^>]*priority="1"[^>]*stopIfTrue="1"|<cfRule[^>]*stopIfTrue="1"[^>]*priority="1"/);
    expect(x).not.toMatch(/priority="2"[^>]*stopIfTrue/);
  });

  it("stopIfTrue chặn quy tắc sau khi thỏa", () => {
    const wb = newWorkbook();
    const s = wb.sheets[0];
    s.cells.set(key(0, 0), { v: 5, t: "n" });
    s.condFormats = [
      { ref: "A1", kind: "gt", values: [1], stopIfTrue: true } as CfRule,
      { ref: "A1", kind: "gt", values: [2], bold: true },
    ];
    expect(cfEvaluator(s)!(0, 0, s.cells.get(key(0, 0)))?.bold).toBeUndefined();
  });

  it("lưu không sửa với ưu tiên không liên tục: giữ gte, showValue, stopIfTrue", async () => {
    const b = await withCf(
      `<conditionalFormatting sqref="A1:A5"><cfRule type="iconSet" priority="2"><iconSet showValue="0"><cfvo type="percent" val="0"/><cfvo type="num" val="2" gte="0"/><cfvo type="num" val="4" gte="0"/></iconSet></cfRule></conditionalFormatting><conditionalFormatting sqref="B1:B5"><cfRule type="cellIs" dxfId="0" priority="1" stopIfTrue="1" operator="greaterThan"><formula>3</formula></cfRule></conditionalFormatting>`,
      ["FF0000"],
    );
    const l = await loadXlsx(b);
    const ic = l.model.sheets[0].condFormats!.find((r) => r.kind === "iconSet")!;
    expect(ic.icons).toMatchObject({ set: "3TrafficLights1", hideValue: true });
    const x = await sx(await saveXlsx(l.model, l.handle));
    expect(x.match(/gte="0"/g)).toHaveLength(2);
    expect(x).toMatch(/<iconSet[^>]*showValue="0"/);
    expect(x).toMatch(/stopIfTrue="1"/);
  });

  it("thanh dữ liệu toàn số âm, trục tự động: trục mép phải, số âm nhất dài nhất", () => {
    const b = { color: "#638EC6", gradient: true, axis: "auto" as const, negColor: "#FF0000", min: { type: "autoMin" as const }, max: { type: "autoMax" as const } };
    const a = dataBarGeometry(b, -10, [-10, -5, -1])!;
    const c = dataBarGeometry(b, -1, [-10, -5, -1])!;
    expect(a).toMatchObject({ start: 0, width: 1, axis: 1, color: "#FF0000" });
    expect(c.width).toBeCloseTo(0.1);
    expect(c.start + c.width).toBeCloseTo(1);
  });

  it("thang 3 màu: điểm giữa = phân vị 50 nội suy; N% lấy phần nguyên như Excel", () => {
    const wb = newWorkbook();
    const s = wb.sheets[0];
    [1, 2, 3, 10].forEach((v, i) => s.cells.set(key(i, 0), { v, t: "n" }));
    s.condFormats = [{ ref: "A1:A4", kind: "scale3", values: [], colors: ["#000000", "#808080", "#FFFFFF"] }];
    // trung vị 2,5 → ô 2,5 nằm đúng màu giữa; ô 2 lệch về màu đầu.
    const ev = cfEvaluator(s)!;
    expect(ev(1, 0, s.cells.get(key(1, 0)))?.fill?.toUpperCase()).not.toBe("#808080");
    const t = newWorkbook().sheets[0];
    [1, 2, 3, 4, 5].forEach((v, i) => t.cells.set(key(i, 0), { v, t: "n" }));
    t.condFormats = [{ ref: "A1:A5", kind: "top", values: [30], percent: true, bold: true }];
    const e2 = cfEvaluator(t)!;
    expect([1, 2, 3, 4, 5].map((_v, i) => !!e2(i, 0, t.cells.get(key(i, 0)))?.bold)).toEqual([false, false, false, false, true]);
  });
});
