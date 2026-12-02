import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { cfEvaluator, dataBarGeometry, iconIndex, key, loadXlsx, newWorkbook, saveXlsx, type CfRule, type SheetModel } from "../src";

const hasSoffice = (() => {
  try {
    execFileSync("soffice", ["--version"], { stdio: "ignore" });
    return true;
  } catch {
    return false;
  }
})();

function sheetWith(values: number[]): SheetModel {
  const wb = newWorkbook();
  const s = wb.sheets[0];
  values.forEach((v, i) => s.cells.set(key(i, 0), { v, t: "n" }));
  return s;
}

describe("Thanh dữ liệu (data bar)", () => {
  it("chỉ số dương: thanh từ mép trái theo tỉ lệ min..max", () => {
    const sorted = [0, 25, 50, 100];
    const b = { color: "#638EC6", gradient: false, axis: "auto" as const, min: { type: "min" as const }, max: { type: "max" as const } };
    const g = dataBarGeometry(b, 50, sorted)!;
    expect(g).toMatchObject({ start: 0, width: 0.5 });
    expect(g.axis).toBeUndefined();
    expect(dataBarGeometry(b, 100, sorted)!.width).toBe(1);
  });
  it("có số âm, trục tự động: trục ở vị trí tỉ lệ, thanh âm sang trái với màu riêng", () => {
    const sorted = [-20, 0, 60];
    const b = { color: "#638EC6", gradient: true, axis: "auto" as const, negColor: "#FF0000", min: { type: "autoMin" as const }, max: { type: "autoMax" as const } };
    const pos = dataBarGeometry(b, 60, sorted)!;
    const neg = dataBarGeometry(b, -20, sorted)!;
    expect(pos.axis).toBeCloseTo(0.25);
    expect(pos.start).toBeCloseTo(0.25);
    expect(pos.width).toBeCloseTo(0.75);
    expect(neg.start).toBeCloseTo(0);
    expect(neg.width).toBeCloseTo(0.25);
    expect(neg.color).toBe("#FF0000");
  });
  it("trục giữa ô, mốc phần trăm / phân vị / số", () => {
    const sorted = [0, 10, 20, 30, 40];
    const mid = { color: "#000000", gradient: false, axis: "middle" as const, min: { type: "num" as const, value: -40 }, max: { type: "num" as const, value: 40 } };
    expect(dataBarGeometry(mid, 20, sorted)).toMatchObject({ start: 0.5, width: 0.25, axis: 0.5 });
    const pct = { color: "#000000", gradient: false, axis: "none" as const, min: { type: "percent" as const, value: 50 }, max: { type: "percentile" as const, value: 100 } };
    expect(dataBarGeometry(pct, 30, sorted)!.width).toBeCloseTo(0.5);
  });
});

describe("Bộ biểu tượng (icon set)", () => {
  it("mốc phần trăm mặc định 0/33/67, ≥ và >, đảo thứ tự", () => {
    const sorted = [0, 50, 100];
    const ic = { set: "3TrafficLights1", cfvo: [{ type: "percent" as const, value: 0 }, { type: "percent" as const, value: 33 }, { type: "percent" as const, value: 67 }] };
    expect(iconIndex(ic, 0, sorted)).toBe(0);
    expect(iconIndex(ic, 50, sorted)).toBe(1);
    expect(iconIndex(ic, 67, sorted)).toBe(2);
    expect(iconIndex({ ...ic, cfvo: [ic.cfvo[0], ic.cfvo[1], { ...ic.cfvo[2], gte: false }] }, 67, sorted)).toBe(1);
    expect(iconIndex({ ...ic, reverse: true }, 100, sorted)).toBe(0);
  });
  it("đánh giá trên sheet: ẩn giá trị khi 'chỉ hiện biểu tượng'", () => {
    const s = sheetWith([1, 2, 3, 4, 5]);
    s.condFormats = [{ ref: "A1:A5", kind: "iconSet", values: [], icons: { set: "3Arrows", cfvo: [{ type: "percent", value: 0 }, { type: "percent", value: 33 }, { type: "percent", value: 67 }], hideValue: true } }];
    const ev = cfEvaluator(s)!;
    expect(ev(0, 0, s.cells.get(key(0, 0)))).toMatchObject({ icon: { set: "3Arrows", index: 0 }, hideValue: true });
    expect(ev(4, 0, s.cells.get(key(4, 0)))?.icon?.index).toBe(2);
  });
});

describe("Lưu/đọc thanh dữ liệu và biểu tượng", () => {
  const rules: CfRule[] = [
    { ref: "A1:A6", kind: "dataBar", values: [], bar: { color: "#5B9BD5", gradient: false, border: true, negColor: "#C00000", axis: "auto", min: { type: "autoMin" }, max: { type: "num", value: 100 }, hideValue: true } },
    { ref: "B1:B6", kind: "iconSet", values: [], icons: { set: "5Quarters", cfvo: [{ type: "percent", value: 0 }, { type: "percent", value: 20 }, { type: "num", value: 30 }, { type: "percentile", value: 60, gte: false }, { type: "percent", value: 80 }], reverse: true } },
  ];
  const build = () => {
    const wb = newWorkbook();
    const s = wb.sheets[0];
    for (let i = 0; i < 6; i++) {
      s.cells.set(key(i, 0), { v: (i - 2) * 25, t: "n" });
      s.cells.set(key(i, 1), { v: i * 10, t: "n" });
    }
    s.condFormats = rules.map((r) => ({ ...r }));
    s.cfChanged = true;
    return wb;
  };

  it("vòng lưu → đọc giữ màu, trục, số âm, mốc, ẩn giá trị, đảo thứ tự", async () => {
    const bytes = await saveXlsx(build());
    const { model } = await loadXlsx(bytes);
    const [bar, icons] = model.sheets[0].condFormats!;
    expect(bar.kind).toBe("dataBar");
    expect(bar.bar).toMatchObject({ color: "#5B9BD5", gradient: false, border: true, negColor: "#C00000", axis: "auto", min: { type: "autoMin" }, max: { type: "num", value: 100 }, hideValue: true });
    expect(icons.kind).toBe("iconSet");
    expect(icons.icons).toMatchObject({ set: "5Quarters", reverse: true });
    expect(icons.icons!.cfvo[3]).toMatchObject({ type: "percentile", value: 60, gte: false });
    const xml = await (await JSZip.loadAsync(bytes)).file("xl/worksheets/sheet1.xml")!.async("string");
    expect(xml).toMatch(/<dataBar showValue="0">/);
    expect(xml).toMatch(/x14:dataBar[^>]*gradient="0"/);
  });

  it("mốc công thức ($D$1) không bị ép thành số khi đọc tệp", async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("S");
    for (let i = 1; i <= 4; i++) ws.getCell(`A${i}`).value = i * 10;
    ws.getCell("D1").value = 25;
    ws.addConditionalFormatting({ ref: "A1:A4", rules: [{ type: "iconSet", priority: 1, iconSet: "3Arrows", cfvo: [{ type: "percent", value: 0 }, { type: "formula", value: "$D$1" as unknown as number }, { type: "num", value: 35 }] } as never] });
    const bytes = new Uint8Array((await wb.xlsx.writeBuffer()) as ArrayBuffer);
    const { model } = await loadXlsx(bytes);
    expect(model.sheets[0].condFormats![0].icons!.cfvo[1]).toEqual({ type: "formula", value: "$D$1" });
  });

  it("bộ biểu tượng x14 (3Triangles): mốc >, công thức và 'chỉ biểu tượng' giữ qua hai vòng lưu", async () => {
    const wb = newWorkbook();
    const s = wb.sheets[0];
    for (let i = 0; i < 4; i++) s.cells.set(key(i, 0), { v: i * 10, t: "n" });
    s.cells.set(key(0, 3), { v: 15, t: "n" });
    s.condFormats = [{ ref: "A1:A4", kind: "iconSet", values: [], icons: { set: "3Triangles", cfvo: [{ type: "percent", value: 0 }, { type: "formula", value: "$D$1" }, { type: "num", value: 25, gte: false }], hideValue: true } }];
    s.cfChanged = true;
    let bytes = await saveXlsx(wb);
    let { model } = await loadXlsx(bytes);
    expect(model.sheets[0].condFormats![0].icons).toMatchObject({ set: "3Triangles", hideValue: true, cfvo: [{ type: "percent", value: 0 }, { type: "formula", value: "$D$1" }, { type: "num", value: 25, gte: false }] });
    model.sheets[0].cfChanged = true;
    bytes = await saveXlsx(model);
    ({ model } = await loadXlsx(bytes));
    expect(model.sheets[0].condFormats![0].icons!.cfvo[2]).toEqual({ type: "num", value: 25, gte: false });
    const xml = await (await JSZip.loadAsync(bytes)).file("xl/worksheets/sheet1.xml")!.async("string");
    expect(xml).toMatch(/<x14:cfvo type="num" gte="0">/);
  });

  it("thanh dữ liệu đọc từ tệp (có x14Id) sửa rồi lưu: vẫn ghi đủ khối x14 (trục giữa, chuyển màu)", async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("S");
    [120, -40, 60].forEach((v, i) => (ws.getCell(`A${i + 1}`).value = v));
    ws.addConditionalFormatting({ ref: "A1:A3", rules: [{ type: "dataBar", priority: 1, gradient: false, negativeBarColorSameAsPositive: false, axisPosition: "auto", cfvo: [{ type: "min" }, { type: "max" }], color: { argb: "FF638EC6" } } as never] });
    const { model } = await loadXlsx(new Uint8Array((await wb.xlsx.writeBuffer()) as ArrayBuffer));
    const s = model.sheets[0];
    s.condFormats![0] = { ...s.condFormats![0], bar: { ...s.condFormats![0].bar!, gradient: true, axis: "middle" } };
    s.cfChanged = true;
    const xml = await (await JSZip.loadAsync(await saveXlsx(model))).file("xl/worksheets/sheet1.xml")!.async("string");
    expect(xml).toMatch(/<x14:dataBar[^>]*axisPosition="middle"/);
    const ref = /<x14:id>([^<]+)<\/x14:id>/.exec(xml)![1];
    expect(xml).toContain(`<x14:cfRule type="dataBar" id="${ref}">`);
    expect(xml.match(/<x14:cfRule type="dataBar"/g)).toHaveLength(1);
  });

  it.runIf(hasSoffice)("LibreOffice nhận thanh dữ liệu và bộ biểu tượng (ODS có calcext:data-bar / icon-set)", async () => {
    const dir = mkdtempSync(path.join(os.tmpdir(), "taki-cf-lo-"));
    const f = path.join(dir, "cf.xlsx");
    writeFileSync(f, await saveXlsx(build()));
    execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${dir}/lo`, "--convert-to", "ods", "--outdir", dir, f], { stdio: "ignore", timeout: 120000 });
    const content = await (await JSZip.loadAsync(readFileSync(path.join(dir, "cf.ods")))).file("content.xml")!.async("string");
    expect(content).toMatch(/calcext:data-bar[^>]*calcext:positive-color="#5b9bd5"/i);
    expect(content).toMatch(/calcext:icon-set[^>]*calcext:icon-set-type="5Quarters"/);
  }, 180000);
});
