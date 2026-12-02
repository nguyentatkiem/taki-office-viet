import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import JSZip from "jszip";
import { XMLValidator } from "fast-xml-parser";
import { describe, expect, it } from "vitest";
import {
  computePivot,
  deleteRows,
  finishPivot,
  insertRows,
  key,
  loadXlsx,
  newPivotId,
  newWorkbook,
  parsePivotDefinition,
  pivotAt,
  renameSheet,
  renderPivot,
  saveXlsx,
  type CellModel,
  type PivotModel,
  type WorkbookModel,
} from "../src/index";

const hasSoffice = (() => {
  try {
    execFileSync("soffice", ["--version"], { stdio: "ignore" });
    return true;
  } catch {
    return false;
  }
})();

const REG = ["Bắc", "Nam", "Trung"];
const PROD = ["Áo", "Quần", "Mũ"];
/** Dữ liệu bán hàng hư cấu: 40 dòng, có ngày, số lẻ, kênh. */
function sales(): WorkbookModel {
  const w = newWorkbook();
  const s = w.sheets[0];
  s.name = "Dữ liệu";
  ["Vùng", "Sản phẩm", "Ngày", "Doanh thu", "Kênh"].forEach((h, c) => s.cells.set(key(0, c), { v: h, t: "s" }));
  for (let i = 1; i <= 40; i++) {
    const vals: CellModel["v"][] = [REG[i % 3], PROD[Math.floor(i / 3) % 3], new Date(Date.UTC(2026, i % 6, 1 + (i % 27))), i * 10 + (i % 4) * 0.5, i % 2 ? "Online" : "Cửa hàng"];
    vals.forEach((v, c) => s.cells.set(key(i, c), { v, t: v instanceof Date ? "d" : typeof v === "number" ? "n" : "s" }));
  }
  return w;
}
const pivot = (o: Partial<PivotModel> = {}): PivotModel => ({
  id: newPivotId(),
  name: "PivotTable1",
  source: "'Dữ liệu'!$A$1:$E$41",
  anchor: { r: 0, c: 7 },
  rows: [0],
  cols: [],
  values: [{ field: 3, agg: "sum" }],
  filters: [],
  subtotals: true,
  grandRows: true,
  grandCols: true,
  sort: { by: "label", dir: "asc" },
  ...o,
});
/** Tính + vẽ + gắn PivotTable vào sheet đầu. */
function place(w: WorkbookModel, p: PivotModel) {
  const s = w.sheets[0];
  const r = computePivot(w, p, s.name);
  if (!r.ok) throw new Error(r.error);
  const rr = renderPivot(s, p, r.layout);
  for (const ch of rr.changes) if (ch.after) s.cells.set(ch.k, ch.after);
  else s.cells.delete(ch.k);
  finishPivot(p, r.layout, r.src);
  s.pivots = [...(s.pivots ?? []), p];
  return r.layout;
}
function grid(w: WorkbookModel, p: PivotModel): string[][] {
  const s = w.sheets[0];
  const out: string[][] = [];
  for (let r = p.extent!.r1; r <= p.extent!.r2; r++) {
    const row: string[] = [];
    for (let c = p.extent!.c1; c <= p.extent!.c2; c++) {
      const v = s.cells.get(key(r, c))?.v;
      row.push(typeof v === "number" ? String(Math.round(v * 100) / 100) : String(v ?? ""));
    }
    out.push(row);
  }
  return out;
}

describe("PivotTable — tính toán", () => {
  it("gộp mục không phân biệt hoa thường; ô trống thành (trống); chữ trông như số bị bỏ qua và được đếm để cảnh báo", () => {
    const w = newWorkbook();
    const s = w.sheets[0];
    const data: CellModel["v"][][] = [["Khách", "Tiền"], ["Công ty Hà", 100], ["công ty hà", 50], [null, 7], ["Lan", "1.250.000"], ["Lan", 3]];
    data.forEach((row, r) => row.forEach((v, c) => v !== null && s.cells.set(key(r, c), { v, t: typeof v === "number" ? "n" : "s" })));
    const p = pivot({ source: `'${s.name}'!A1:B6`, anchor: { r: 0, c: 4 }, values: [{ field: 1, agg: "sum" }, { field: 1, agg: "count" }] });
    const lay = place(w, p);
    expect(lay.textNumbers).toBe(1);
    const g = grid(w, p);
    expect(g.find((r) => r[0] === "Công ty Hà")?.slice(1)).toEqual(["150", "2"]);
    expect(g.find((r) => r[0] === "Lan")?.slice(1)).toEqual(["3", "2"]);
    expect(g.find((r) => r[0] === "(trống)")?.slice(1)).toEqual(["7", "1"]);
    expect(g.at(-1)).toEqual(["Tổng cộng", "160", "5"]);
  });

  it("nhóm ngày theo tháng/quý/năm; trung bình, nhỏ nhất, lớn nhất", () => {
    const w = sales();
    const p = pivot({ rows: [2], dateGroups: { 2: "quarters" }, values: [{ field: 3, agg: "average" }, { field: 3, agg: "min" }, { field: 3, agg: "max" }] });
    place(w, p);
    const g = grid(w, p);
    expect(g.map((r) => r[0])).toEqual(["", "Ngày", "Quý 1", "Quý 2", "Tổng cộng"]);
    expect(g[1].slice(1)).toEqual(["Trung bình Doanh thu", "Nhỏ nhất Doanh thu", "Lớn nhất Doanh thu"]);
    const m = pivot({ rows: [2], dateGroups: { 2: "months" } });
    const w2 = sales();
    place(w2, m);
    expect(grid(w2, m).map((r) => r[0]).slice(1, 7)).toEqual(["Tháng 1", "Tháng 2", "Tháng 3", "Tháng 4", "Tháng 5", "Tháng 6"]);
  });

  it("từ chối cấu hình sai: không có giá trị, một trường ở hai vùng, nhóm cột không phải ngày, tiêu đề trống", () => {
    const w = sales();
    expect(computePivot(w, pivot({ values: [] }), "Dữ liệu")).toMatchObject({ ok: false, error: "noValues" });
    expect(computePivot(w, pivot({ rows: [0], cols: [0] }), "Dữ liệu")).toMatchObject({ ok: false, error: "fieldTwice" });
    expect(computePivot(w, pivot({ rows: [0], dateGroups: { 0: "months" } }), "Dữ liệu")).toMatchObject({ ok: false, error: "groupNotDate" });
    w.sheets[0].cells.delete(key(0, 4));
    expect(computePivot(w, pivot(), "Dữ liệu")).toMatchObject({ ok: false, error: "headerBlank" });
  });

  it("sắp theo giá trị giảm dần và theo nhãn Z→A", () => {
    const w = sales();
    const p = pivot({ rows: [1], sort: { by: "value", dir: "desc" } });
    place(w, p);
    const nums = grid(w, p).slice(1, -1).map((r) => Number(r[1]));
    expect([...nums].sort((a, b) => b - a)).toEqual(nums);
    const w2 = sales();
    const q = pivot({ rows: [1], sort: { by: "label", dir: "desc" } });
    place(w2, q);
    expect(grid(w2, q).slice(1, -1).map((r) => r[0])).toEqual(["Quần", "Mũ", "Áo"]);
  });

  it("vùng mới đè lên dữ liệu ngoài PivotTable được báo; ô trong PivotTable được nhận ra", () => {
    const w = sales();
    w.sheets[0].cells.set(key(3, 8), { v: "ghi chú", t: "s" });
    const p = pivot();
    const r = computePivot(w, p, "Dữ liệu");
    if (!r.ok) throw new Error();
    expect(renderPivot(w.sheets[0], p, r.layout).overlap).toEqual(["I4"]);
    const w2 = sales();
    const q = pivot();
    place(w2, q);
    expect(pivotAt(w2.sheets[0], 1, 7)?.id).toBe(q.id);
    expect(pivotAt(w2.sheets[0], 1, 3)).toBeUndefined();
  });
});

describe("PivotTable — OOXML", () => {
  const scenarios: Record<string, Partial<PivotModel>> = {
    "hai trường hàng + cột, tổng phụ": { rows: [0, 1], cols: [4] },
    "bộ lọc một mục": { rows: [1], filters: [{ field: 4, include: ["s:online"] }], anchor: { r: 2, c: 7 } },
    "bộ lọc nhiều mục": { rows: [1], filters: [{ field: 0, include: ["s:bắc", "s:nam"] }], anchor: { r: 2, c: 7 } },
    "nhóm tháng, hai giá trị": { rows: [2], dateGroups: { 2: "months" }, values: [{ field: 3, agg: "average" }, { field: 3, agg: "max" }] },
    "sắp theo giá trị": { rows: [1], sort: { by: "value", dir: "desc" } },
    "không có trường hàng": { rows: [], cols: [0] },
    "hai trường cột": { rows: [1], cols: [0, 4] },
    "không tổng phụ, không tổng cộng": { rows: [0, 1], cols: [4], subtotals: false, grandRows: false, grandCols: false },
  };

  it("mọi phần pivot là XML hợp lệ, có quan hệ và content type đầy đủ", async () => {
    const w = sales();
    place(w, pivot({ rows: [0, 1], cols: [4], values: [{ field: 3, agg: "sum" }, { field: 3, agg: "count" }], filters: [] }));
    const zip = await JSZip.loadAsync(await saveXlsx(w));
    const names = Object.keys(zip.files);
    for (const n of ["xl/pivotTables/pivotTable1.xml", "xl/pivotCache/pivotCacheDefinition1.xml", "xl/pivotCache/pivotCacheRecords1.xml"]) {
      expect(names).toContain(n);
      expect(XMLValidator.validate(await zip.file(n)!.async("string"))).toBe(true);
    }
    const ct = await zip.file("[Content_Types].xml")!.async("string");
    expect(ct).toContain("pivotTable+xml");
    expect(ct).toContain("pivotCacheDefinition+xml");
    expect(await zip.file("xl/workbook.xml")!.async("string")).toMatch(/<pivotCaches><pivotCache cacheId="\d+" r:id="rId\d+"\/><\/pivotCaches>/);
    expect(await zip.file("xl/worksheets/_rels/sheet1.xml.rels")!.async("string")).toContain("relationships/pivotTable");
    const cache = await zip.file("xl/pivotCache/pivotCacheDefinition1.xml")!.async("string");
    expect(cache).toContain('refreshOnLoad="1"');
    expect(cache).toContain(`<worksheetSource ref="A1:E41" sheet="Dữ liệu"/>`);
  });

  it.runIf(hasSoffice)("LibreOffice nhận PivotTable và tính lại ra cùng số với ô đã ghi (8 bố cục)", async () => {
    const dir = mkdtempSync(path.join(os.tmpdir(), "taki-pivot-"));
    for (const [name, o] of Object.entries(scenarios)) {
      const w = sales();
      const p = pivot(o);
      place(w, p);
      const f = path.join(dir, `${Object.keys(scenarios).indexOf(name)}.xlsx`);
      writeFileSync(f, await saveXlsx(w));
      execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${dir}/lo`, "--convert-to", "csv", "--outdir", dir, f], { stdio: "ignore", timeout: 120000 });
      const lo = readFileSync(f.replace(/xlsx$/, "csv"), "utf8").split("\n");
      const mine = grid(w, p);
      // So số: LibreOffice tính lại PivotTable khi mở (nhãn tổng của LibreOffice khác chữ “Tổng cộng”).
      mine.forEach((row, i) => {
        const loRow = (lo[p.extent!.r1 + i] ?? "").split(",").slice(7);
        row.forEach((v, j) => {
          if (/^-?\d+(\.\d+)?$/.test(v)) expect(Math.round(Number(loRow[j]) * 100) / 100, `${name} ô ${i},${j}`).toBe(Number(v));
        });
      });
      execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${dir}/lo`, "--convert-to", "ods", "--outdir", dir, f], { stdio: "ignore", timeout: 120000 });
      const ods = await JSZip.loadAsync(readFileSync(f.replace(/xlsx$/, "ods")));
      expect(await ods.file("content.xml")!.async("string"), name).toContain('<table:data-pilot-table table:name="PivotTable1"');
    }
  }, 600_000);
});

describe("PivotTable — đọc lại và thao tác cấu trúc", () => {
  it("PivotTable đã lưu đọc lại thành định nghĩa sửa được và ghi nguyên văn khi không sửa", async () => {
    const w = sales();
    place(w, pivot({ rows: [0], cols: [4], filters: [{ field: 1, include: ["s:áo"] }], anchor: { r: 2, c: 7 }, values: [{ field: 3, agg: "sum", name: "Doanh số" }] }));
    const bytes = await saveXlsx(w);
    const r = await loadXlsx(bytes);
    expect(r.warnings).not.toContain("pivotsMayBeLost");
    const p = r.model.sheets[0].pivots![0];
    expect(p.readOnly).toBeUndefined();
    expect(p).toMatchObject({ rows: [0], cols: [4], filters: [{ field: 1, include: ["s:áo"] }], values: [{ field: 3, agg: "sum", name: "Doanh số" }], anchor: { r: 2, c: 7 } });
    const z1 = await JSZip.loadAsync(bytes);
    const z2 = await JSZip.loadAsync(await saveXlsx(r.model, r.handle));
    expect(await z2.file("xl/pivotTables/pivotTable1.xml")!.async("string")).toBe(await z1.file("xl/pivotTables/pivotTable1.xml")!.async("string"));
  });

  it("trường tính toán từ tệp → sửa được (cacheField formula, databaseField=0)", () => {
    const table = `<pivotTableDefinition name="P" cacheId="1"><location ref="A3:B5" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/><pivotFields count="2"><pivotField axis="axisRow"/><pivotField dataField="1"/></pivotFields><rowFields count="1"><field x="0"/></rowFields><dataFields count="1"><dataField name="Tổng" fld="1"/></dataFields></pivotTableDefinition>`;
    const cache = `<pivotCacheDefinition><cacheSource type="worksheet"><worksheetSource ref="A1:B9" sheet="S"/></cacheSource><cacheFields count="2"><cacheField name="A"/><cacheField name="B" formula="A*2" databaseField="0"/></cacheFields></pivotCacheDefinition>`;
    const r = parsePivotDefinition(table, cache, "S");
    expect(r.reason).toBeUndefined();
    expect(r.model.calcFields).toEqual([{ name: "B", formula: "A*2" }]);
    expect(r.model.values[0]).toMatchObject({ calc: 0, agg: "sum" });
  });

  it("chèn/xóa hàng dời vị trí và vùng nguồn; đổi tên sheet cập nhật nguồn; bản lưu vẫn hợp lệ", async () => {
    const w = sales();
    const p = pivot({ anchor: { r: 0, c: 7 } });
    place(w, p);
    insertRows(w, w.sheets[0], 0, 2);
    expect(p.anchor.r).toBe(2);
    expect(p.source).toBe("'Dữ liệu'!$A$3:$E$43");
    deleteRows(w, w.sheets[0], 10, 1);
    expect(p.source).toBe("'Dữ liệu'!$A$3:$E$42");
    renameSheet(w, w.sheets[0], "Bán hàng");
    expect(p.source).toBe("'Bán hàng'!$A$3:$E$42");
    const r = await loadXlsx(await saveXlsx(w));
    expect(r.model.sheets[0].pivots?.[0]).toMatchObject({ source: "'Bán hàng'!A3:E42", anchor: { r: 2, c: 7 } });
  });

  it("nguồn không còn (sheet bị xóa) → bỏ phần pivot, giữ ô kết quả", async () => {
    const w = sales();
    const host = { ...w.sheets[0], name: "Báo cáo", cells: new Map(), pivots: undefined } as typeof w.sheets[0];
    w.sheets.push(host);
    const p = pivot({ anchor: { r: 0, c: 0 } });
    const r = computePivot(w, p, "Báo cáo");
    if (!r.ok) throw new Error();
    for (const ch of renderPivot(host, p, r.layout).changes) if (ch.after) host.cells.set(ch.k, ch.after);
    finishPivot(p, r.layout, r.src);
    host.pivots = [p];
    w.sheets.splice(0, 1);
    const zip = await JSZip.loadAsync(await saveXlsx(w));
    expect(Object.keys(zip.files).some((n) => n.startsWith("xl/pivot"))).toBe(false);
    const back = await loadXlsx(await zip.generateAsync({ type: "uint8array" }));
    expect(back.model.sheets[0].cells.get(key(0, 0))?.v).toBe("Vùng");
  });

  it.runIf(hasSoffice)("PivotTable do LibreOffice ghi: đọc được, lưu lại LibreOffice vẫn nhận", async () => {
    const dir = mkdtempSync(path.join(os.tmpdir(), "taki-pivot-lo-"));
    const w = sales();
    place(w, pivot({ rows: [0, 1], cols: [4] }));
    const f = path.join(dir, "goc.xlsx");
    writeFileSync(f, await saveXlsx(w));
    execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${dir}/lo`, "--convert-to", "ods", "--outdir", dir, f], { stdio: "ignore", timeout: 120000 });
    execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${dir}/lo`, "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", path.join(dir, "lo-out"), path.join(dir, "goc.ods")], { stdio: "ignore", timeout: 120000 });
    const r = await loadXlsx(new Uint8Array(readFileSync(path.join(dir, "lo-out", "goc.xlsx"))));
    const p = r.model.sheets[0].pivots?.[0];
    expect(p?.rows).toEqual([0, 1]);
    const out = path.join(dir, "lai.xlsx");
    writeFileSync(out, await saveXlsx(r.model, r.handle));
    execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${dir}/lo`, "--convert-to", "ods", "--outdir", path.join(dir, "o2"), out], { stdio: "ignore", timeout: 120000 });
    const ods = await JSZip.loadAsync(readFileSync(path.join(dir, "o2", "lai.ods")));
    expect(await ods.file("content.xml")!.async("string")).toContain("<table:data-pilot-table ");
  }, 300_000);
});
