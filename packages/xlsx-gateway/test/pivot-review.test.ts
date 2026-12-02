// Hồi quy cho các lỗi PivotTable do rà soát độc lập phát hiện (XLS-10).
import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import JSZip from "jszip";
import { XMLValidator } from "fast-xml-parser";
import { describe, expect, it } from "vitest";
import {
  computePivot,
  deleteCols,
  finishPivot,
  insertCols,
  key,
  loadXlsx,
  newPivotId,
  newWorkbook,
  parsePivotDefinition,
  pivotPartsXml,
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

function wbOf(rows: CellModel["v"][][]): WorkbookModel {
  const w = newWorkbook();
  const s = w.sheets[0];
  s.name = "D";
  rows.forEach((row, r) => row.forEach((v, c) => v !== null && s.cells.set(key(r, c), { v, t: v instanceof Date ? "d" : typeof v === "number" ? "n" : "s" })));
  return w;
}
const pv = (o: Partial<PivotModel>): PivotModel => ({
  id: newPivotId(),
  name: "PivotTable1",
  source: "'D'!$A$1:$C$5",
  anchor: { r: 0, c: 6 },
  rows: [0],
  cols: [],
  values: [{ field: 2, agg: "sum" }],
  filters: [],
  subtotals: true,
  grandRows: true,
  grandCols: true,
  sort: { by: "label", dir: "asc" },
  ...o,
});
function place(w: WorkbookModel, p: PivotModel) {
  const s = w.sheets[0];
  const r = computePivot(w, p, s.name);
  if (!r.ok) throw new Error(r.error);
  const rr = renderPivot(s, p, r.layout);
  for (const ch of rr.changes) if (ch.after) s.cells.set(ch.k, ch.after);
  else s.cells.delete(ch.k);
  finishPivot(p, r.layout, r.src);
  s.pivots = [...(s.pivots ?? []).filter((x) => x.id !== p.id), p];
  return r;
}
function grid(w: WorkbookModel, p: PivotModel): string[][] {
  const s = w.sheets[0];
  const out: string[][] = [];
  for (let r = p.extent!.r1; r <= p.extent!.r2; r++) {
    const row: string[] = [];
    for (let c = p.extent!.c1; c <= p.extent!.c2; c++) row.push(String(s.cells.get(key(r, c))?.v ?? ""));
    out.push(row);
  }
  return out;
}
const DATA: CellModel["v"][][] = [["Vùng", "SP", "Tiền"], ["Bắc", "Áo", 1], ["Nam", "Quần", 2], ["Trung", "Mũ", 4], ["Bắc", "Mũ", 8]];

describe("PivotTable — hồi quy rà soát", () => {
  it("chèn cột trong vùng nguồn đánh lại chỉ số trường; xóa cột của trường đang dùng thì bỏ trường kèm thông báo", () => {
    const w = wbOf(DATA);
    const p = pv({ rows: [0], cols: [1] });
    place(w, p);
    insertCols(w, w.sheets[0], 1, 1);
    w.sheets[0].cells.set(key(0, 1), { v: "Mới", t: "s" });
    expect(p.source).toBe("'D'!$A$1:$D$5");
    expect(p).toMatchObject({ rows: [0], cols: [2], values: [{ field: 3 }] });
    const r = computePivot(w, p, "D");
    expect(r.ok && r.layout.valueNames[0]).toBe("Tổng Tiền");
    deleteCols(w, w.sheets[0], 2, 1); // xóa cột SP (trường Cột)
    expect(p).toMatchObject({ rows: [0], cols: [], values: [{ field: 2 }] });
    expect(p.notice).toContain("1 trường");
    expect(computePivot(w, p, "D").ok).toBe(true);
  });

  it("bộ lọc nhiều mục lưu mục ẩn: mục mới hiện ra; nhãn chỉ đếm mục còn tồn tại", () => {
    const w = wbOf(DATA);
    const p = pv({ rows: [1], filters: [{ field: 0, include: null, exclude: ["s:trung"] }] });
    place(w, p);
    expect(grid(w, p)[0]).toEqual(["Vùng", "(Nhiều mục)"]);
    // "Nam" đổi thành mục mới "Tây" → vẫn hiện (không bị ẩn), như Excel.
    w.sheets[0].cells.set(key(2, 0), { v: "Tây", t: "s" });
    place(w, p);
    expect(grid(w, p).find((r) => r[0] === "Quần")?.[1]).toBe("2");
  });

  it("mục chọn riêng không còn → (Tất cả), cả ô lẫn tệp (không ghi item)", () => {
    const w = wbOf(DATA);
    const p = pv({ rows: [1], filters: [{ field: 0, include: ["s:nam"] }] });
    place(w, p);
    expect(grid(w, p)[0]).toEqual(["Vùng", "Nam"]);
    w.sheets[0].cells.set(key(2, 0), { v: "Bắc", t: "s" });
    const r = place(w, p);
    expect(grid(w, p)[0]).toEqual(["Vùng", "(Tất cả)"]);
    const xml = pivotPartsXml(p, r.layout, r.src, 1, "D").tableXml;
    expect(/<pageField fld="0" hier="-1"\/>/.test(xml)).toBe(true);
  });

  it("bỏ chọn mọi mục (Tất cả bỏ tích) → từ chối với lỗi rõ ràng", () => {
    const w = wbOf(DATA);
    expect(computePivot(w, pv({ rows: [1], filters: [{ field: 0, include: [] }] }), "D")).toMatchObject({ ok: false, error: "filterEmpty" });
    expect(computePivot(w, pv({ rows: [1], filters: [{ field: 0, include: null, exclude: ["s:bắc", "s:nam", "s:trung"] }] }), "D")).toMatchObject({ ok: false, error: "filterEmpty" });
  });

  it("bộ lọc nhiều mục trên trường nhóm ngày: ghi h=\"1\" cho nhóm, đọc lại đúng", async () => {
    const rows: CellModel["v"][][] = [["Ngày", "SP", "Tiền"]];
    for (let i = 0; i < 12; i++) rows.push([new Date(Date.UTC(2026, i, 5)), i % 2 ? "Áo" : "Mũ", i + 1]);
    const w = wbOf(rows);
    const exclude = Array.from({ length: 10 }, (_, i) => `gm:${i + 3}`);
    const p = pv({ source: "'D'!$A$1:$C$13", rows: [1], filters: [{ field: 0, include: null, exclude }], dateGroups: { 0: "months" } });
    const r = place(w, p);
    expect(grid(w, p).at(-1)).toEqual(["Tổng cộng", "3"]);
    const xml = pivotPartsXml(p, r.layout, r.src, 1, "D").tableXml;
    const pf0 = /<pivotField axis="axisPage"[\s\S]*?<\/pivotField>/.exec(xml)![0];
    expect((pf0.match(/h="1"/g) ?? []).length).toBe(12); // 10 tháng + “<” + “>”
    const back = await loadXlsx(await saveXlsx(w));
    const q = back.model.sheets[0].pivots![0];
    expect(q.readOnly).toBeUndefined();
    expect(q.filters[0].exclude?.sort()).toEqual([...exclude].sort());
  });

  it("100.000 dòng × (5.000 × 7 nhóm): tính và dựng XML mỗi bước dưới 3 giây", () => {
    const rows: CellModel["v"][][] = [["ID", "Nhóm", "Tiền"]];
    for (let i = 0; i < 100000; i++) rows.push([`K${i % 5000}`, `N${i % 7}`, i]);
    const w = wbOf(rows);
    const p = pv({ source: "'D'!$A$1:$C$100001", rows: [0], cols: [1] });
    let t = performance.now();
    const r = computePivot(w, p, "D");
    expect(r.ok).toBe(true);
    expect(performance.now() - t).toBeLessThan(3000);
    if (!r.ok) return;
    t = performance.now();
    finishPivot(p, r.layout, r.src);
    expect(performance.now() - t).toBeLessThan(3000);
  }, 60_000);

  it("PivotTable từ tệp có <filters> → chỉ xem; numFmtId dựng sẵn → định dạng giá trị; bố cục gọn → giữ nguyên văn", () => {
    const table = `<pivotTableDefinition name="P" cacheId="1"><location ref="A3:B5" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/><pivotFields count="2"><pivotField axis="axisRow" showAll="0"><items count="2"><item x="0"/><item t="default"/></items></pivotField><pivotField dataField="1"/></pivotFields><rowFields count="1"><field x="0"/></rowFields><dataFields count="1"><dataField name="Tổng" fld="1" numFmtId="10"/></dataFields>`;
    const cache = `<pivotCacheDefinition><cacheSource type="worksheet"><worksheetSource ref="A1:B9" sheet="S"/></cacheSource><cacheFields count="2"><cacheField name="A"><sharedItems/></cacheField><cacheField name="B"><sharedItems/></cacheField></cacheFields></pivotCacheDefinition>`;
    const withFilters = `${table}<filters count="1"><filter fld="0" type="count" id="1"/></filters></pivotTableDefinition>`;
    expect(parsePivotDefinition(withFilters, cache, "S").reason).toContain("top 10");
    const plain = parsePivotDefinition(`${table}</pivotTableDefinition>`, cache, "S");
    expect(plain.reason).toBeUndefined();
    expect(plain.model.values[0].numFmt).toBe("0.00%");
    expect(plain.model.foreign).toContain("bố cục dạng gọn");
  });

  it("tên trường: giữ khoảng trắng và xuống dòng (thoát &#10;); tên trùng không đụng tên khác", async () => {
    const w = wbOf([["Doanh\nthu", "Tên", "Tên", "Tên2", " X "], [1, "a", "b", "c", 1], [2, "a", "b", "c", 2]]);
    const p = pv({ source: "'D'!$A$1:$E$3", rows: [1], values: [{ field: 0, agg: "sum" }], anchor: { r: 0, c: 8 } });
    const r = place(w, p);
    expect(r.src.headers).toEqual(["Doanh\nthu", "Tên", "Tên3", "Tên2", " X "]);
    const z = await JSZip.loadAsync(await saveXlsx(w));
    const cache = await z.file("xl/pivotCache/pivotCacheDefinition1.xml")!.async("string");
    expect(cache).toContain('<cacheField name="Doanh&#10;thu"');
    expect(cache).toContain('<cacheField name=" X "');
    expect(XMLValidator.validate(cache)).toBe(true);
  });

  it("chữ dài hơn 255 ký tự → longText; ký tự điều khiển bị loại khỏi XML", async () => {
    const w = wbOf([["Tên", "X", "Tiền"], ["Đ".repeat(300), 1, 1], ["a\u0001b", 1, 2]]);
    place(w, pv({ source: "'D'!$A$1:$C$3" }));
    const z = await JSZip.loadAsync(await saveXlsx(w));
    const cache = await z.file("xl/pivotCache/pivotCacheDefinition1.xml")!.async("string");
    expect(/<cacheField name="Tên"[^>]*><sharedItems[^>]*longText="1"/.test(cache)).toBe(true);
    expect(XMLValidator.validate(cache)).toBe(true);
  });

  it("trường nhóm ngày sắp Z→A có sortType=descending", () => {
    const rows: CellModel["v"][][] = [["Ngày", "SP", "Tiền"]];
    for (let i = 0; i < 12; i++) rows.push([new Date(Date.UTC(2026, i, 5)), "Áo", i]);
    const w = wbOf(rows);
    const p = pv({ source: "'D'!$A$1:$C$13", dateGroups: { 0: "quarters" }, sort: { by: "label", dir: "desc" } });
    const r = place(w, p);
    expect(grid(w, p).slice(1, 5).map((x) => x[0])).toEqual(["Quý 4", "Quý 3", "Quý 2", "Quý 1"]);
    expect(/<pivotField axis="axisRow"[^>]*sortType="descending"/.test(pivotPartsXml(p, r.layout, r.src, 1, "D").tableXml)).toBe(true);
  });

  it("Đếm trên nhóm toàn ô trống → ô trống; tổng gần 0 do sai số → 0; lỗi lan ra Tổng", () => {
    const w = wbOf([["K", "V"], ["c", null], ["c", null], ["d", -0.1], ["d", 0.3], ["d", -0.2], ["e", 5]]);
    w.sheets[0].cells.set(key(7, 0), { v: "e", t: "s" });
    w.sheets[0].cells.set(key(7, 1), { v: "#N/A", t: "e" });
    const p = pv({ source: "'D'!$A$1:$B$8", anchor: { r: 0, c: 4 }, values: [{ field: 1, agg: "sum" }, { field: 1, agg: "count" }] });
    place(w, p);
    const g = grid(w, p);
    expect(g.find((r) => r[0] === "c")?.slice(1)).toEqual(["", ""]);
    expect(g.find((r) => r[0] === "d")?.slice(1)).toEqual(["0", "3"]);
    expect(g.find((r) => r[0] === "e")?.slice(1)).toEqual(["#N/A", "2"]);
  });

  it("lưu ghi đúng lần vẽ gần nhất, không tính lại từ nguồn đã đổi (không đè ô người dùng)", async () => {
    const w = wbOf([["Nhóm", "V"], ["a", 1], ["a", 2], ["b", 3], ["b", 4]]);
    const p = pv({ source: "'D'!$A$1:$B$5", anchor: { r: 0, c: 3 }, values: [{ field: 1, agg: "sum" }] });
    place(w, p);
    const s = w.sheets[0];
    s.cells.set(key(5, 3), { v: "Ghi chú quan trọng", t: "s" });
    s.cells.set(key(2, 0), { v: "c", t: "s" });
    s.cells.set(key(4, 0), { v: "d", t: "s" });
    const z = await JSZip.loadAsync(await saveXlsx(w));
    expect(/<location ref="D1:E4"/.test(await z.file("xl/pivotTables/pivotTable1.xml")!.async("string"))).toBe(true);
    const back = await loadXlsx(await z.generateAsync({ type: "uint8array" }));
    expect(back.model.sheets[0].cells.get(key(5, 3))?.v).toBe("Ghi chú quan trọng");
  });

  it("hàng trống cuối vùng nguồn không vào worksheetSource", async () => {
    const w = wbOf([["Nhóm", "Doanh thu"], ["a", 1], ["b", 2]]);
    place(w, pv({ source: "'D'!$A$1:$B$6", anchor: { r: 0, c: 8 }, values: [{ field: 1, agg: "sum" }] }));
    const z = await JSZip.loadAsync(await saveXlsx(w));
    const cache = await z.file("xl/pivotCache/pivotCacheDefinition1.xml")!.async("string");
    expect(cache).toContain('<worksheetSource ref="A1:B3"');
    expect(cache).toContain('recordCount="2"');
  });

  it.runIf(hasSoffice)("LibreOffice mở được các tệp có ký tự đặc biệt, xuống dòng, nhóm lọc", async () => {
    const dir = mkdtempSync(path.join(os.tmpdir(), "taki-pv-rv-"));
    const rows: CellModel["v"][][] = [["Ngày\nghi", "K&<\"'", "Tiền"]];
    for (let i = 0; i < 12; i++) rows.push([new Date(Date.UTC(2026, i, 5)), i % 3 ? "=1+1" : "a\u0001b", i + 1]);
    const w = wbOf(rows);
    place(w, pv({ source: "'D'!$A$1:$C$13", rows: [1], filters: [{ field: 0, include: null, exclude: ["gm:1"] }], dateGroups: { 0: "months" } }));
    const f = path.join(dir, "x.xlsx");
    writeFileSync(f, await saveXlsx(w));
    execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${dir}/lo`, "--convert-to", "ods", "--outdir", dir, f], { stdio: "ignore", timeout: 120000 });
    const ods = await JSZip.loadAsync(readFileSync(path.join(dir, "x.ods")));
    expect(await ods.file("content.xml")!.async("string")).toContain("<table:data-pilot-table ");
  }, 300_000);
});
