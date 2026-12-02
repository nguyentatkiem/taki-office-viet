// Hồi quy từ lượt rà soát thứ hai (PivotTable + chèn/xóa cột): dữ liệu hư cấu.
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import {
  computePivot,
  deleteCols,
  finishPivot,
  insertCols,
  insertRows,
  key,
  loadXlsx,
  newPivotId,
  newSheet,
  newWorkbook,
  renderPivot,
  saveXlsx,
  sortRange,
  type CellModel,
  type PivotModel,
  type WorkbookModel,
} from "../src/index";

const DATA: CellModel["v"][][] = [["Vùng", "SP", "Tiền"], ["Bắc", "Áo", 1], ["Nam", "Quần", 2], ["Trung", "Mũ", 4], ["Bắc", "Mũ", 8]];

async function wbOf(rows: CellModel["v"][][]) {
  const w0 = newWorkbook();
  w0.sheets[0].name = "D";
  rows.forEach((row, r) => row.forEach((v, c) => v !== null && w0.sheets[0].cells.set(key(r, c), { v, t: typeof v === "number" ? "n" : "s" })));
  return loadXlsx(await saveXlsx(w0));
}
const pv = (o: Partial<PivotModel> = {}): PivotModel => ({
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
function place(w: WorkbookModel, p: PivotModel, si = 0) {
  const s = w.sheets[si];
  const r = computePivot(w, p, s.name);
  if (!r.ok) throw new Error(r.error);
  const rr = renderPivot(s, p, r.layout);
  for (const ch of rr.changes) if (ch.after) s.cells.set(ch.k, ch.after);
  else s.cells.delete(ch.k);
  finishPivot(p, r.layout, r.src);
  s.pivots = [...(s.pivots ?? []).filter((x) => x.id !== p.id), p];
}
const valuesOf = (w: WorkbookModel, p: PivotModel, host: string) => {
  const r = computePivot(w, p, host);
  if (!r.ok) throw new Error(r.error);
  return r.layout.cells.filter((c) => typeof c.v === "number").map((c) => c.v);
};

describe("lưu sau khi chèn/xóa cột trên trang không có định nghĩa cột", () => {
  for (const variant of ["sổ mới", "nạp lại", "trang thêm trong phiên"] as const)
    it(variant, async () => {
      let w = newWorkbook();
      w.sheets[0].cells.set(key(0, 0), { v: 1, t: "n" });
      let handle: Awaited<ReturnType<typeof loadXlsx>>["handle"] | undefined;
      if (variant !== "sổ mới") {
        const r = await loadXlsx(await saveXlsx(w));
        w = r.model;
        handle = r.handle;
      }
      let s = w.sheets[0];
      if (variant === "trang thêm trong phiên") {
        s = newSheet("Bảng tổng hợp");
        s.cells.set(key(0, 0), { v: 2, t: "n" });
        w.sheets.push(s);
      }
      insertCols(w, s, 0, 1);
      const bytes = await saveXlsx(w, handle);
      const back = await loadXlsx(bytes);
      const sb = back.model.sheets.find((x) => x.name === s.name)!;
      expect(sb.cells.get(key(0, 1))?.v).toBe(variant === "trang thêm trong phiên" ? 2 : 1);
      // Lưu lần nữa vẫn được.
      await saveXlsx(w, handle);
    });
});

describe("chèn cột trong vùng nguồn → lưu → mở lại", () => {
  it("trường được khớp lại theo tên tiêu đề, số liệu đúng", async () => {
    const { model: w, handle } = await wbOf(DATA);
    const p = pv();
    place(w, p);
    insertCols(w, w.sheets[0], 1, 1);
    w.sheets[0].cells.set(key(0, 1), { v: "Mới", t: "s" });
    const back = await loadXlsx(await saveXlsx(w, handle));
    const p2 = back.model.sheets[0].pivots![0];
    expect(p2.readOnly).toBeUndefined();
    // Tiền giờ ở cột thứ 4 của nguồn mới (A:D).
    expect(p2.values[0].field).toBe(3);
    expect(valuesOf(back.model, p2, "D")).toEqual([9, 2, 4, 15]);
  });
  it("trường đã bị xóa khỏi nguồn → chỉ xem, không tính sai", async () => {
    const { model: w, handle } = await wbOf(DATA);
    const p = pv({ values: [{ field: 2, agg: "sum" }] });
    place(w, p);
    const bytes = await saveXlsx(w, handle);
    // Sửa tiêu đề “Tiền” trong tệp → cache vẫn ghi “Tiền”.
    const back0 = await loadXlsx(bytes);
    back0.model.sheets[0].cells.set(key(0, 2), { v: "Doanh thu", t: "s" });
    const back0bytes = await saveXlsx(back0.model, back0.handle);
    const back = await loadXlsx(back0bytes);
    expect(back.model.sheets[0].pivots![0].readOnly).toContain("Tiền");
  });
});

describe("tùy chọn Tự làm mới được lưu trong tệp", () => {
  it("autoRefresh giữ sau khi lưu/mở lại; Excel bỏ qua phần mở rộng", async () => {
    const { model: w, handle } = await wbOf(DATA);
    const p = pv({ autoRefresh: true });
    place(w, p);
    const bytes = await saveXlsx(w, handle);
    const z = await JSZip.loadAsync(bytes);
    const t = await z.file("xl/pivotTables/pivotTable1.xml")!.async("string");
    expect(t).toMatch(/<extLst><ext uri="\{[0-9A-F-]+\}"[^>]*><taki:pivotOptions autoRefresh="1"\/><\/ext><\/extLst><\/pivotTableDefinition>$/);
    const back = await loadXlsx(bytes);
    expect(back.model.sheets[0].pivots![0].autoRefresh).toBe(true);
    expect(back.model.sheets[0].pivots![0].foreign).toBeUndefined();
  });
});

describe("không chèn/xóa hay sắp xếp cắt ngang PivotTable ở tầng engine", () => {
  it("chèn hàng giữa PivotTable bị chặn; sắp xếp vùng có PivotTable bị chặn", async () => {
    const { model: w } = await wbOf(DATA);
    const p = pv();
    place(w, p);
    const e = p.extent!;
    expect(() => insertRows(w, w.sheets[0], e.r1 + 1, 1)).toThrow(/pivotCut/);
    expect(() => deleteCols(w, w.sheets[0], e.c1 + 1, 1)).toThrow(/pivotCut/);
    expect(() => sortRange(w.sheets[0], { r1: 0, c1: 0, r2: 10, c2: 10 }, 0, "asc", true)).toThrow(/pivotInRange/);
    // Trước PivotTable vẫn được.
    insertRows(w, w.sheets[0], e.r1, 1);
    expect(p.extent!.r1).toBe(e.r1 + 1);
  });
});
