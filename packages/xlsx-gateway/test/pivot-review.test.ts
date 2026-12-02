// Hồi quy rà soát PivotTable: cộng dồn / chênh lệch theo thứ tự hiển thị, công thức NFD, lũy thừa kết hợp trái,
// tên trường giống địa chỉ ô, trường tính toán dùng trường tính toán khác → chỉ xem. Dữ liệu hư cấu.
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { calcToString, evalCalc, parseCalcFormula } from "../src/pivot-calc";
import { computePivot, finishPivot, key, loadXlsx, newPivotId, newWorkbook, renderPivot, saveXlsx, type PivotModel, type WorkbookModel } from "../src/index";

function data(): WorkbookModel {
  const w = newWorkbook();
  const s = w.sheets[0];
  s.name = "D";
  ["Mục", "Tiền", "SL"].forEach((h, c) => s.cells.set(key(0, c), { v: h, t: "s" }));
  ([["a", 10, 1], ["b", 50, 2], ["c", 30, 3], ["d", 5, 1]] as const).forEach((r, i) => r.forEach((v, c) => s.cells.set(key(i + 1, c), { v, t: typeof v === "number" ? "n" : "s" })));
  return w;
}
const pv = (o: Partial<PivotModel>): PivotModel => ({ id: newPivotId(), name: "P", source: "D!$A$1:$C$5", anchor: { r: 0, c: 6 }, rows: [0], cols: [], values: [{ field: 1, agg: "sum" }], filters: [], subtotals: true, grandRows: true, grandCols: true, sort: { by: "label", dir: "asc" }, ...o });
function grid(w: WorkbookModel, p: PivotModel) {
  const r = computePivot(w, p, "D");
  if (!r.ok) throw new Error(r.error);
  const s = w.sheets[0];
  for (const ch of renderPivot(s, p, r.layout).changes) if (ch.after) s.cells.set(ch.k, ch.after);
  else s.cells.delete(ch.k);
  finishPivot(p, r.layout, r.src);
  const out: unknown[][] = [];
  for (let rr = p.extent!.r1; rr <= p.extent!.r2; rr++) {
    const row: unknown[] = [];
    for (let c = p.extent!.c1; c <= p.extent!.c2; c++) row.push(s.cells.get(key(rr, c))?.v ?? null);
    out.push(row);
  }
  return out;
}

describe("Rà soát PivotTable", () => {
  it("sắp theo giá trị giảm dần: cộng dồn và chênh lệch với mục trước theo thứ tự hiển thị", () => {
    const g = grid(data(), pv({ sort: { by: "value", dir: "desc" }, values: [{ field: 1, agg: "sum" }, { field: 1, agg: "sum", name: "RT", showAs: { type: "runTotal", baseField: 0 } }, { field: 1, agg: "sum", name: "Prev", showAs: { type: "difference", baseField: 0, baseItem: "prev" } }] }));
    const body = g.filter((r) => ["a", "b", "c", "d"].includes(r[0] as string));
    expect(body.map((r) => r[0])).toEqual(["b", "c", "a", "d"]);
    expect(body.map((r) => r[2])).toEqual([50, 80, 90, 95]);
    expect(body.map((r) => r[3])).toEqual([null, -20, -20, -5]);
  });

  it("công thức: NFD, dấu kết hợp, lũy thừa trái, tên giống ô/giá trị logic được trích nháy", () => {
    expect(parseCalcFormula("Tiền/SL".normalize("NFD"), ["Tiền", "SL"]).ok).toBe(true);
    const n = parseCalcFormula("2^3^2", []);
    expect(n.ok && evalCalc(n.node, () => 0)).toBe(64);
    for (const h of ["A1", "TRUE", "R1C1"]) {
      const p = parseCalcFormula(`'${h}'*2`, [h]);
      expect(p.ok && calcToString(p.node, [h])).toBe(`'${h}'*2`);
    }
    const q = parseCalcFormula("2^(3^2)", []);
    expect(q.ok && calcToString(q.node, [])).toBe("2^(3^2)");
  });

  it("trường tính toán trong tệp dùng trường tính toán khác → PivotTable chỉ xem", async () => {
    const w = data();
    const p = pv({ calcFields: [{ name: "Giá", formula: "Tiền/SL" }, { name: "Giá2", formula: "Tiền*2" }], values: [{ field: 0, calc: 0, agg: "sum" }, { field: 0, calc: 1, agg: "sum" }] });
    grid(w, p);
    w.sheets[0].pivots = [p];
    const z = await JSZip.loadAsync(await saveXlsx(w));
    const cp = Object.keys(z.files).find((f) => /pivotCacheDefinition\d*\.xml$/.test(f))!;
    z.file(cp, (await z.file(cp)!.async("string")).replace(/formula="Tiền\*2"/, 'formula="Giá*2"'));
    const l = await loadXlsx(await z.generateAsync({ type: "uint8array" }));
    expect(l.model.sheets[0].pivots![0].readOnly).toMatch(/Giá2/);
  });
});
