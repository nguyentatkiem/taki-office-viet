import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import JSZip from "jszip";
import { XMLValidator } from "fast-xml-parser";
import { describe, expect, it } from "vitest";
import { calcToString, evalCalc, parseCalcFormula } from "../src/pivot-calc";
import { computePivot, finishPivot, insertCols, key, loadXlsx, newPivotId, newWorkbook, renderPivot, saveXlsx, type CellModel, type PivotModel, type WorkbookModel } from "../src/index";

const hasSoffice = (() => {
  try {
    execFileSync("soffice", ["--version"], { stdio: "ignore" });
    return true;
  } catch {
    return false;
  }
})();

const HEAD = ["Vùng", "Tháng", "Số lượng", "Doanh thu", "Kênh bán"];
const REG = ["Bắc", "Nam", "Trung"];
const MON = ["T1", "T2", "T3", "T4"];
/** Dữ liệu hư cấu: 36 dòng; cố ý bỏ trống vài tổ hợp (Trung × T3) để kiểm ô trống. */
function data(): WorkbookModel {
  const w = newWorkbook();
  const s = w.sheets[0];
  s.name = "Dữ liệu";
  HEAD.forEach((h, c) => s.cells.set(key(0, c), { v: h, t: "s" }));
  let r = 1;
  for (let i = 0; i < 40 && r <= 36; i++) {
    const reg = REG[i % 3];
    const mon = MON[Math.floor(i / 3) % 4];
    if (reg === "Trung" && mon === "T3") continue;
    const vals: CellModel["v"][] = [reg, mon, 1 + (i % 5), 100 * (1 + (i % 7)) + i, i % 2 ? "Online" : "Cửa hàng"];
    vals.forEach((v, c) => s.cells.set(key(r, c), { v, t: typeof v === "number" ? "n" : "s" }));
    r++;
  }
  return w;
}
const pivot = (o: Partial<PivotModel> = {}): PivotModel => ({
  id: newPivotId(),
  name: "PivotTable1",
  source: "'Dữ liệu'!$A$1:$E$37",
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
/** Giá trị số đã vẽ (null = trống, chuỗi = lỗi/nhãn). */
function cells(w: WorkbookModel, p: PivotModel): (number | string | null)[][] {
  const s = w.sheets[0];
  const out: (number | string | null)[][] = [];
  for (let r = p.extent!.r1; r <= p.extent!.r2; r++) {
    const row: (number | string | null)[] = [];
    for (let c = p.extent!.c1; c <= p.extent!.c2; c++) {
      const v = s.cells.get(key(r, c))?.v;
      row.push(v === undefined || v === null || v === "" ? null : typeof v === "number" ? v : String(v));
    }
    out.push(row);
  }
  return out;
}
/** Tổng hợp tham chiếu từ dữ liệu nguồn để đối chiếu. */
function sums(w: WorkbookModel, by: (row: CellModel["v"][]) => string, col: number): Map<string, number> {
  const s = w.sheets[0];
  const m = new Map<string, number>();
  for (let r = 1; r <= 36; r++) {
    const row = HEAD.map((_, c) => s.cells.get(key(r, c))?.v ?? null);
    const k = by(row);
    m.set(k, (m.get(k) ?? 0) + Number(row[col]));
  }
  return m;
}

describe("Công thức trường tính toán", () => {
  const H = ["Tiền", "SL", "Đơn giá gốc", "Giảm giá %"];
  it("phân tích tên (không phân biệt hoa thường, nháy đơn), độ ưu tiên, lỗi rõ ràng", () => {
    const r = parseCalcFormula("=tiền / sl - 'Đơn giá gốc' * 2 ^ 2", H);
    expect(r.ok).toBe(true);
    if (!r.ok) return;
    expect(r.refs.sort()).toEqual([0, 1, 2]);
    expect(evalCalc(r.node, (f) => [100, 4, 3][f])).toBe(100 / 4 - 3 * 4);
    expect(calcToString(r.node, H)).toBe("Tiền/SL-'Đơn giá gốc'*2^2");
    expect(parseCalcFormula("Tiền /", H)).toMatchObject({ ok: false });
    expect(parseCalcFormula("Lãi * 2", H)).toMatchObject({ ok: false, error: expect.stringContaining("Lãi") });
    expect(parseCalcFormula("'Giảm giá %' * 0,5", H)).toMatchObject({ ok: true });
    expect(evalCalc((parseCalcFormula("Tiền/SL", H) as unknown as { node: never }).node, () => 0)).toBe("#DIV/0!");
  });
});

describe("PivotTable — trường tính toán và hiển thị giá trị dạng", () => {
  it("trường tính toán = tổng Doanh thu / tổng Số lượng theo nhóm (như Excel), kể cả dòng tổng", () => {
    const w = data();
    const p = pivot({ calcFields: [{ name: "Giá bình quân", formula: "'Doanh thu'/'Số lượng'" }], values: [{ field: 0, calc: 0, agg: "sum" }] });
    place(w, p);
    const dt = sums(w, (r) => String(r[0]), 3);
    const sl = sums(w, (r) => String(r[0]), 2);
    const g = cells(w, p);
    expect(g[0][1]).toBe("Tổng Giá bình quân");
    REG.forEach((reg, i) => {
      expect(g[1 + i][0]).toBe(reg);
      expect(g[1 + i][1]).toBeCloseTo(dt.get(reg)! / sl.get(reg)!, 9);
    });
    const tdt = [...dt.values()].reduce((a, b) => a + b);
    const tsl = [...sl.values()].reduce((a, b) => a + b);
    expect(g[4][1]).toBeCloseTo(tdt / tsl, 9);
  });

  it("% của tổng chung / tổng hàng / tổng cột: tổng mỗi chiều = 100%", () => {
    const w = data();
    for (const type of ["percentOfTotal", "percentOfRow", "percentOfCol"] as const) {
      const p = pivot({ rows: [0], cols: [1], values: [{ field: 3, agg: "sum", showAs: { type } }], anchor: { r: 0, c: 7 } });
      const ws = data();
      place(ws, p);
      const g = cells(ws, p);
      const last = g.length - 1;
      const lastCol = g[0].length - 1;
      if (type === "percentOfTotal") expect(g[last][lastCol]).toBeCloseTo(1, 12);
      if (type === "percentOfRow") for (let r = 2; r <= last; r++) expect(g[r][lastCol]).toBeCloseTo(1, 12);
      if (type === "percentOfCol") for (let c = 1; c <= lastCol; c++) expect(g[last][c]).toBeCloseTo(1, 12);
      expect(ws.sheets[0].cells.get(key(p.extent!.r1 + 2, p.extent!.c1 + 1))?.numFmt).toBe("0.00%");
    }
    void w;
  });

  it("cộng dồn theo Tháng; chênh lệch so với tháng trước; % chênh lệch so với T1", () => {
    const w = data();
    const p = pivot({
      rows: [1],
      values: [
        { field: 3, agg: "sum", name: "DT" },
        { field: 3, agg: "sum", name: "Cộng dồn", showAs: { type: "runTotal", baseField: 1 } },
        { field: 3, agg: "sum", name: "So tháng trước", showAs: { type: "difference", baseField: 1, baseItem: "prev" } },
        { field: 3, agg: "sum", name: "% so T1", showAs: { type: "percentDiff", baseField: 1, baseItem: "s:t1" } },
      ],
    });
    place(w, p);
    const g = cells(w, p);
    // Hàng 0: "Giá trị"; hàng 1: tên trường; dữ liệu từ hàng 2.
    const dt = MON.map((_, i) => g[2 + i][1] as number);
    let run = 0;
    MON.forEach((m, i) => {
      expect(g[2 + i][0]).toBe(m);
      run += dt[i];
      expect(g[2 + i][2]).toBeCloseTo(run, 9);
      if (i === 0) expect([g[2][3], g[2][4]]).toEqual([null, null]);
      else {
        expect(g[2 + i][3]).toBeCloseTo(dt[i] - dt[i - 1], 9);
        expect(g[2 + i][4]).toBeCloseTo((dt[i] - dt[0]) / dt[0], 12);
      }
    });
    // Tổng chung: cộng dồn / chênh lệch để trống như Excel.
    expect(g[6].slice(2)).toEqual([null, null, null]);
  });

  it("lưu → đọc lại: trường tính toán và hiển thị dạng giữ nguyên, sửa được; XML hợp lệ", async () => {
    const w = data();
    const p = pivot({
      rows: [0],
      cols: [4],
      calcFields: [{ name: "Giá bình quân", formula: "'Doanh thu'/'Số lượng'" }],
      values: [
        { field: 0, calc: 0, agg: "sum" },
        { field: 3, agg: "sum", name: "Tỉ trọng", showAs: { type: "percentOfTotal" } },
        { field: 3, agg: "sum", name: "Chênh lệch so Bắc", showAs: { type: "difference", baseField: 0, baseItem: "s:bắc" } },
      ],
    });
    place(w, p);
    const bytes = await saveXlsx(w);
    const z = await JSZip.loadAsync(bytes);
    const cache = await z.file("xl/pivotCache/pivotCacheDefinition1.xml")!.async("string");
    const table = await z.file("xl/pivotTables/pivotTable1.xml")!.async("string");
    expect(XMLValidator.validate(cache)).toBe(true);
    expect(XMLValidator.validate(table)).toBe(true);
    expect(cache).toContain(`<cacheField name="Giá bình quân" numFmtId="0" formula="'Doanh thu'/'Số lượng'" databaseField="0"/>`);
    expect(cache).toContain('<cacheFields count="6">');
    expect(table).toContain('<pivotFields count="6">');
    expect(table).toMatch(/<dataField name="Tổng Giá bình quân" fld="5" baseField="0" baseItem="0"/);
    expect(table).toMatch(/<dataField name="Tỉ trọng" fld="3" showDataAs="percentOfTotal"/);
    expect(table).toMatch(/<dataField name="Chênh lệch so Bắc" fld="3" showDataAs="difference" baseField="0" baseItem="0"/);
    const r = await loadXlsx(bytes);
    const q = r.model.sheets[0].pivots![0];
    expect(q.readOnly).toBeUndefined();
    expect(q.calcFields).toEqual([{ name: "Giá bình quân", formula: "'Doanh thu'/'Số lượng'" }]);
    expect(q.values.map((v) => ({ calc: v.calc, showAs: v.showAs }))).toEqual([
      { calc: 0, showAs: undefined },
      { calc: undefined, showAs: { type: "percentOfTotal" } },
      { calc: undefined, showAs: { type: "difference", baseField: 0, baseItem: "s:bắc" } },
    ]);
    // Tính lại từ định nghĩa đọc được → cùng số.
    const before = cells(w, p);
    const again = computePivot(r.model, q, r.model.sheets[0].name);
    expect(again.ok).toBe(true);
    const s2 = r.model.sheets[0];
    renderPivot(s2, q, (again as unknown as { layout: never }).layout);
    expect(cells(r.model, q)).toEqual(before);
  });

  it("chèn cột trong vùng nguồn: trường tính toán (theo tên) vẫn đúng, trường gốc dời theo", () => {
    const w = data();
    const p = pivot({ rows: [1], calcFields: [{ name: "GBQ", formula: "'Doanh thu'/'Số lượng'" }], values: [{ field: 0, calc: 0, agg: "sum" }, { field: 3, agg: "sum", showAs: { type: "runTotal", baseField: 1 } }] });
    place(w, p);
    insertCols(w, w.sheets[0], 1, 1);
    expect(p.rows).toEqual([2]);
    expect(p.values[0]).toMatchObject({ calc: 0 });
    expect(p.values[1]).toMatchObject({ field: 4, showAs: { baseField: 2 } });
    w.sheets[0].cells.set(key(0, 1), { v: "Cột mới", t: "s" });
    expect(computePivot(w, p, w.sheets[0].name).ok).toBe(true);
  });

  it("lỗi: công thức sai / trùng tên / chênh lệch mà trường gốc không ở Hàng-Cột", () => {
    const w = data();
    expect(computePivot(w, pivot({ calcFields: [{ name: "X", formula: "Doanh thu /" }], values: [{ field: 0, calc: 0, agg: "sum" }] }), "Dữ liệu")).toMatchObject({ ok: false, error: "calcInvalid" });
    expect(computePivot(w, pivot({ calcFields: [{ name: "Vùng", formula: "1" }], values: [{ field: 0, calc: 0, agg: "sum" }] }), "Dữ liệu")).toMatchObject({ ok: false, error: "calcInvalid" });
    expect(computePivot(w, pivot({ values: [{ field: 3, agg: "sum", showAs: { type: "runTotal", baseField: 4 } }] }), "Dữ liệu")).toMatchObject({ ok: false, error: "showAsBase" });
  });

  it.runIf(hasSoffice)("LibreOffice tính lại PivotTable có hiển thị dạng % / chênh lệch / cộng dồn ra cùng số", async () => {
    const dir = mkdtempSync(path.join(os.tmpdir(), "taki-pivot-sa-"));
    const scenarios: Record<string, Partial<PivotModel>> = {
      pctTotal: { rows: [0], cols: [4], values: [{ field: 3, agg: "sum", showAs: { type: "percentOfTotal" } }] },
      pctRow: { rows: [0], cols: [4], values: [{ field: 3, agg: "sum", showAs: { type: "percentOfRow" } }] },
      pctCol: { rows: [0], cols: [4], values: [{ field: 3, agg: "sum", showAs: { type: "percentOfCol" } }] },
      runTotal: { rows: [1], values: [{ field: 3, agg: "sum", showAs: { type: "runTotal", baseField: 1 } }] },
      diffPrev: { rows: [1], values: [{ field: 3, agg: "sum", showAs: { type: "difference", baseField: 1, baseItem: "prev" } }] },
      diffItem: { rows: [0], values: [{ field: 3, agg: "sum", showAs: { type: "difference", baseField: 0, baseItem: "s:nam" } }] },
      pctDiffItem: { rows: [0], values: [{ field: 3, agg: "sum", showAs: { type: "percentDiff", baseField: 0, baseItem: "s:bắc" } }] },
    };
    let i = 0;
    for (const [name, o] of Object.entries(scenarios)) {
      const w = data();
      const p = pivot(o);
      place(w, p);
      const f = path.join(dir, `${i++}.xlsx`);
      writeFileSync(f, await saveXlsx(w));
      execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${dir}/lo`, "--convert-to", "csv", "--outdir", dir, f], { stdio: "ignore", timeout: 120000 });
      const lo = readFileSync(f.replace(/xlsx$/, "csv"), "utf8").split("\n");
      const mine = cells(w, p);
      mine.forEach((row, r) => {
        const loRow = (lo[p.extent!.r1 + r] ?? "").split(",").slice(7);
        row.forEach((v, c) => {
          if (typeof v !== "number") return;
          // LibreOffice xuất CSV theo định dạng hiển thị: "12.34%" hoặc số.
          const raw = (loRow[c] ?? "").replace(/"/g, "");
          const n = raw.endsWith("%") ? Number(raw.slice(0, -1)) / 100 : Number(raw);
          expect(n, `${name} ô ${r},${c}: LO=${raw}`).toBeCloseTo(v, raw.endsWith("%") ? 4 : 2);
        });
      });
    }
  }, 600_000);
});

describe("Trường tính toán khi mở bằng LibreOffice", () => {
  // Hành vi đã kiểm (LibreOffice 7.x/24.x): khi mở, LO luôn dựng lại PivotTable từ định nghĩa (dù có refreshOnLoad hay không)
  // và BỎ trường giá trị là trường tính toán (LO không hỗ trợ). Các trường giá trị thường vẫn đúng số. Excel tính lại đủ.
  // Kiểm này ghi lại chính xác giới hạn để phát hiện khi LO thay đổi hành vi.
  it.runIf(hasSoffice)("LibreOffice giữ đúng số trường thường, bỏ cột trường tính toán (giới hạn LO, đã ghi tài liệu)", async () => {
    const dir = mkdtempSync(path.join(os.tmpdir(), "taki-pivot-cf-"));
    const w = data();
    const p = pivot({ rows: [0], calcFields: [{ name: "Giá bình quân", formula: "'Doanh thu'/'Số lượng'" }], values: [{ field: 3, agg: "sum" }, { field: 0, calc: 0, agg: "sum" }] });
    place(w, p);
    const f = path.join(dir, "cf.xlsx");
    writeFileSync(f, await saveXlsx(w));
    execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${dir}/lo`, "--convert-to", "csv", "--outdir", dir, f], { stdio: "ignore", timeout: 120000 });
    const lo = readFileSync(f.replace(/xlsx$/, "csv"), "utf8").split("\n").map((l) => l.split(",").slice(p.extent!.c1).map((x) => x.replace(/"/g, "")));
    const mine = cells(w, p);
    for (const reg of ["Bắc", "Nam", "Trung"]) {
      const m = mine.find((r) => r[0] === reg)!;
      const l = lo.find((r) => r[0] === reg)!;
      expect(Number(l[1]), reg).toBeCloseTo(m[1] as number, 2);
    }
    expect(lo.flat().some((x) => x.includes("Giá bình quân"))).toBe(false);
  }, 300_000);
});
