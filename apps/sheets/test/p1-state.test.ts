import { describe, expect, it } from "vitest";
import { chartData, key, layoutSource, loadXlsx, newChart, newWorkbook, saveXlsx, setDefinedName, type WorkbookModel } from "@taki/xlsx-gateway";
import { filterFromSheet, restoreWorkbook, snapWorkbook, syncFilterToSheet, type FilterState } from "../src/state";

function sample(): WorkbookModel {
  const m = newWorkbook();
  const s = m.sheets[0];
  s.name = "Doanh thu";
  const rows: (string | number)[][] = [["Tháng", "Doanh thu", "Kênh"], ["T1", 120, "Online"], ["T2", 150, "Cửa hàng"], ["T3", 90, "Online"], ["T4", 200, "Đại lý"]];
  rows.forEach((row, r) => row.forEach((v, c) => s.cells.set(key(r, c), { v, t: typeof v === "number" ? "n" : "s" })));
  return m;
}

describe("bộ lọc ↔ AutoFilter", () => {
  it("đồng bộ trạng thái lọc vào model, lưu và đọc lại đúng", async () => {
    const m = sample();
    const s = m.sheets[0];
    const f: FilterState = { headerRow: 0, c1: 0, c2: 2, cols: { 2: { values: new Set(["Online"]), contains: "" } } };
    expect(syncFilterToSheet(s, f)).toBe(true);
    expect(s.autoFilter).toBe("A1:C5");
    expect(s.filterHidden).toEqual([2, 4]);
    // Không đổi gì → không đánh dấu thay đổi
    expect(syncFilterToSheet(s, f)).toBe(false);
    const bytes = await saveXlsx(m);
    const back = (await loadXlsx(bytes)).model.sheets[0];
    const f2 = filterFromSheet(back)!;
    expect(f2.headerRow).toBe(0);
    expect(f2.c2).toBe(2);
    expect([...(f2.cols[2].values ?? [])]).toEqual(["Online"]);
    // Tắt lọc → gỡ AutoFilter
    expect(syncFilterToSheet(s, undefined)).toBe(true);
    expect(s.autoFilter).toBeUndefined();
  });
});

describe("hoàn tác tên định nghĩa", () => {
  it("snapshot workbook giữ và phục hồi tên", () => {
    const m = sample();
    const before = snapWorkbook(m);
    expect(setDefinedName(m, "DoanhThu", "'Doanh thu'!$B$2:$B$5")).toBeNull();
    expect(m.names?.doanhthu).toBeDefined();
    restoreWorkbook(m, before);
    expect(m.names?.doanhthu).toBeUndefined();
    expect(m.namesChanged).toBe(true);
  });
});

describe("biểu đồ", () => {
  it("bỏ cột toàn chữ khỏi chuỗi số liệu và bỏ hàng ẩn do lọc", () => {
    const m = sample();
    const s = m.sheets[0];
    const lay = layoutSource(s, { r1: 0, c1: 0, r2: 4, c2: 2 }, true);
    expect(lay.series.map((x) => x.name)).toEqual(["Doanh thu"]);
    const ch = newChart("'Doanh thu'!A1:C5", { r1: 0, c1: 0, r2: 4, c2: 2 });
    const d = chartData(m, s, ch, (_n, r) => r === 2);
    expect(d.series[0].vals.filter((v) => v !== null).length).toBe(3);
  });
});
