// @vitest-environment happy-dom
// Hộp thoại PivotTable: thêm trường tính toán và chọn "Hiển thị giá trị dạng". Dữ liệu hư cấu.
import { act, createElement } from "react";
import { createRoot } from "react-dom/client";
import { describe, expect, it } from "vitest";
import { key, newPivotId, newWorkbook, type PivotModel } from "@taki/xlsx-gateway";
import { PivotDialog, type PivotPlace } from "../src/PivotDialog";

(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

function workbook() {
  const w = newWorkbook();
  const s = w.sheets[0];
  s.name = "D";
  [["Vùng", "Tháng", "SL", "Doanh thu"], ["Bắc", "T1", 2, 100], ["Bắc", "T2", 4, 300], ["Nam", "T1", 1, 50], ["Nam", "T2", 5, 250]].forEach((row, r) =>
    row.forEach((v, c) => s.cells.set(key(r, c), { v, t: typeof v === "number" ? "n" : "s" })),
  );
  return w;
}
const initial = (): PivotModel => ({ id: newPivotId(), name: "P", source: "'D'!$A$1:$D$5", anchor: { r: 0, c: 6 }, rows: [0], cols: [], values: [{ field: 3, agg: "sum" }], filters: [], subtotals: true, grandRows: true, grandCols: true, sort: { by: "label", dir: "asc" } });

async function mount() {
  const applied: { p: PivotModel; place: PivotPlace }[] = [];
  const el = document.createElement("div");
  document.body.appendChild(el);
  const root = createRoot(el);
  await act(async () => root.render(createElement(PivotDialog, { model: workbook(), sheetName: "D", initial: initial(), editing: false, defaultPlaceRef: "G1", onClose: () => {}, onApply: (p: PivotModel, place: PivotPlace) => applied.push({ p, place }) })));
  return { applied, root };
}
const setInput = async (label: string, value: string) => {
  const inp = document.querySelector(`[aria-label="${label}"]`) as HTMLInputElement | HTMLSelectElement;
  if (!inp) throw new Error(`không thấy ${label}`);
  await act(async () => {
    const proto = inp instanceof HTMLSelectElement ? HTMLSelectElement.prototype : HTMLInputElement.prototype;
    Object.getOwnPropertyDescriptor(proto, "value")!.set!.call(inp, value);
    inp.dispatchEvent(new Event(inp instanceof HTMLSelectElement ? "change" : "input", { bubbles: true }));
    await sleep(10);
  });
};
const clickText = async (text: string) => {
  const b = [...document.querySelectorAll("button")].find((x) => x.textContent?.trim() === text);
  if (!b) throw new Error(`không thấy nút ${text}`);
  await act(async () => {
    b.click();
    await sleep(10);
  });
};

describe("PivotDialog — trường tính toán, hiển thị dạng", () => {
  it("thêm trường tính toán (báo lỗi công thức sai), chọn % tổng chung, xem trước và Tạo", async () => {
    const { applied, root } = await mount();
    await setInput("Tên trường tính toán", "Giá bình quân");
    await setInput("Công thức trường tính toán", "'Doanh thu' / ");
    expect(document.body.textContent).toContain("Công thức chưa kết thúc");
    expect(([...document.querySelectorAll("button")].find((x) => x.textContent === "Thêm trường") as HTMLButtonElement).disabled).toBe(true);
    await setInput("Công thức trường tính toán", "'Doanh thu'/SL");
    await clickText("Thêm trường");
    expect(document.body.textContent).toContain("tính toán");
    await setInput("Hiển thị giá trị dạng cho Doanh thu", "percentOfTotal");
    await act(async () => {
      await sleep(400);
    });
    // Xem trước: Bắc 400/700, Nam 300/700; giá bình quân Bắc 400/6.
    const prev = document.querySelector(".xs-pv-table")!.textContent!;
    expect(prev).toContain("Tổng Giá bình quân");
    expect(prev).toContain("66,67");
    expect(prev).toContain("0,57");
    await clickText("Tạo");
    expect(applied).toHaveLength(1);
    expect(applied[0].p.calcFields).toEqual([{ name: "Giá bình quân", formula: "'Doanh thu'/SL" }]);
    expect(applied[0].p.values).toEqual([
      { field: 3, agg: "sum", showAs: { type: "percentOfTotal" }, name: undefined },
      { field: 0, calc: 0, agg: "sum" },
    ]);
    await act(async () => root.unmount());
  });

  it("chênh lệch so với mục trước: chọn trường gốc/mục gốc; trường tính toán không vào được Hàng", async () => {
    const { applied, root } = await mount();
    await setInput("Hiển thị giá trị dạng cho Doanh thu", "difference");
    expect((document.querySelector('[aria-label="Trường gốc cho Doanh thu"]') as HTMLSelectElement).value).toBe("0");
    await setInput("Mục gốc cho Doanh thu", "s:bắc");
    await act(async () => {
      await sleep(400);
    });
    await clickText("Tạo");
    expect(applied[0].p.values[0].showAs).toEqual({ type: "difference", baseField: 0, baseItem: "s:bắc" });
    await act(async () => root.unmount());
  });
});
