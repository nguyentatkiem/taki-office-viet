// @vitest-environment happy-dom
// Hộp thoại định dạng có điều kiện: thêm/sửa thanh dữ liệu và bộ biểu tượng. Dữ liệu hư cấu.
import { act, createElement } from "react";
import { createRoot } from "react-dom/client";
import { describe, expect, it } from "vitest";
import { key, newWorkbook, type CfRule } from "@taki/xlsx-gateway";
import { CondFormatDialog } from "../src/P1Dialogs";

(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

const setVal = async (sel: string, value: string, checkbox = false) => {
  const el = document.querySelector(sel) as HTMLInputElement | HTMLSelectElement;
  if (!el) throw new Error(`không thấy ${sel}`);
  await act(async () => {
    if (checkbox) (el as HTMLInputElement).click();
    else {
      const proto = el instanceof HTMLSelectElement ? HTMLSelectElement.prototype : HTMLInputElement.prototype;
      Object.getOwnPropertyDescriptor(proto, "value")!.set!.call(el, value);
      el.dispatchEvent(new Event(el instanceof HTMLSelectElement ? "change" : "input", { bubbles: true }));
    }
    await sleep(5);
  });
};
const clickText = async (text: string) => {
  const b = [...document.querySelectorAll("button")].find((x) => x.textContent?.trim() === text);
  if (!b) throw new Error(`không thấy nút ${text}`);
  await act(async () => {
    b.click();
    await sleep(5);
  });
};
const checkbox = (text: string) => [...document.querySelectorAll("label")].find((l) => l.textContent?.includes(text))!.querySelector("input")!;

describe("CondFormatDialog — thanh dữ liệu và bộ biểu tượng", () => {
  it("thêm thanh dữ liệu màu đặc, có màu số âm, trục giữa; thêm bộ 5 phần tư đảo thứ tự; sửa lại quy tắc", async () => {
    const w = newWorkbook();
    for (let i = 0; i < 5; i++) w.sheets[0].cells.set(key(i, 0), { v: i - 2, t: "n" });
    const out: CfRule[][] = [];
    const el = document.createElement("div");
    document.body.appendChild(el);
    const root = createRoot(el);
    await act(async () => root.render(createElement(CondFormatDialog, { sheet: w.sheets[0], range: { r1: 0, c1: 0, r2: 4, c2: 0 }, onClose: () => {}, onApply: (r: CfRule[]) => out.push(r) })));
    await setVal('[aria-label="Quy tắc"]', "dataBar");
    await setVal('[aria-label="Màu thanh"]', "#5b9bd5");
    await setVal('[aria-label="Kiểu tô"]', "s");
    await act(async () => {
      checkbox("Màu riêng cho số âm").click();
      await sleep(5);
    });
    await setVal('[aria-label="Trục"]', "middle");
    await clickText("Thêm quy tắc");
    await setVal('[aria-label="Quy tắc"]', "iconSet");
    await setVal('[aria-label="Bộ biểu tượng"]', "5Quarters");
    expect(document.querySelectorAll('[aria-label="Xem trước bộ biểu tượng"] svg').length).toBe(5);
    await act(async () => {
      checkbox("Đảo thứ tự").click();
      await sleep(5);
    });
    await setVal('[aria-label="Mốc 4: giá trị"]', "70");
    await clickText("Thêm quy tắc");
    // Sửa quy tắc thanh dữ liệu: đổi lại chuyển màu.
    await clickText("Sửa");
    expect((document.querySelector('[aria-label="Quy tắc"]') as HTMLSelectElement).value).toBe("dataBar");
    await setVal('[aria-label="Kiểu tô"]', "g");
    await clickText("Cập nhật quy tắc");
    await clickText("Áp dụng");
    const rules = out[0];
    expect(rules).toHaveLength(2);
    expect(rules[0]).toMatchObject({ kind: "dataBar", ref: "A1:A5", bar: { color: "#5B9BD5", gradient: true, negColor: "#FF0000", axis: "middle" } });
    expect(rules[1]).toMatchObject({ kind: "iconSet", icons: { set: "5Quarters", reverse: true } });
    expect(rules[1].icons!.cfvo).toHaveLength(5);
    expect(rules[1].icons!.cfvo[3]).toMatchObject({ type: "percent", value: 70 });
    await act(async () => root.unmount());
  });
});
