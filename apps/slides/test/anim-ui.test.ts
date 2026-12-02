// @vitest-environment happy-dom
// Ngăn hoạt ảnh và trình tự phát khi trình chiếu. Dữ liệu hư cấu.
import { act, createElement } from "react";
import { createRoot } from "react-dom/client";
import { describe, expect, it } from "vitest";
import type { SlideAnimation } from "@taki/pptx-engine";
import { AnimPane, clickNumbers } from "../src/AnimPane";
import { effectKeyframes, hiddenShapes, stepInfo } from "../src/animPlay";
import type { DesignState, SlideActions } from "../src/actions";

(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;

const list: SlideAnimation[] = [
  { id: "a1", target: "s1", cls: "entr", preset: "fade", trigger: "click", duration: 500, delay: 0 },
  { id: "a2", target: "s2", cls: "entr", preset: "fly", dir: "l", trigger: "with", duration: 750, delay: 250 },
  { id: "a3", target: "s2", cls: "entr", preset: null, trigger: "click", duration: 2000, delay: 0, raw: "<p:par/>", label: "Đường chuyển động · mẫu 0 (chỉ xem)" },
  { id: "a4", target: "s1", cls: "exit", preset: "wipe", dir: "t", trigger: "after", duration: 500, delay: 0 },
];

function mount(animSel?: string) {
  const calls: unknown[][] = [];
  const rec = (name: string) => (...args: unknown[]) => calls.push([name, ...args]);
  const a = { selectAnim: rec("select"), updateAnim: rec("update"), removeAnim: rec("remove"), moveAnim: rec("move") } as unknown as SlideActions;
  const d: DesignState = { ratio: "16:9", hasBgImage: false, anims: list, animSel, animPane: true, shapeNames: { s1: "Tiêu đề", s2: "Ảnh sản phẩm" }, canAddAnim: true };
  const el = document.createElement("div");
  document.body.appendChild(el);
  const root = createRoot(el);
  return { calls, root, el, render: async () => act(async () => root.render(createElement(AnimPane, { d, a, readOnly: false, onClose: () => {} }))) };
}

describe("Ngăn hoạt ảnh", () => {
  it("liệt kê theo thứ tự với số lần bấm; chọn, đưa lên/xuống, xóa", async () => {
    const m = mount();
    await m.render();
    const items = [...m.el.querySelectorAll(".ps-anim-item")];
    expect(items).toHaveLength(4);
    expect(items[0].textContent).toContain("Tiêu đề");
    expect(items[1].textContent).toContain("Vào: Bay vào (từ trái)");
    expect(items[2].classList.contains("is-raw")).toBe(true);
    expect(clickNumbers(list)).toEqual([1, 1, 2, 2]);
    await act(async () => (items[1] as HTMLElement).click());
    await act(async () => (m.el.querySelector('[aria-label="Đưa hiệu ứng 2 lên"]') as HTMLButtonElement).click());
    await act(async () => (m.el.querySelector('[aria-label="Xóa hiệu ứng 4"]') as HTMLButtonElement).click());
    expect(m.calls).toEqual([["select", "a2"], ["move", "a2", -1], ["remove", "a4"]]);
    await act(async () => m.root.unmount());
  });

  it("sửa thời lượng/độ trễ (giây → ms), kích hoạt; hiệu ứng chỉ xem không sửa được", async () => {
    const m = mount("a2");
    await m.render();
    const set = async (label: string, value: string) => {
      const inp = m.el.querySelector(`[aria-label="${label}"]`) as HTMLInputElement | HTMLSelectElement;
      await act(async () => {
        const proto = inp instanceof HTMLSelectElement ? HTMLSelectElement.prototype : HTMLInputElement.prototype;
        Object.getOwnPropertyDescriptor(proto, "value")!.set!.call(inp, value);
        inp.dispatchEvent(new Event(inp instanceof HTMLSelectElement ? "change" : "input", { bubbles: true }));
      });
    };
    expect((m.el.querySelector('[aria-label="Hướng hiệu ứng"]') as HTMLSelectElement).value).toBe("l");
    await set("Thời lượng hiệu ứng (giây)", "1.5");
    await set("Độ trễ hiệu ứng (giây)", "0.5");
    await set("Bắt đầu hiệu ứng", "after");
    expect(m.calls).toEqual([["update", "a2", { duration: 1500 }], ["update", "a2", { delay: 500 }], ["update", "a2", { trigger: "after" }]]);
    await act(async () => m.root.unmount());
    const r = mount("a3");
    await r.render();
    expect((r.el.querySelector('[aria-label="Mẫu hiệu ứng"]') as HTMLSelectElement).disabled).toBe(true);
    expect(r.el.textContent).toContain("giữ nguyên khi lưu");
    await act(async () => r.root.unmount());
  });
});

describe("Phát khi trình chiếu", () => {
  it("số bước, đối tượng ẩn trước/sau, hiệu ứng thoát đang chạy vẫn hiện", () => {
    expect(stepInfo(list)).toEqual({ total: 2, auto: 0 });
    expect([...hiddenShapes({ anims: list, step: 0, play: null })].sort()).toEqual(["s1", "s2"]);
    expect([...hiddenShapes({ anims: list, step: 1, play: 0 })]).toEqual([]);
    // Bước 2: s1 thoát (đang chạy → còn hiện), xong thì ẩn.
    expect([...hiddenShapes({ anims: list, step: 2, play: 1 })]).toEqual([]);
    expect([...hiddenShapes({ anims: list, step: 2, play: null })]).toEqual(["s1"]);
  });
  it("khung hình: bay vào từ trái bắt đầu ngoài mép trái; quét thoát đảo chiều", () => {
    const shape = { id: "s2", kind: "shape" as const, name: "", x: 914400, y: 914400, w: 914400, h: 914400, rot: 0, editable: true };
    const fly = effectKeyframes(list[1], shape, { cx: 12192000, cy: 6858000 });
    expect(fly[0]).toEqual({ translate: "-192px 0px" });
    expect(fly[1]).toEqual({ translate: "0px 0px" });
    const wipe = effectKeyframes(list[3], shape, { cx: 12192000, cy: 6858000 });
    expect(wipe[0].clipPath).toBe("inset(0 0 0 0)");
    expect(wipe[wipe.length - 1].clipPath).toBe("inset(0 0 100% 0)");
  });
});
