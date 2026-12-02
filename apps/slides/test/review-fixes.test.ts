// @vitest-environment happy-dom
import { act, createElement } from "react";
import { createRoot } from "react-dom/client";
import { describe, expect, it } from "vitest";
import type { Deck, Shape } from "@taki/pptx-engine";
import { parseNum, showNum } from "../src/ChartDialog";
import { resizeDeck, SLIDE_SIZES } from "../src/ops";
import { Present } from "../src/Present";

(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;

describe("review X2 — slides", () => {
  it("ChartDialog: số kiểu Việt trước, kiểu Anh khi không mơ hồ; hiển thị đọc lại không đổi", () => {
    expect(parseNum("1.234,5")).toBe(1234.5);
    expect(parseNum("1.234")).toBe(1234);
    expect(parseNum("12,5")).toBe(12.5);
    expect(parseNum("1234.5")).toBe(1234.5); // kiểu Việt không đọc được → kiểu Anh
    expect(parseNum("1,234.5")).toBe(1234.5);
    expect(parseNum("-7")).toBe(-7);
    expect(parseNum("abc")).toBeNull();
    expect(parseNum(" ")).toBeNull();
    for (const n of [0.125, 1234.5, -3, 1e6, 2.75]) expect(parseNum(showNum(n))).toBe(n);
  });

  it("đổi kích thước (Thu phóng): nhóm không sửa được và các con co giãn cùng tỉ lệ", () => {
    const child: Shape = { id: "c", kind: "rect", name: "c", x: 8000000, y: 1000000, w: 1000000, h: 500000, rot: 0, editable: false };
    const grp: Shape = { id: "g", kind: "group", name: "g", x: 8000000, y: 1000000, w: 2000000, h: 1000000, rot: 0, editable: false, children: [child] };
    const d: Deck = { size: { ...SLIDE_SIZES["16:9"] }, slides: [{ key: "a", path: null, hidden: false, shapes: [grp] }] };
    const s = resizeDeck(d, SLIDE_SIZES["4:3"], "scale");
    const g = s.slides[0].shapes[0];
    expect(g.x).toBe(6000000);
    expect(g.w).toBe(1500000);
    expect(g.children![0].x).toBe(6000000);
    expect(g.x + g.w).toBeLessThanOrEqual(SLIDE_SIZES["4:3"].cx);
  });

  it("trình chiếu: bật/tắt chế độ người thuyết trình không gắn lại video", async () => {
    const video: Shape = { id: "v", kind: "image", name: "v", x: 0, y: 0, w: 3000000, h: 2000000, rot: 0, editable: false, media: { kind: "video", target: "ppt/media/v.mp4", mime: "video/mp4" } };
    const deck: Deck = { size: { ...SLIDE_SIZES["16:9"] }, slides: [{ key: "a", path: null, hidden: false, shapes: [video], notesText: "Ghi chú" }] };
    const container = document.createElement("div");
    document.body.appendChild(container);
    const root = createRoot(container);
    await act(async () => root.render(createElement(Present, { deck, startIndex: 0, onExit: () => undefined, loadMedia: async () => new Uint8Array([0, 0, 0, 1]) })));
    await act(async () => new Promise((r) => setTimeout(r, 10)));
    const v1 = container.querySelector("video");
    expect(v1).toBeTruthy();
    const toggle = container.querySelector('button[aria-label^="Chế độ người thuyết trình"]') as HTMLButtonElement;
    await act(async () => toggle.click());
    expect(container.querySelector(".ps-presenter-notes")?.textContent).toContain("Ghi chú");
    expect(container.querySelector("video")).toBe(v1);
    await act(async () => toggle.click());
    expect(container.querySelector(".ps-presenter-notes")).toBeNull();
    expect(container.querySelector("video")).toBe(v1);
    act(() => root.unmount());
    container.remove();
  });
});
