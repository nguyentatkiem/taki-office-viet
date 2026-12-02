import { describe, expect, it } from "vitest";
import type { Deck, Shape } from "@taki/pptx-engine";
import { THEME_PRESETS } from "@taki/pptx-engine";
import { dropStaleRefs, mapSlides, overflowingShapes, resizeDeck, SLIDE_SIZES } from "../src/ops";
import { transitionStyle } from "../src/Present";

const sh = (id: string, x: number, w = 1000000, editable = true): Shape => ({ id, kind: "rect", name: id, x, y: 0, w, h: 1000000, rot: 0, editable });
const deck = (): Deck => ({
  size: { ...SLIDE_SIZES["16:9"] },
  slides: [
    { key: "a", path: null, hidden: false, shapes: [sh("r", 11000000), sh("g", 0, 1000000, false)] },
    { key: "b", path: null, hidden: false, shapes: [sh("t", 100)] },
  ],
});

describe("P1 slides UI ops", () => {
  it("đổi 16:9 → 4:3: Thu phóng co giãn, Giữ nguyên báo tràn", () => {
    const d = deck();
    expect(overflowingShapes(d, SLIDE_SIZES["4:3"])).toBe(1);
    const s = resizeDeck(d, SLIDE_SIZES["4:3"], "scale");
    expect(s.sizeMode).toBe("scale");
    expect(s.slides[0].shapes[0].x).toBe(Math.round(11000000 * 0.75));
    expect(s.slides[0].shapes[1].w).toBe(Math.round(1000000 * 0.75)); // không sửa được (nhóm…) cũng co giãn, khi lưu đổi xfrm ngoài
    expect(overflowingShapes(s, SLIDE_SIZES["4:3"])).toBe(0);
    const k = resizeDeck(d, SLIDE_SIZES["4:3"], "keep");
    expect(k.slides[0].shapes[0].x).toBe(11000000);
    expect(k.size).toEqual(SLIDE_SIZES["4:3"]);
  });
  it("áp dụng chuyển trang cho tất cả hoặc slide hiện tại", () => {
    const t = { type: "fade" as const, duration: 500 };
    const all = mapSlides(deck(), 0, true, (s) => ({ ...s, transition: t }));
    expect(all.slides.every((s) => s.transition?.type === "fade")).toBe(true);
    const one = mapSlides(deck(), 1, false, (s) => ({ ...s, transition: t }));
    expect(one.slides.map((s) => !!s.transition)).toEqual([false, true]);
  });
  it("lớp CSS chuyển trang", () => {
    const s = deck().slides[0];
    expect(transitionStyle({ ...s, transition: { type: "push", dir: "l", duration: 1000 } })).toEqual({ className: "ps-tr ps-tr-push-l", style: { animationDuration: "1000ms" } });
    expect(transitionStyle({ ...s, transition: { type: "split", duration: 500 } }).className).toBe("ps-tr ps-tr-split");
    expect(transitionStyle(s).className).toBe("");
  });
  it("bỏ tham chiếu theme khi người dùng đổi màu/phông trực tiếp", () => {
    const theme = THEME_PRESETS[1];
    const accent = theme.colors.accent1;
    const out = dropStaleRefs(
      [{ runs: [{ text: "giữ", color: accent, colorRef: "accent1", font: theme.major, fontRef: "+mj" }, { text: "đổi", color: "123456", colorRef: "accent1", font: "Tahoma", fontRef: "+mn" }] }],
      theme,
    );
    expect(out[0].runs[0].colorRef).toBe("accent1");
    expect(out[0].runs[0].fontRef).toBe("+mj");
    expect(out[0].runs[1].colorRef).toBeUndefined();
    expect(out[0].runs[1].fontRef).toBeUndefined();
  });
});
