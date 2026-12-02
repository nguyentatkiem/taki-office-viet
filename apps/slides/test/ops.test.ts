import { describe, expect, it } from "vitest";
import type { Deck, Shape } from "@taki/pptx-engine";
import { alignShapes, distributeShapes, duplicateSlide, moveSlides, reorderLayers, snapBox } from "../src/ops";

const sh = (id: string, x: number, y = 0, w = 100, h = 100): Shape => ({ id, kind: "rect", name: id, x, y, w, h, rot: 0, editable: true });
const size = { cx: 1000, cy: 500 };

describe("slides ops", () => {
  it("căn trái nhiều đối tượng theo khung chọn", () => {
    const r = alignShapes([sh("a", 50), sh("b", 300)], "left", size);
    expect(r.get("b")!.x).toBe(50);
  });
  it("căn giữa một đối tượng theo slide", () => {
    expect(alignShapes([sh("a", 0)], "center", size).get("a")!.x).toBe(450);
  });
  it("phân bố đều ngang", () => {
    const r = distributeShapes([sh("a", 0), sh("b", 150), sh("c", 900)], "h");
    expect(r.get("b")!.x).toBe(450);
  });
  it("thứ tự lớp", () => {
    const s = [sh("a", 0), sh("b", 0), sh("c", 0)];
    expect(reorderLayers(s, new Set(["a"]), "front").map((x) => x.id)).toEqual(["b", "c", "a"]);
    expect(reorderLayers(s, new Set(["c"]), "backward").map((x) => x.id)).toEqual(["a", "c", "b"]);
  });
  it("bắt dính vào tâm slide", () => {
    const r = snapBox({ x: 447, y: 10, w: 100, h: 100 }, [], size, 5);
    expect(r.dx).toBe(3);
    expect(r.guides[0]).toEqual({ axis: "x", pos: 500 });
  });
  it("nhân bản và di chuyển slide", () => {
    const deck: Deck = { size, slides: [{ key: "1", path: "ppt/slides/slide1.xml", hidden: false, shapes: [] }, { key: "2", path: null, hidden: false, shapes: [] }] };
    const d = duplicateSlide(deck.slides[0]);
    expect(d.source).toBe("ppt/slides/slide1.xml");
    expect(d.path).toBeNull();
    expect(moveSlides(deck, new Set(["2"]), 0).slides.map((s) => s.key)).toEqual(["2", "1"]);
  });
});
