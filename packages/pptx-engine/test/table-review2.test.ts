// Hồi quy rà soát lượt 2: bảng có kiểu khi dán/nhân bản và khi đổi theme.
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { loadPptx, savePptx, THEME_PRESETS, themedSlide, type Deck } from "../src/index";
import { MEDIUM_STYLE_2_ACCENT_1, styledTablePptx } from "./styled-fixture";

const fills = (d: Deck, si: number) => {
  const t = d.slides[si].shapes.find((s) => s.kind === "table")!.table!;
  return t.rows.map((r) => r.cells.map((c) => `${c.fill ?? "-"}/${c.styleFill ?? "-"}/${c.styleColor ?? "-"}`).join(" "));
};

describe("bảng có kiểu bảng", () => {
  it("dán bảng sang slide khác: giữ tableStyleId và cờ tiêu đề/xen kẽ sau khi lưu", async () => {
    const r = await loadPptx(await styledTablePptx());
    const d = r.deck;
    const orig = fills(d, 0);
    expect(d.slides[0].shapes.find((s) => s.kind === "table")!.table!.styleInfo?.styleId).toBe(MEDIUM_STYLE_2_ACCENT_1);
    const src = d.slides[0].shapes.find((s) => s.kind === "table")!;
    const copy = { ...structuredClone(src), id: "shX", spId: undefined, placeholder: undefined };
    d.slides[1] = { ...d.slides[1], shapes: [...d.slides[1].shapes, copy] };
    const out = await savePptx(d, r.handle);
    const xml = await (await JSZip.loadAsync(out)).file("ppt/slides/slide2.xml")!.async("string");
    expect(xml).toContain(`<a:tableStyleId>${MEDIUM_STYLE_2_ACCENT_1}</a:tableStyleId>`);
    const d2 = (await loadPptx(out)).deck;
    expect(fills(d2, 1)).toEqual(orig);
  });
  it("đổi theme: màu tiêu đề theo accent1 mới (hiển thị); model không đổi", async () => {
    const d = (await loadPptx(await styledTablePptx())).deck;
    const th = THEME_PRESETS.find((t) => t.colors.accent1 && t.colors.accent1 !== d.theme?.colors.accent1)!;
    const theme = { ...d.theme!, ...th, colors: { ...d.theme!.colors, ...th.colors } };
    const t = themedSlide(d.slides[0], theme).shapes.find((s) => s.kind === "table")!.table!;
    expect(t.rows[0].cells[0].styleFill).toBe(th.colors.accent1);
    expect(t.styleInfo?.accent).toBe(th.colors.accent1);
    expect(d.slides[0].shapes.find((s) => s.kind === "table")!.table!.rows[0].cells[0].styleFill).not.toBe(th.colors.accent1);
  });
});
