import { describe, expect, it } from "vitest";
import type { Shape } from "@taki/pptx-engine";

// Cần DOM: dùng happy-dom nếu có (không phải phụ thuộc của repo) — thiếu thì bỏ qua.
const mod = "happy-dom";
const dom = await import(/* @vite-ignore */ mod).catch(() => null);
const d = dom ? describe : describe.skip;

d("richtext: mở/đóng hộp chữ không đổi dữ liệu (#1, #11)", async () => {
  const win = dom ? new dom.Window() : null;
  if (win) (globalThis as { document?: unknown }).document = win.document;
  const { domToParagraphs, paragraphsToHtml, sameParagraphs } = await import("../src/richtext");
  const shape = {
    id: "a",
    kind: "text",
    defaultSz: 18,
    paragraphs: [
      { runs: [{ text: "Đậm ", b: true, sz: 40, highlight: "FFFF00" }, { text: "thường", sz: 20, b: false }] },
      { runs: [] },
      { runs: [{ text: "", sz: 32 }] },
      { align: "ctr", runs: [{ text: "a" }, { text: "\n" }, { text: "b" }] },
    ],
  } as unknown as Shape;
  const render = () => {
    const el = win!.document.createElement("div");
    el.innerHTML = paragraphsToHtml(shape);
    return el as unknown as HTMLElement;
  };
  const props = { b: true, sz: 40, highlight: "FFFF00" };

  it("không lan thuộc tính run đầu, không chèn màu/căn lề", () => {
    const out = domToParagraphs(render(), props);
    expect(sameParagraphs(out, shape.paragraphs)).toBe(true);
    expect(out[0].runs[1]).not.toHaveProperty("color");
    expect(out[0]).not.toHaveProperty("align");
  });
  it("sửa định dạng thật vẫn được ghi nhận", () => {
    const el = render();
    const span = el.querySelectorAll("span")[1] as HTMLElement;
    span.style.fontWeight = "700";
    span.style.color = "#FF0000";
    const out = domToParagraphs(el, props);
    expect(out[0].runs[1]).toMatchObject({ text: "thường", b: true, color: "FF0000", sz: 20 });
    expect(out[0].runs[0]).not.toHaveProperty("color");
  });
});
