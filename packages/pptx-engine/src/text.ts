import { loadPptx } from "./load";
import { EMU_PER_INCH, shapeText } from "./model";

/** Văn bản thuần theo slide (cho CLI/MCP). */
export async function pptxToText(bytes: Uint8Array): Promise<string> {
  const { deck } = await loadPptx(bytes);
  return deck.slides
    .map((s, i) => {
      const body = s.shapes.map(shapeText).filter((t) => t.trim()).join("\n");
      const notes = s.notesText?.trim() ? `\n[Ghi chú] ${s.notesText.trim()}` : "";
      return `--- Slide ${i + 1}${s.hidden ? " (ẩn)" : ""} ---\n${body}${notes}`;
    })
    .join("\n\n");
}

export interface PptxSummary {
  slideCount: number;
  hiddenCount: number;
  size: { cx: number; cy: number; widthIn: number; heightIn: number; ratio: string };
  titles: string[];
  warnings: string[];
  fonts: string[];
}

export async function pptxSummary(bytes: Uint8Array): Promise<PptxSummary> {
  const { deck, warnings, fonts } = await loadPptx(bytes);
  const w = deck.size.cx / EMU_PER_INCH;
  const h = deck.size.cy / EMU_PER_INCH;
  const r = w / h;
  return {
    slideCount: deck.slides.length,
    hiddenCount: deck.slides.filter((s) => s.hidden).length,
    size: { cx: deck.size.cx, cy: deck.size.cy, widthIn: +w.toFixed(3), heightIn: +h.toFixed(3), ratio: Math.abs(r - 16 / 9) < 0.02 ? "16:9" : Math.abs(r - 4 / 3) < 0.02 ? "4:3" : r.toFixed(2) },
    titles: deck.slides.map((s) => {
      const t = s.shapes.find((x) => x.placeholder?.type === "title" || x.placeholder?.type === "ctrTitle") ?? s.shapes.find((x) => x.paragraphs?.length);
      return t ? shapeText(t).split("\n")[0] : "";
    }),
    warnings,
    fonts,
  };
}
