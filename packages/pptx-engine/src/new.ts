import PptxGenJS from "pptxgenjs";
import { loadPptx } from "./load";
import { savePptx } from "./save";

/** Tạo bản trình chiếu trống 16:9 (13,333 × 7,5 inch) có một slide tiêu đề. */
export async function newDeck(opts: { title?: string; subtitle?: string } = {}): Promise<Uint8Array> {
  const Ctor = ((PptxGenJS as unknown as { default?: typeof PptxGenJS }).default ?? PptxGenJS) as typeof PptxGenJS;
  const p = new Ctor();
  p.layout = "LAYOUT_WIDE";
  p.title = opts.title ?? "Bản trình chiếu";
  p.author = "TAKI Office Việt";
  p.company = "";
  p.theme = { headFontFace: "Arial", bodyFontFace: "Arial" };
  const s = p.addSlide();
  s.addText(opts.title ?? "Tiêu đề", { x: 0.9, y: 2.3, w: 11.53, h: 1.5, fontFace: "Arial", fontSize: 40, bold: true, color: "1F2937", align: "center", valign: "middle", lang: "vi-VN" });
  s.addText(opts.subtitle ?? "Phụ đề", { x: 0.9, y: 3.9, w: 11.53, h: 0.9, fontFace: "Arial", fontSize: 22, color: "4B5563", align: "center", valign: "top", lang: "vi-VN" });
  const out = (await p.write({ outputType: "uint8array" })) as Uint8Array | ArrayBuffer;
  const bytes = out instanceof Uint8Array ? out : new Uint8Array(out);
  if (opts.title !== undefined && opts.subtitle !== undefined) return bytes;
  // Ô tiêu đề/phụ đề để trống (editor hiện lời nhắc, không in ra), giữ cỡ chữ qua endParaRPr.
  const { deck, handle } = await loadPptx(bytes);
  const [t, sub] = deck.slides[0].shapes;
  if (t) t.name = "Tiêu đề";
  if (sub) sub.name = "Phụ đề";
  if (opts.title === undefined && t?.paragraphs) t.paragraphs = [{ align: "ctr", runs: [{ text: "", sz: 40, b: true, color: "1F2937", font: "Arial" }] }];
  if (opts.subtitle === undefined && sub?.paragraphs) sub.paragraphs = [{ align: "ctr", runs: [{ text: "", sz: 22, color: "4B5563", font: "Arial" }] }];
  return savePptx(deck, handle);
}
