// Bảng có kiểu bảng dựng sẵn (Medium Style 2 – Accent 1) trên slide 1, slide 2 trống. Dữ liệu hư cấu.
import JSZip from "jszip";
import PptxGenJS from "pptxgenjs";

const Ctor = ((PptxGenJS as unknown as { default?: typeof PptxGenJS }).default ?? PptxGenJS) as typeof PptxGenJS;
export const MEDIUM_STYLE_2_ACCENT_1 = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}";

export async function styledTablePptx(): Promise<Uint8Array> {
  const p = new Ctor();
  p.layout = "LAYOUT_WIDE";
  p.addSlide().addTable(
    [0, 1, 2, 3].map((r) => [0, 1, 2].map((c) => ({ text: `R${r}C${c}` }))),
    { x: 1, y: 1, w: 9, colW: [3, 3, 3], fontSize: 14 },
  );
  p.addSlide();
  const zip = await JSZip.loadAsync((await p.write({ outputType: "uint8array" })) as Uint8Array);
  const f = "ppt/slides/slide1.xml";
  let xml = await zip.file(f)!.async("string");
  // Bỏ tô/viền trực tiếp của pptxgenjs để màu đến từ kiểu bảng; gắn tableStyleId + cờ tiêu đề/xen kẽ.
  xml = xml.replace(/<a:tblPr\b[^>]*\/>|<a:tblPr\b[^>]*>[\s\S]*?<\/a:tblPr>/, `<a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>${MEDIUM_STYLE_2_ACCENT_1}</a:tableStyleId></a:tblPr>`);
  xml = xml.replace(/<a:tcPr\b[^>]*>[\s\S]*?<\/a:tcPr>/g, (m) => m.replace(/<a:(lnL|lnR|lnT|lnB)\b[\s\S]*?<\/a:\1>/g, "").replace(/<a:solidFill>[\s\S]*?<\/a:solidFill>|<a:noFill\/>/g, ""));
  zip.file(f, xml);
  return new Uint8Array(await zip.generateAsync({ type: "uint8array" }));
}
