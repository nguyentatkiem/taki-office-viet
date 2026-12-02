/**
 * Tệp DOCX "giống Word" với dữ liệu hư cấu, dùng kiểm tra lưu đè giữ định dạng:
 * style tùy biến, phông chủ đề, chữ Times New Roman 13 pt màu, giãn dòng, danh sách đánh số,
 * bảng tô nền, header/footer có số trang, chú thích cuối trang, hai section (dọc + ngang), ảnh.
 */
import {
  AlignmentType,
  Document,
  Footer,
  FootnoteReferenceRun,
  Header,
  ImageRun,
  LevelFormat,
  Packer,
  PageNumber,
  PageOrientation,
  Paragraph,
  SectionType,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from "docx";
import JSZip from "jszip";

/** PNG 2×2 đỏ. */
export const PNG_B64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
export const PNG = Uint8Array.from(atob(PNG_B64), (c) => c.charCodeAt(0));

export async function richDocx(): Promise<Uint8Array> {
  const run = (text: string, extra: Record<string, unknown> = {}) => new TextRun({ text, font: "Times New Roman", size: 26, ...extra });
  const doc = new Document({
    creator: "Hư Cấu",
    styles: {
      default: { document: { run: { font: "Calibri", size: 22 } } },
      paragraphStyles: [
        { id: "ThanVanBan", name: "Thân văn bản VD", basedOn: "Normal", run: { font: "Times New Roman", size: 26 }, paragraph: { spacing: { line: 360, after: 120 }, alignment: AlignmentType.JUSTIFIED } },
        { id: "Heading1", name: "heading 1", basedOn: "Normal", next: "Normal", run: { font: "Times New Roman", size: 32, bold: true, color: "1F4E79" }, paragraph: { spacing: { before: 240, after: 120 } } },
      ],
    },
    numbering: {
      config: [{ reference: "so", levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1)", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] }],
    },
    footnotes: { 1: { children: [new Paragraph({ children: [run("Số liệu hư cấu, chỉ dùng minh họa.")] })] } },
    sections: [
      {
        properties: { page: { size: { width: 11906, height: 16838, orientation: PageOrientation.PORTRAIT }, margin: { top: 1134, right: 1134, bottom: 1134, left: 1701 } }, titlePage: false },
        headers: { default: new Header({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [run("CÔNG TY TNHH VÍ DỤ", { size: 20, color: "808080" })] })] }) },
        footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [run("Trang ", { size: 20 }), new TextRun({ children: [PageNumber.CURRENT], size: 20 }), run("/", { size: 20 }), new TextRun({ children: [PageNumber.TOTAL_PAGES], size: 20 })] })] }) },
        children: [
          new Paragraph({ style: "Heading1", children: [new TextRun("Báo cáo hoạt động quý IV")] }),
          new Paragraph({
            style: "ThanVanBan",
            children: [run("Công ty ", { bold: true, color: "C00000" }), run("TNHH Ví Dụ", { italics: true, color: "1F4E9C" }), run(" đạt doanh thu tăng trưởng ổn định"), new FootnoteReferenceRun(1), run(".")],
          }),
          new Paragraph({ style: "ThanVanBan", spacing: { line: 480 }, children: [run("Đoạn giãn dòng kép, phông Times New Roman 13 pt.", { highlight: "yellow" })] }),
          new Paragraph({ numbering: { reference: "so", level: 0 }, children: [run("Mở rộng thị trường miền Trung")] }),
          new Paragraph({ numbering: { reference: "so", level: 0 }, children: [run("Đào tạo nhân sự mới")] }),
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            rows: [
              new TableRow({ children: ["Hạng mục", "Giá trị"].map((t) => new TableCell({ shading: { type: ShadingType.CLEAR, fill: "D9E2F3", color: "auto" }, children: [new Paragraph({ children: [run(t, { bold: true })] })] })) }),
              new TableRow({ children: ["Doanh thu", "1.250.000.000 ₫"].map((t) => new TableCell({ children: [new Paragraph({ children: [run(t)] })] })) }),
            ],
          }),
          new Paragraph({ children: [new ImageRun({ type: "png", data: PNG, transformation: { width: 40, height: 40 }, altText: { name: "Logo", description: "Logo hư cấu", title: "Logo" } })] }),
          new Paragraph({ style: "ThanVanBan", children: [run("Kết thúc phần một (section dọc).")] }),
        ],
      },
      {
        properties: { type: SectionType.NEXT_PAGE, page: { size: { width: 11906, height: 16838, orientation: PageOrientation.LANDSCAPE } } },
        children: [new Paragraph({ style: "ThanVanBan", children: [run("Phụ lục khổ ngang.")] }), new Paragraph({ style: "ThanVanBan", children: [run("Dòng cuối phụ lục.")] })],
      },
    ],
  });
  const bytes = new Uint8Array(await Packer.toBuffer(doc));
  // Thêm dấu vết kiểu Word: phông chủ đề trong docDefaults, thuộc tính rsid trên đoạn.
  const zip = await JSZip.loadAsync(bytes);
  let styles = (await zip.file("word/styles.xml")!.async("string")) as string;
  styles = styles.replace(/<w:rPrDefault>\s*<w:rPr>/, '<w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia" w:cstheme="minorBidi"/>');
  zip.file("word/styles.xml", styles);
  let docXml = (await zip.file("word/document.xml")!.async("string")) as string;
  let k = 0;
  docXml = docXml.replace(/<w:p>/g, () => `<w:p w:rsidR="00A1B2C${(k++ % 10).toString()}" w:rsidRDefault="00A1B2C3">`);
  zip.file("word/document.xml", docXml);
  return zip.generateAsync({ type: "uint8array" });
}
