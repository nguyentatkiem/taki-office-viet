import { PDFDocument, PDFString, StandardFonts } from "pdf-lib";
import { describe, expect, it } from "vitest";
import {
  fillForm,
  groupLines,
  groupParagraphs,
  listFormFields,
  listSignatures,
  paragraphsToHtml,
  paragraphsToMarkdown,
  placeImage,
  plainTextToParagraphs,
  replacePagesWithImages,
  type TextItem,
} from "../src/index";

// PNG 2×2 đen
const PNG = Uint8Array.from(atob("iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAYAAABytg0kAAAAEklEQVR4nGNgYGD4z8DAwMAAAAQAAa5DP5wAAAAASUVORK5CYII="), (c) => c.charCodeAt(0));

async function textOf(bytes: Uint8Array): Promise<string[]> {
  const pdfjs = await import("pdfjs-dist/legacy/build/pdf.mjs");
  const doc = await pdfjs.getDocument({ data: bytes.slice(), isEvalSupported: false, disableFontFace: true, useSystemFonts: false }).promise;
  const out: string[] = [];
  for (let i = 1; i <= doc.numPages; i++) {
    const tc = await (await doc.getPage(i)).getTextContent();
    out.push(tc.items.map((it) => ("str" in it ? it.str : "")).join(" "));
  }
  await doc.destroy();
  return out;
}

async function formPdf() {
  const doc = await PDFDocument.create();
  const page = doc.addPage([595, 842]);
  const form = doc.getForm();
  const t = form.createTextField("hoten");
  t.addToPage(page, { x: 50, y: 700, width: 300, height: 24 });
  const c = form.createCheckBox("dongy");
  c.addToPage(page, { x: 50, y: 650, width: 16, height: 16 });
  const d = form.createDropdown("tinh");
  d.addOptions(["Ha Noi", "Da Nang", "TP HCM"]);
  d.addToPage(page, { x: 50, y: 600, width: 200, height: 24 });
  const r = form.createRadioGroup("gioitinh");
  r.addOptionToPage("Nam", page, { x: 50, y: 550, width: 14, height: 14 });
  r.addOptionToPage("Nu", page, { x: 100, y: 550, width: 14, height: 14 });
  return doc.save();
}

describe("biểu mẫu (PDF-06)", () => {
  it("liệt kê trường với trang và vị trí", async () => {
    const fields = await listFormFields(await formPdf());
    expect(fields.map((f) => [f.name, f.type])).toEqual([
      ["hoten", "text"],
      ["dongy", "checkbox"],
      ["tinh", "dropdown"],
      ["gioitinh", "radio"],
    ]);
    expect(fields[0].widgets[0].page).toBe(0);
    expect(fields[2].options).toContain("Da Nang");
  });
  it("điền chữ Latin + làm phẳng", async () => {
    const r = await fillForm(await formPdf(), { hoten: "Nguyen Van A", dongy: true, tinh: "Da Nang", gioitinh: "Nu" }, { flatten: true });
    expect(r.needAppearances).toBe(false);
    expect(r.warnings).toContain("formMayBeLost");
    expect((await listFormFields(r.bytes)).length).toBe(0);
    expect((await textOf(r.bytes))[0]).toContain("Nguyen Van A");
  });
  it("điền chữ tiếng Việt giữ giá trị, bật NeedAppearances, từ chối làm phẳng", async () => {
    const r = await fillForm(await formPdf(), { hoten: "Nguyễn Thị Hà", dongy: false });
    expect(r.needAppearances).toBe(true);
    const f = await listFormFields(r.bytes);
    expect(f.find((x) => x.name === "hoten")?.value).toBe("Nguyễn Thị Hà");
    await expect(fillForm(await formPdf(), { hoten: "Đà Nẵng" }, { flatten: true })).rejects.toMatchObject({ code: "FEATURE_UNAVAILABLE" });
  });
  it("phát hiện trường chữ ký (không xác minh)", async () => {
    const doc = await PDFDocument.load(await formPdf());
    const page = doc.getPage(0);
    const sigDict = doc.context.obj({ FT: "Sig", T: PDFString.of("ChuKy"), Type: "Annot", Subtype: "Widget", Rect: [300, 100, 500, 150], P: page.ref, V: doc.context.obj({ Type: "Sig" }) });
    const ref = doc.context.register(sigDict);
    doc.getForm().acroForm.addField(ref);
    page.node.addAnnot(ref);
    const bytes = await doc.save();
    const sigs = await listSignatures(bytes);
    expect(sigs).toEqual([{ name: "ChuKy", signed: true, page: 0 }]);
    const r = await placeImage(bytes, 0, { x: 50, y: 50, width: 100, height: 40 }, PNG, "image/png");
    expect(r.warnings).toContain("signatureInvalidated");
  });
});

describe("che dữ liệu thật (PDF-06)", () => {
  it("chữ trong trang bị che không còn trong tệp xuất", async () => {
    const doc = await PDFDocument.create();
    const font = await doc.embedFont(StandardFonts.Helvetica);
    doc.addPage([595, 842]).drawText("SECRET 0912345678 public text", { x: 50, y: 700, size: 14, font });
    doc.addPage([595, 842]).drawText("Page two keeps text", { x: 50, y: 700, size: 14, font });
    const before = await doc.save();
    expect((await textOf(before))[0]).toContain("SECRET");
    const r = await replacePagesWithImages(before, [{ index: 0, image: PNG, mime: "image/png" }]);
    const txt = await textOf(r.bytes);
    expect(txt[0]).not.toContain("SECRET");
    expect(txt[0]).not.toContain("0912345678");
    expect(txt[1]).toContain("Page two keeps text");
    const out = await PDFDocument.load(r.bytes);
    expect(out.getPageCount()).toBe(2);
    expect(new TextDecoder("latin1").decode(r.bytes)).not.toContain("SECRET");
  });
  it("trang xoay giữ kích thước hiển thị", async () => {
    const doc = await PDFDocument.create();
    const p = doc.addPage([595, 842]);
    p.setRotation({ type: "degrees" as never, angle: 90 } as never);
    const r = await replacePagesWithImages(await doc.save(), [{ index: 0, image: PNG, mime: "image/png" }]);
    const out = await PDFDocument.load(r.bytes);
    expect(out.getPage(0).getSize()).toEqual({ width: 842, height: 595 });
    expect(out.getPage(0).getRotation().angle).toBe(0);
  });
});

describe("gom văn bản (PDF → DOCX)", () => {
  const it2 = (str: string, x: number, y: number, h = 11, bold = false): TextItem => ({ str, x, y, width: str.length * h * 0.5, height: h, bold });
  it("dòng, đoạn, đề mục, gạch đầu dòng, nối từ", () => {
    const items = [
      it2("Hồ sơ đào tạo", 50, 780, 22, true),
      it2("Nâng cao năng lực chuyên", 50, 740),
      it2("môn cho đội ngũ.", 190, 740),
      it2("Dòng thứ hai của cùng đoạn, có từ bị ngắt chuyên-", 50, 726),
      it2("nghiệp.", 50, 712),
      it2("• Mục một", 50, 680),
      it2("• Mục hai", 50, 666),
      it2("Đoạn mới cách xa.", 50, 620),
    ];
    const paras = groupParagraphs(groupLines(items));
    expect(paras[0]).toMatchObject({ text: "Hồ sơ đào tạo", level: 1 });
    expect(paras[1].text).toBe("Nâng cao năng lực chuyên môn cho đội ngũ. Dòng thứ hai của cùng đoạn, có từ bị ngắt chuyênnghiệp.");
    expect(paras.filter((p) => p.bullet).length).toBe(2);
    expect(paras[paras.length - 1].text).toBe("Đoạn mới cách xa.");
    const html = paragraphsToHtml([paras]);
    expect(html).toContain("<h1>Hồ sơ đào tạo</h1>");
    expect(html).toContain("<li>Mục một</li>");
    expect(paragraphsToMarkdown([paras])).toContain("# Hồ sơ đào tạo");
  });
  it("văn bản OCR thuần → đoạn, chuẩn hóa NFC", () => {
    const p = plainTextToParagraphs("Ha\u0300 No\u0302\u0323i\nthu\u0309 \u0111o\u0302\n\n- gạch đầu dòng");
    expect(p[0].text).toBe("Hà Nội thủ đô");
    expect(p[1].bullet).toBe(true);
  });
});
