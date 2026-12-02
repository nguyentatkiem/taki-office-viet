import { PDFDocument } from "pdf-lib";
import { describe, expect, it } from "vitest";
import { fillForm, listFormFields } from "../src/forms";
import { groupParagraphs, paragraphsToHtml, paragraphsToMarkdown, type Line } from "../src/textlayout";

async function formPdf(): Promise<Uint8Array> {
  const doc = await PDFDocument.create();
  const page = doc.addPage([400, 400]);
  const form = doc.getForm();
  const ol = form.createOptionList("nhom");
  ol.addOptions(["A", "B", "C"]);
  ol.enableMultiselect();
  ol.select(["A", "C"]);
  ol.addToPage(page, { x: 10, y: 300, width: 100, height: 60 });
  const dd = form.createDropdown("tinh");
  dd.addOptions(["Ha Noi", "Hue"]);
  dd.select("Hue");
  dd.addToPage(page, { x: 10, y: 200, width: 100, height: 20 });
  const rg = form.createRadioGroup("gioi");
  rg.addOptionToPage("nam", page, { x: 10, y: 100, width: 15, height: 15 });
  rg.addOptionToPage("nu", page, { x: 40, y: 100, width: 15, height: 15 });
  rg.select("nam");
  return doc.save();
}

describe("biểu mẫu — chọn nhiều và bỏ chọn", () => {
  it("danh sách chọn nhiều giữ đủ lựa chọn và báo multiSelect", async () => {
    const bytes = await formPdf();
    const f = (await listFormFields(bytes)).find((x) => x.name === "nhom")!;
    expect(f.multiSelect).toBe(true);
    expect(f.value).toEqual(["A", "C"]);
    const r = await fillForm(bytes, { nhom: ["B", "C"] });
    expect((await listFormFields(r.bytes)).find((x) => x.name === "nhom")!.value).toEqual(["B", "C"]);
  });
  it("giá trị rỗng bỏ chọn dropdown, radio, danh sách", async () => {
    const r = await fillForm(await formPdf(), { tinh: "", gioi: "", nhom: [] });
    const fields = await listFormFields(r.bytes);
    const v = (n: string) => fields.find((x) => x.name === n)!.value;
    expect(v("tinh")).toBeNull();
    expect(v("gioi")).toBeNull();
    expect(v("nhom")).toEqual([]);
  });
});

const L = (text: string, y: number, height = 10): Line => ({ text, y, x: 50, height, bold: false });

describe("bố cục văn bản PDF → Markdown/HTML", () => {
  it("danh sách đánh số giữ nguyên số", () => {
    const paras = groupParagraphs([L("3. Bước ba", 700), L("4. Bước bốn", 686), L("• Ý phụ", 672)]);
    const md = paragraphsToMarkdown([paras]);
    expect(md).toContain("3\\. Bước ba");
    expect(md).toContain("4\\. Bước bốn");
    expect(md).toContain("- Ý phụ");
    const html = paragraphsToHtml([paras]);
    expect(html).toContain("<p>3. Bước ba</p>");
    expect(html).toContain("<li>Ý phụ</li>");
  });
  it("không nối gạch nối kiểu e-mail; nối từ dài bị ngắt", () => {
    const a = groupParagraphs([L("Gửi qua e-", 700), L("mail cho phòng.", 686)]);
    expect(a[0].text).toBe("Gửi qua e-mail cho phòng.");
    const b = groupParagraphs([L("Ứng dụng trong infor-", 700), L("mation retrieval.", 686)]);
    expect(b[0].text).toBe("Ứng dụng trong information retrieval.");
    const c = groupParagraphs([L("Mã số AB-", 700), L("cd dự án.", 686)]);
    expect(c[0].text).toBe("Mã số AB-cd dự án.");
  });
  it("ký tự Markdown trong văn bản được thoát", () => {
    const md = paragraphsToMarkdown([[{ text: "# không phải đề mục *a* _b_ [c]", level: 0, bullet: false }]]);
    expect(md).toBe("\\# không phải đề mục \\*a\\* \\_b\\_ \\[c\\]");
  });
});
