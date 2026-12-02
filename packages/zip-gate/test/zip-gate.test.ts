import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { sniff } from "../src/index";

async function zipWith(files: Record<string, string>) {
  const z = new JSZip();
  for (const [k, v] of Object.entries(files)) z.file(k, v);
  return z.generateAsync({ type: "uint8array" });
}

describe("sniff", () => {
  it("docx hợp lệ", async () => {
    const b = await zipWith({ "[Content_Types].xml": "<x/>", "word/document.xml": "<w/>" });
    expect((await sniff(b, "a.docx")).status).toBe("editable");
  });
  it("zip đổi tên thành docx", async () => {
    const b = await zipWith({ "readme.txt": "hi" });
    const r = await sniff(b, "a.docx");
    expect(r.status).toBe("unsupported");
    expect(r.reasonKey).toBe("sniff.plainZip");
  });
  it("xlsx đổi tên thành docx", async () => {
    const b = await zipWith({ "[Content_Types].xml": "<x/>", "xl/workbook.xml": "<w/>" });
    const r = await sniff(b, "bang.docx");
    expect(r.reasonKey).toBe("sniff.wrongExtension");
    expect(r.warnings).toEqual(["xlsx"]);
  });
  it("macro được cảnh báo", async () => {
    const b = await zipWith({ "[Content_Types].xml": "<x/>", "word/document.xml": "<w/>", "word/vbaProject.bin": "x" });
    expect((await sniff(b, "a.docx")).warnings).toContain("macro");
  });
  it("pdf hỏng / mã hóa", async () => {
    expect((await sniff(new TextEncoder().encode("hello"), "x.pdf")).reasonKey).toBe("sniff.notPdf");
    expect((await sniff(new TextEncoder().encode("%PDF-1.7\n/Encrypt 5 0 R\n"), "x.pdf")).reasonKey).toBe("sniff.pdfEncrypted");
  });
  it("định dạng cũ cần chuyển đổi", async () => {
    expect((await sniff(new Uint8Array([1, 2]), "cu.doc")).status).toBe("needsConversion");
  });
  it("md văn bản", async () => {
    expect((await sniff(new TextEncoder().encode("# Tiêu đề"), "a.md")).status).toBe("editable");
  });
});
