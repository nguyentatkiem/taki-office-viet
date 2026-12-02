import { execFileSync } from "node:child_process";
import { existsSync, mkdtempSync, readdirSync, rmSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import JSZip from "jszip";
import { XMLValidator } from "fast-xml-parser";
import { afterAll, describe, expect, it } from "vitest";
import { emptyHeaderFooter, exportDocx, importDocx, partForPage, partHtml, partToText, readHeaderFooter, snapshotBlocks, textToParagraphs, type HeaderFooterModel } from "../src/index";
import { richDocx } from "./rich-fixture";

const tmp = mkdtempSync(path.join(os.tmpdir(), "docx-hf-"));
afterAll(() => rmSync(tmp, { recursive: true, force: true }));
const hasSoffice = (() => {
  try {
    execFileSync("soffice", ["--version"], { stdio: "ignore" });
    return true;
  } catch {
    return false;
  }
})();

function pdfText(bytes: Uint8Array, name: string): { text: string; pages: number } {
  const dir = mkdtempSync(path.join(tmp, "lo-"));
  const src = path.join(dir, name);
  writeFileSync(src, bytes);
  const od = path.join(dir, "out");
  for (let i = 0; i < 2 && !(existsSync(od) && readdirSync(od).length); i++) {
    try {
      execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${dir}/profile`, "--convert-to", "pdf", "--outdir", od, src], { stdio: "ignore", timeout: 120000 });
    } catch {
      /* thử lại */
    }
  }
  const pdf = path.join(od, readdirSync(od)[0]);
  return { text: execFileSync("pdftotext", ["-layout", pdf, "-"]).toString(), pages: Number(/Pages:\s+(\d+)/.exec(execFileSync("pdfinfo", [pdf]).toString())?.[1]) };
}

async function wellFormed(bytes: Uint8Array) {
  const zip = await JSZip.loadAsync(bytes);
  for (const n of Object.keys(zip.files).filter((x) => /\.(xml|rels)$/.test(x))) expect(XMLValidator.validate(await zip.file(n)!.async("string")), n).toBe(true);
}

const long = Array.from({ length: 90 }, (_, i) => `<p>Dòng nội dung số ${i + 1} của tài liệu hư cấu.</p>`).join("");

describe("đầu trang, chân trang, số trang (DOC-05)", () => {
  it("đọc header/footer có sẵn: chữ, căn lề, trường PAGE/NUMPAGES; giữ phông/màu gốc", async () => {
    const m = await readHeaderFooter(await richDocx());
    expect(m.sections.length).toBe(2);
    const h = m.sections[0].parts.find((p) => p.kind === "header")!;
    expect(h.editable).toBe(true);
    expect(partToText(h)).toBe("CÔNG TY TNHH VÍ DỤ");
    expect(h.paragraphs[0].align).toBe("right");
    expect(h.paragraphs[0].baseRPr).toContain('w:val="808080"');
    const f = m.sections[0].parts.find((p) => p.kind === "footer")!;
    expect(partToText(f)).toBe("Trang {Trang}/{Tổng số trang}");
    expect(partHtml(f, { fields: "values", page: 2, total: 5 })).toContain("Trang 2/5");
    expect(partHtml(f, { fields: "chromium" })).toContain('<span class="pageNumber"></span>');
    // Section 2 không tự định nghĩa → kế thừa section 1.
    expect(partForPage(m, "footer", 1, 1)).toBe(f);
  });

  it("tài liệu mới: thêm chân trang 'Trang X/Y' căn giữa → LibreOffice hiện số trang trên từng trang", async () => {
    const hf: HeaderFooterModel = emptyHeaderFooter();
    hf.sections[0].parts.push({ kind: "footer", type: "default", editable: true, dirty: true, paragraphs: textToParagraphs("Trang {Trang}/{Tổng số trang}", { align: "center", bold: false, italic: false }) });
    hf.sections[0].parts.push({ kind: "header", type: "default", editable: true, dirty: true, paragraphs: textToParagraphs("Công ty TNHH Ví Dụ", { align: "right", bold: true, italic: false, sizePt: 10 }) });
    const out = await exportDocx(long, { headerFooter: hf });
    await wellFormed(out);
    const xml = (await (await JSZip.loadAsync(out)).file("word/document.xml")!.async("string")) as string;
    expect(xml).toMatch(/<w:footerReference w:type="default" r:id="[^"]+"\/>/);
    const back = await readHeaderFooter(out);
    expect(partToText(back.sections[0].parts.find((p) => p.kind === "footer"))).toBe("Trang {Trang}/{Tổng số trang}");
    if (hasSoffice) {
      const { text, pages } = pdfText(out, "moi.docx");
      expect(pages).toBeGreaterThanOrEqual(2);
      expect(text).toContain(`Trang 1/${pages}`);
      expect(text).toContain(`Trang ${pages}/${pages}`);
      expect(text).toContain("Công ty TNHH Ví Dụ");
    }
  }, 120000);

  it("sửa header có sẵn của tệp đã mở: giữ màu/phông gốc, phần khác của gói không đổi", async () => {
    const src = await richDocx();
    const r = await importDocx(src, { fidelity: true });
    const hf = r.headerFooter!;
    const h = hf.sections[0].parts.find((p) => p.kind === "header")!;
    h.paragraphs = textToParagraphs("CÔNG TY CỔ PHẦN VÍ DỤ", { align: "center", bold: false, italic: true }, h.paragraphs[0]);
    h.dirty = true;
    const out = await exportDocx(r.html, { source: r.source, snapshot: snapshotBlocks(r.html), headerFooter: hf, pageSize: r.page?.pageSize, landscape: r.page?.landscape, margins: r.page?.margins });
    await wellFormed(out);
    const z = await JSZip.loadAsync(out);
    const zs = await JSZip.loadAsync(src);
    const headerPath = Object.keys(z.files).find((n) => /^word\/header\d*\.xml$/.test(n))!;
    const hx = (await z.file(headerPath)!.async("string")) as string;
    expect(hx).toContain("CÔNG TY CỔ PHẦN VÍ DỤ");
    expect(hx).toContain('<w:jc w:val="center"/>');
    expect(hx).toContain('w:val="808080"');
    expect(hx).toMatch(/<w:i\/>/);
    // footer không sửa → y nguyên.
    const footerPath = Object.keys(z.files).find((n) => /^word\/footer\d*\.xml$/.test(n))!;
    expect(await z.file(footerPath)!.async("string")).toBe(await zs.file(footerPath)!.async("string"));
    if (hasSoffice) expect(pdfText(out, "sua.docx").text).toContain("CÔNG TY CỔ PHẦN VÍ DỤ");
  }, 120000);

  it("khác ở trang đầu: trang 1 dùng chân trang riêng, các trang sau dùng mặc định; chẵn lẻ ghi vào settings", async () => {
    const hf = emptyHeaderFooter();
    hf.sections[0].titlePg = true;
    hf.dirty = true;
    hf.sections[0].parts.push({ kind: "footer", type: "default", editable: true, dirty: true, paragraphs: textToParagraphs("Trang {Trang}", { align: "center", bold: false, italic: false }) });
    hf.sections[0].parts.push({ kind: "footer", type: "first", editable: true, dirty: true, paragraphs: textToParagraphs("Trang bìa", { align: "center", bold: false, italic: false }) });
    hf.evenAndOdd = true;
    hf.sections[0].parts.push({ kind: "header", type: "even", editable: true, dirty: true, paragraphs: textToParagraphs("Trang chẵn", { align: "left", bold: false, italic: false }) });
    const out = await exportDocx(long, { headerFooter: hf });
    await wellFormed(out);
    const z = await JSZip.loadAsync(out);
    const xml = (await z.file("word/document.xml")!.async("string")) as string;
    expect(xml).toMatch(/<w:titlePg\/>/);
    expect(await z.file("word/settings.xml")!.async("string")).toContain("<w:evenAndOddHeaders/>");
    const back = await readHeaderFooter(out);
    expect(back.sections[0].titlePg).toBe(true);
    expect(back.evenAndOdd).toBe(true);
    expect(partToText(partForPage(back, "footer", 1))).toBe("Trang bìa");
    expect(partToText(partForPage(back, "footer", 3))).toBe("Trang {Trang}");
    expect(partToText(partForPage(back, "header", 2))).toBe("Trang chẵn");
    if (hasSoffice) {
      const { text } = pdfText(out, "dau.docx");
      expect(text).toContain("Trang bìa");
      expect(text).toMatch(/Trang 3\b/);
      expect(text).toContain("Trang chẵn");
    }
  }, 120000);

  it("phần có ảnh/bảng là chỉ đọc và không bị ghi lại", async () => {
    const zip = await JSZip.loadAsync(await richDocx());
    const hp = Object.keys(zip.files).find((n) => /^word\/header\d*\.xml$/.test(n))!;
    const old = (await zip.file(hp)!.async("string")) as string;
    zip.file(hp, old.replace(/<\/w:hdr>/, "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"100\"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl><w:p/></w:hdr>"));
    const src = await zip.generateAsync({ type: "uint8array" });
    const m = await readHeaderFooter(src);
    const h = m.sections[0].parts.find((p) => p.kind === "header")!;
    expect(h.editable).toBe(false);
    expect(h.reason).toBe("table");
  });
});
