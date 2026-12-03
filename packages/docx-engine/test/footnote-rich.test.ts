/** Sửa chú thích cuối trang giữ định dạng từng chữ (w:rPr từng run) — dữ liệu hư cấu. */
import { execFileSync } from "node:child_process";
import { existsSync, mkdtempSync, readdirSync, rmSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import JSZip from "jszip";
import { XMLValidator } from "fast-xml-parser";
import { afterAll, describe, expect, it } from "vitest";
import { editFootnotesXml, exportDocx, importDocx, readPrintInfo, snapshotBlocks, type NotePara } from "../src/index";
import { mkDocx, SECT, W } from "./mini-docx";

const run = (t: string, rPr = "") => `<w:r>${rPr}<w:t xml:space="preserve">${t}</w:t></w:r>`;
const FN_REL = '<Relationship Id="rIdF" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>';
const FN_CT = '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>';
const fnXml = (body: string) =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes ${W}><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>${body}</w:footnotes>`;
const REF = (id: number) => `<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;
// Run chữ đầu: cỡ 9 pt, nghiêng — rPr nền (cỡ chữ được giữ, nghiêng theo định dạng mới).
const NOTE = (id: number, t: string) => `<w:footnote w:id="${id}"><w:p><w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>${run(` ${t}`, '<w:rPr><w:i/><w:sz w:val="18"/></w:rPr>')}</w:p></w:footnote>`;

const tmp = mkdtempSync(path.join(os.tmpdir(), "tk-fnrich-"));
afterAll(() => rmSync(tmp, { recursive: true, force: true }));
const hasSoffice = (() => {
  try {
    execFileSync("soffice", ["--version"], { stdio: "ignore" });
    return true;
  } catch {
    return false;
  }
})();

const RICH: NotePara[] = [
  [{ t: "Nguồn: " }, { t: "Tổng cục Ví Dụ", b: true }, { t: ", năm 2026", i: true }, { t: " (m" }, { t: "2", sup: true }, { t: ", H" }, { t: "2", sub: true }, { t: "O), " }, { t: "xem trang", u: true, href: "https://vidu.example/a?b=1&c=2" }],
  "Đoạn hai thuần.",
];

describe("chú thích có định dạng", () => {
  it("ghi run với w:rPr theo thứ tự lược đồ; giữ pPr, dấu tham chiếu, cỡ chữ nền; liên kết thành trường HYPERLINK", () => {
    const out = editFootnotesXml(fnXml(NOTE(1, "Cũ.") + NOTE(2, "Giữ nguyên.")), { "1": RICH });
    expect(XMLValidator.validate(out)).toBe(true);
    const n1 = /<w:footnote w:id="1">([\s\S]*?)<\/w:footnote>/.exec(out)![1];
    expect(n1.startsWith('<w:p><w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>')).toBe(true);
    // Run thường: nghiêng gốc bị bỏ (định dạng theo run), cỡ chữ giữ.
    expect(n1).toContain('<w:r><w:rPr><w:sz w:val="18"/></w:rPr><w:t xml:space="preserve"> Nguồn: </w:t></w:r>');
    expect(n1).toContain('<w:r><w:rPr><w:b/><w:bCs/><w:sz w:val="18"/></w:rPr><w:t xml:space="preserve">Tổng cục Ví Dụ</w:t></w:r>');
    expect(n1).toContain('<w:r><w:rPr><w:i/><w:iCs/><w:sz w:val="18"/></w:rPr><w:t xml:space="preserve">, năm 2026</w:t></w:r>');
    expect(n1).toContain('<w:rPr><w:sz w:val="18"/><w:vertAlign w:val="superscript"/></w:rPr><w:t xml:space="preserve">2</w:t>');
    expect(n1).toContain('<w:rPr><w:sz w:val="18"/><w:vertAlign w:val="subscript"/></w:rPr><w:t xml:space="preserve">2</w:t>');
    expect(n1).toContain('<w:fldSimple w:instr=" HYPERLINK &quot;https://vidu.example/a?b=1&amp;c=2&quot; "><w:r><w:rPr><w:color w:val="0563C1"/><w:sz w:val="18"/><w:u w:val="single"/></w:rPr><w:t xml:space="preserve">xem trang</w:t></w:r></w:fldSimple>');
    // Đoạn hai: chữ thuần — rPr gốc của run chữ đầu bỏ đậm/nghiêng/gạch/chỉ số (như màn hình/PDF), giữ cỡ chữ; cùng
    // kiểu đoạn, không lặp dấu tham chiếu.
    expect(n1).toContain('<w:p><w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr><w:r><w:rPr><w:sz w:val="18"/></w:rPr><w:t xml:space="preserve">Đoạn hai thuần.</w:t></w:r></w:p>');
    expect((n1.match(/<w:footnoteRef\/>/g) ?? []).length).toBe(1);
    expect(out).toContain(NOTE(2, "Giữ nguyên."));
  });

  it("liên kết không an toàn (javascript:) → chữ thường", () => {
    const out = editFootnotesXml(fnXml(NOTE(1, "Cũ.")), { "1": [[{ t: "bấm", href: "javascript:alert(1)" }]] });
    expect(out).not.toContain("HYPERLINK");
    expect(out).not.toContain("javascript");
  });

  it("lưu đè + đọc lại: chú thích có chữ đậm; LibreOffice đọc được", async () => {
    const body = `<w:p>${run("Đoạn có chú thích")}${REF(1)}${run(" và tiếp")}${REF(2)}</w:p>${SECT()}`;
    const src = await mkDocx(body, { "word/footnotes.xml": fnXml(NOTE(1, "Nguồn cũ A.") + NOTE(2, "Nguồn cũ B.")) }, FN_REL, FN_CT);
    const r = await importDocx(src, { fidelity: true });
    const out = await exportDocx(r.html, { source: r.source, snapshot: snapshotBlocks(r.html), footnoteEdits: { "2": RICH } });
    const zip = await JSZip.loadAsync(out);
    const fx = await zip.file("word/footnotes.xml")!.async("string");
    expect(XMLValidator.validate(fx)).toBe(true);
    expect(fx).toContain("<w:b/><w:bCs/>");
    const pi = await readPrintInfo(out);
    expect(pi.footnotes["1"]).toEqual(["Nguồn cũ A."]);
    expect(pi.footnotes["2"]?.[0]).toContain("Tổng cục Ví Dụ");
    // HTML đọc lại (PDF/In, hộp sửa) có chữ đậm và chỉ số trên.
    expect(pi.footnotesHtml?.["2"]).toMatch(/font-weight:\s*(bold|700)|<b>|<strong>/);
    if (hasSoffice) {
      const dir = mkdtempSync(path.join(tmp, "lo-"));
      writeFileSync(path.join(dir, "fn.docx"), out);
      const od = path.join(dir, "out");
      for (let i = 0; i < 2 && !(existsSync(od) && readdirSync(od).length); i++) {
        try {
          execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${dir}/profile`, "--convert-to", "pdf", "--outdir", od, path.join(dir, "fn.docx")], { stdio: "ignore", timeout: 120000 });
        } catch {
          /* thử lại */
        }
      }
      const pdf = path.join(od, readdirSync(od)[0]);
      const t = execFileSync("pdftotext", ["-layout", pdf, "-"]).toString();
      expect(t).toContain("Tổng cục Ví Dụ");
      expect(t).toContain("Nguồn cũ A.");
      // Phông đậm được dùng cho chữ đậm trong chú thích.
      const fonts = execFileSync("pdffonts", [pdf]).toString();
      expect(fonts).toMatch(/Bold/);
    }
  }, 180000);
});
