/** Sửa chú thích cuối trang, mã trường và công thức (dữ liệu hư cấu). */
import { execFileSync } from "node:child_process";
import { existsSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import JSZip from "jszip";
import { XMLValidator } from "fast-xml-parser";
import { afterAll, describe, expect, it } from "vitest";
import { computeFieldResult, editFootnotesXml, exportDocx, fieldEditProblem, fieldInstr, importDocx, inlineObjectInfo, isNestedField, latexToOmml, ommlToLatex, readPrintInfo, rewriteField, snapshotBlocks } from "../src/index";
import { docXml, mkDocx, SECT, W } from "./mini-docx";

const run = (t: string, rPr = "") => `<w:r>${rPr}<w:t xml:space="preserve">${t}</w:t></w:r>`;
const B = '<w:r><w:fldChar w:fldCharType="begin"/></w:r>';
const S = '<w:r><w:fldChar w:fldCharType="separate"/></w:r>';
const E = '<w:r><w:fldChar w:fldCharType="end"/></w:r>';
const I = (t: string) => `<w:r><w:instrText xml:space="preserve">${t}</w:instrText></w:r>`;
const M = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';
const FN_REL = '<Relationship Id="rIdF" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>';
const FN_CT = '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>';
const fnXml = (body: string) =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes ${W}><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>${body}</w:footnotes>`;
const REF = (id: number) => `<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;
const NOTE = (id: number, t: string) => `<w:footnote w:id="${id}"><w:p><w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>${run(` ${t}`, '<w:rPr><w:i/></w:rPr>')}</w:p></w:footnote>`;

const tmp = mkdtempSync(path.join(os.tmpdir(), "tk-edits-"));
afterAll(() => rmSync(tmp, { recursive: true, force: true }));
const hasSoffice = (() => {
  try {
    execFileSync("soffice", ["--version"], { stdio: "ignore" });
    return true;
  } catch {
    return false;
  }
})();
function loText(bytes: Uint8Array, name: string): string {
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
  return execFileSync("pdftotext", ["-layout", path.join(od, readdirSync(od)[0]), "-"]).toString();
}
async function wellFormed(bytes: Uint8Array) {
  const zip = await JSZip.loadAsync(bytes);
  for (const n of Object.keys(zip.files).filter((x) => /\.(xml|rels)$/.test(x))) expect(XMLValidator.validate(await zip.file(n)!.async("string")), n).toBe(true);
}

describe("sửa chú thích cuối trang", () => {
  it("thay chữ, giữ pPr/dấu tham chiếu; chữ thuần bỏ nghiêng/đậm của run nền (như màn hình); chú thích khác giữ nguyên", () => {
    const xml = fnXml(NOTE(1, "Chú thích một.") + NOTE(2, "Chú thích hai."));
    const out = editFootnotesXml(xml, { "1": ["Đã sửa <một>", "Đoạn hai"] });
    expect(out).toContain('<w:pStyle w:val="FootnoteText"/>');
    expect(out).toMatch(/<w:footnote w:id="1"><w:p><w:pPr><w:pStyle w:val="FootnoteText"\/><\/w:pPr><w:r><w:rPr><w:rStyle w:val="FootnoteReference"\/><\/w:rPr><w:footnoteRef\/><\/w:r><w:r><w:t xml:space="preserve"> Đã sửa &lt;một&gt;<\/w:t>/);
    expect(out).toContain("Đoạn hai");
    expect(out).toContain(NOTE(2, "Chú thích hai."));
    expect(out).toContain('<w:footnote w:type="separator" w:id="-1">');
    expect(XMLValidator.validate(out)).toBe(true);
  });

  it("lưu đè: footnotes.xml có nội dung mới, tham chiếu giữ nguyên; LibreOffice đọc được", async () => {
    const body = `<w:p>${run("Đoạn có chú thích")}${REF(1)}${run(" và tiếp")}${REF(2)}</w:p>${SECT()}`;
    const src = await mkDocx(body, { "word/footnotes.xml": fnXml(NOTE(1, "Nguồn cũ A.") + NOTE(2, "Nguồn cũ B.")) }, FN_REL, FN_CT);
    const r = await importDocx(src, { fidelity: true });
    const out = await exportDocx(r.html, { source: r.source, snapshot: snapshotBlocks(r.html), footnoteEdits: { "2": ["Nguồn mới đã sửa B."] } });
    await wellFormed(out);
    const pi = await readPrintInfo(out);
    expect(pi.footnotes["1"]).toEqual(["Nguồn cũ A."]);
    expect(pi.footnotes["2"]).toEqual(["Nguồn mới đã sửa B."]);
    expect((await docXml(out)).match(/<w:footnoteReference\b/g)?.length).toBe(2);
    if (hasSoffice) {
      const t = loText(out, "fn.docx");
      expect(t).toContain("Nguồn mới đã sửa B.");
      expect(t).toContain("Nguồn cũ A.");
    }
  }, 180000);
});

describe("sửa mã trường", () => {
  const complex = `${B}${I(" DATE \\@ &quot;d/M/yyyy&quot; ")}${S}${run("1/1/2020", '<w:rPr><w:b/></w:rPr>')}${E}`;
  it("trường phức: đổi mã, kết quả mới giữ rPr, đặt w:dirty", () => {
    const out = rewriteField(complex, { code: 'DATE \\@ "dd/MM/yyyy"', result: "02/12/2026" });
    expect(out).toContain('w:fldCharType="begin" w:dirty="true"');
    expect(out).toContain('<w:instrText xml:space="preserve"> DATE \\@ &quot;dd/MM/yyyy&quot; </w:instrText>');
    expect(out).toContain('<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">02/12/2026</w:t></w:r>');
    expect(out).not.toContain("1/1/2020");
    expect(XMLValidator.validate(`<x ${W}>${out}</x>`)).toBe(true);
  });
  it("fldSimple và trường chưa có kết quả", () => {
    const s = rewriteField(`<w:fldSimple w:instr=" PAGE ">${run("3")}</w:fldSimple>`, { code: "NUMPAGES", result: "9" });
    expect(s).toBe('<w:fldSimple w:instr=" NUMPAGES " w:dirty="true"><w:r><w:t xml:space="preserve">9</w:t></w:r></w:fldSimple>');
    const n = rewriteField(`${B}${I(" REF a ")}${E}`, { code: "REF b \\h", result: null });
    expect(n).toContain('w:fldCharType="separate"');
    expect(n).toContain(" REF b \\h ");
  });
  it("tính lại kết quả", () => {
    const d = new Date(2026, 11, 2, 9, 5);
    expect(computeFieldResult('DATE \\@ "dd/MM/yyyy"', { now: d })).toBe("02/12/2026");
    expect(computeFieldResult('TIME \\@ "HH:mm"', { now: d })).toBe("09:05");
    expect(computeFieldResult("PAGE", { page: 4 })).toBe("4");
    expect(computeFieldResult("NUMPAGES", { pages: 12 })).toBe("12");
    expect(computeFieldResult("MERGEFIELD HoTen")).toBe("«HoTen»");
    expect(computeFieldResult("REF muc1 \\h", { bookmarks: { muc1: "Mục 1" } })).toBe("Mục 1");
    expect(computeFieldResult("SEQ Bang", { seq: { Bang: 2 } })).toBe("3");
    expect(computeFieldResult("AUTHOR")).toBeNull();
  });
  it("lưu đè qua ô đã sửa: XML trường mới trong document.xml", async () => {
    const body = `<w:p>${run("Ngày lập: ")}${complex}</w:p>${SECT()}`;
    const src = await mkDocx(body);
    const r = await importDocx(src, { fidelity: true });
    const info = await inlineObjectInfo(r.source!.bytes, r.source!.prefix);
    const key = Object.keys(info)[0];
    expect(info[key]).toEqual({ kind: "field", code: 'DATE \\@ "d/M/yyyy"' });
    const html = r.html.replace(`data-tk-opaque="${key}"`, `data-tk-opaque="${key}" data-tk-edit="1"`);
    const out = await exportDocx(html, { source: r.source, snapshot: snapshotBlocks(r.html), opaqueEdits: { [key]: { field: { code: "MERGEFIELD HoTen", result: "«HoTen»" } } } });
    await wellFormed(out);
    const xml = await docXml(out);
    expect(xml).toContain(" MERGEFIELD HoTen ");
    expect(xml).toContain('w:dirty="true"');
    expect(xml).toContain("«HoTen»");
  });
});

describe("công thức LaTeX ↔ OMML", () => {
  it("phân số, chỉ số, căn, tổng, ma trận, ngoặc", () => {
    const o = latexToOmml("x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}");
    expect(o).toMatch(/^<m:oMath><m:r>/);
    expect(o).toContain("<m:f><m:num>");
    expect(o).toContain('<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>');
    expect(o).toContain("<m:sSup><m:e><m:r><m:t xml:space=\"preserve\">b</m:t></m:r></m:e><m:sup><m:r><m:t xml:space=\"preserve\">2</m:t></m:r></m:sup></m:sSup>");
    expect(o).toContain("±");
    const s = latexToOmml("\\sum_{i=1}^{n} x_i^2");
    expect(s).toContain('<m:chr m:val="∑"/>');
    expect(s).toContain("<m:sSubSup>");
    const m = latexToOmml("A = \\begin{pmatrix} 1 & 2 \\\\ 3 & 4 \\end{pmatrix}");
    expect(m).toContain('<m:begChr m:val="("/>');
    expect((m.match(/<m:mr>/g) ?? []).length).toBe(2);
    expect(latexToOmml("\\sqrt[3]{x}")).toContain("<m:deg><m:r>");
    expect(latexToOmml("\\left[ a \\right)")).toContain('<m:endChr m:val=")"/>');
    for (const x of [o, s, m]) expect(XMLValidator.validate(`<x ${M}>${x}</x>`)).toBe(true);
  });
  it("aligned/gathered → mảng phương trình (m:eqArr), mỗi dòng một m:e; khứ hồi về aligned", () => {
    const o = latexToOmml("\\begin{aligned} DT &= \\sum_{k=1}^{3} a_k \\\\ &\\approx 215 \\text{ tỷ} \\end{aligned}", true);
    expect(o).toContain("<m:eqArr><m:e>");
    expect((o.match(/<m:e>/g) ?? []).length).toBeGreaterThanOrEqual(2);
    expect(o).not.toContain("&amp;");
    expect(XMLValidator.validate(`<x ${M}>${o}</x>`)).toBe(true);
    expect(latexToOmml("\\begin{gathered} a \\\\ b \\end{gathered}")).toContain("<m:eqArr>");
    // Khứ hồi (không dùng \text: chữ thường trong OMML chưa đọc ngược thành \text — giới hạn sẵn có).
    const o2 = latexToOmml("\\begin{aligned} y &= \\frac{a}{b} \\\\ &\\le 2 \\end{aligned}", true);
    const back = ommlToLatex(o2);
    expect(back.lossy).toBe(false);
    expect(back.latex).toMatch(/^\\begin\{aligned\}.*\\\\.*\\end\{aligned\}$/);
    expect(latexToOmml(back.latex, true)).toBe(o2);
  });
  it("báo lỗi cú pháp bằng tiếng Việt", () => {
    expect(() => latexToOmml("\\frac{1}{")).toThrow(/Thiếu/);
    expect(() => latexToOmml("\\foo")).toThrow(/chưa hỗ trợ/);
    expect(() => latexToOmml("a}")).toThrow();
    expect(() => latexToOmml("")).toThrow(/trống/);
  });
  it("khứ hồi OMML → LaTeX → OMML giữ cấu trúc", () => {
    for (const src of ["\\frac{a}{b}", "x^{2}+y_{1}", "\\sqrt[3]{x}", "\\sum_{i=1}^{n} {i}", "\\begin{pmatrix}1 & 2 \\\\ 3 & 4\\end{pmatrix}", "\\alpha +\\beta \\le \\pi"]) {
      const o = latexToOmml(src);
      const back = ommlToLatex(o);
      expect(back.lossy).toBe(false);
      expect(latexToOmml(back.latex)).toBe(o);
    }
    expect(ommlToLatex("<m:oMath><m:acc><m:e><m:r><m:t>x</m:t></m:r></m:e></m:acc></m:oMath>").lossy).toBe(true);
  });
  it("lưu đè công thức đã sửa; LibreOffice hiển thị", async () => {
    const eq = `<m:oMath ${M}><m:r><m:t>x+1</m:t></m:r></m:oMath>`;
    const body = `<w:p>${run("Công thức: ")}${eq}</w:p>${SECT()}`;
    const src = await mkDocx(body);
    const r = await importDocx(src, { fidelity: true });
    const info = await inlineObjectInfo(r.source!.bytes, r.source!.prefix);
    const key = Object.keys(info)[0];
    expect(info[key].kind).toBe("equation");
    expect(info[key].code).toBe("x+1");
    const html = r.html.replace(`data-tk-opaque="${key}"`, `data-tk-opaque="${key}" data-tk-edit="1"`);
    const omml = latexToOmml("\\frac{y}{2}+z^{3}");
    const out = await exportDocx(html, { source: r.source, snapshot: snapshotBlocks(r.html), opaqueEdits: { [key]: { omml } } });
    await wellFormed(out);
    const xml = await docXml(out);
    expect(xml).toContain("<m:f><m:num>");
    expect(xml).not.toContain("x+1");
    // Cần mô-đun LibreOffice Math (thiếu thì LibreOffice bỏ mọi công thức OMML, kể cả công thức gốc).
    if (hasSoffice && existsSync("/usr/lib/libreoffice/program/libsmlo.so")) {
      const t = loText(out, "eq.docx");
      expect(t).toContain("Công thức");
      // LibreOffice vẽ công thức thành đối tượng (pdftotext không lấy được chữ): kiểm tra qua bản DOCX do LibreOffice ghi lại.
      const dir = mkdtempSync(path.join(tmp, "lo-rt-"));
      writeFileSync(path.join(dir, "in.docx"), out);
      execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${dir}/profile`, "--convert-to", "docx:MS Word 2007 XML", "--outdir", path.join(dir, "o"), path.join(dir, "in.docx")], { stdio: "ignore", timeout: 120000 });
      const lo = await docXml(new Uint8Array(readFileSync(path.join(dir, "o", "in.docx"))));
      expect(lo).toMatch(/<m:f>/);
      expect(lo).toMatch(/<m:sSup>/);
    }
  }, 180000);
});

describe("hồi quy (rà soát W2)", () => {
  const B = '<w:r><w:fldChar w:fldCharType="begin"/></w:r>';
  const S = '<w:r><w:fldChar w:fldCharType="separate"/></w:r>';
  const E = '<w:r><w:fldChar w:fldCharType="end"/></w:r>';
  const I = (t: string) => `<w:r><w:instrText xml:space="preserve">${t}</w:instrText></w:r>`;

  it("fldSimple: mã chứa $&, $', $` không bị String.replace diễn giải; XML hợp lệ, mã khứ hồi đúng", () => {
    const xml = '<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>';
    for (const code of ["MERGEFIELD Gia$&", "MERGEFIELD Gia$'", "MERGEFIELD Gia$`", "MERGEFIELD Gia$1"]) {
      const out = rewriteField(xml, { code, result: "x" });
      expect(XMLValidator.validate(`<r ${W}>${out}</r>`)).toBe(true);
      expect(fieldInstr(out).trim()).toBe(code);
    }
    const self = rewriteField('<w:fldSimple w:instr=" PAGE "/>', { code: "MERGEFIELD A$'", result: "k$&q" });
    expect(XMLValidator.validate(`<r ${W}>${self}</r>`)).toBe(true);
    expect(self).toContain("k$&amp;q");
  });

  it("trường lồng nhau (IF { MERGEFIELD }): nhận diện, chỉ xem, rewriteField không xóa trường con", () => {
    const xml = `${B}${I(" IF ")}${B}${I(" MERGEFIELD Gioi ")}${S}<w:r><w:t>Nam</w:t></w:r>${E}${I(' = "Nam" "Ông" "Bà" ')}${S}<w:r><w:t>Ông</w:t></w:r>${E}`;
    expect(isNestedField(xml)).toBe(true);
    expect(rewriteField(xml, { code: fieldInstr(xml).trim(), result: null })).toBe(xml);
    expect(isNestedField(`${B}${I(" PAGE ")}${S}<w:r><w:t>1</w:t></w:r>${E}`)).toBe(false);
    expect(isNestedField(`<w:fldSimple w:instr=" IF "><w:r><w:fldChar w:fldCharType="begin"/></w:r></w:fldSimple>`)).toBe(true);
  });

  it("danh sách cho phép: chặn INCLUDETEXT/INCLUDEPICTURE/LINK/DDE và mã có {…}", () => {
    for (const c of ['INCLUDETEXT "C:\\\\a.docx"', 'INCLUDEPICTURE "http://x.invalid/a.png"', "LINK Excel.Sheet a b", "DDEAUTO cmd", "IF { PAGE } = 1 a b", ""]) expect(fieldEditProblem(c)).not.toBeNull();
    for (const c of ["PAGE", " DATE \\@ \"dd/MM/yyyy\" ", "MERGEFIELD HoTen", "NUMPAGES"]) expect(fieldEditProblem(c)).toBeNull();
    const simple = '<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>';
    expect(rewriteField(simple, { code: 'INCLUDETEXT "a.docx"', result: null })).toBe(simple);
  });

  it("chú thích tự đóng <w:footnote/> không nuốt chú thích kế tiếp", () => {
    const xml = `<w:footnotes ${W}><w:footnote w:id="3"/><w:footnote w:id="4"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>cu</w:t></w:r></w:p></w:footnote></w:footnotes>`;
    const out = editFootnotesXml(xml, { "4": ["moi"] });
    expect(out).toContain('<w:footnote w:id="3"/>');
    expect(out).toContain("moi");
    expect(out).not.toContain(">cu<");
    expect(XMLValidator.validate(out)).toBe(true);
  });

  it("LaTeX: ma trận quá nhiều ô, lồng sâu không dùng ngoặc → lỗi tiếng Việt, không phình OMML", () => {
    const amp = "\\begin{matrix}" + "&".repeat(1300) + "\\\\".repeat(1300) + "\\end{matrix}";
    expect(() => latexToOmml(amp)).toThrow(/Ma trận quá lớn/);
    for (const s of ["\\frac ".repeat(660) + "a ".repeat(661), "\\sqrt ".repeat(660) + "a", "\\sum ".repeat(790) + "a", "x^".repeat(1990) + "a", "\\left(".repeat(600)]) {
      const t0 = Date.now();
      let out = "";
      try {
        out = latexToOmml(s.slice(0, 4000));
      } catch (e) {
        expect(String(e)).toMatch(/LatexError|lồng|quá|ngoặc|Thiếu|thiếu/);
      }
      expect(out.length).toBeLessThan(300_000);
      expect(Date.now() - t0).toBeLessThan(1000);
    }
    expect(latexToOmml("\\begin{pmatrix}a&b\\\\c&d\\end{pmatrix}")).toContain("<m:m>");
  });
});
