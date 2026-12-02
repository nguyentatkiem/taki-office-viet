/** Hồi quy rà soát ô trường/công thức: hình trong trường, nhận xét, bookmark, ô dán, trường lồng (dữ liệu hư cấu). */
import { readFileSync } from "node:fs";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { exportDocx, importDocx, snapshotBlocks } from "../src/index";
import { findInlineObjects } from "../src/inlineobj";
import { docXml, mkDocx, P, SECT, W } from "./mini-docx";

const run = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const B = '<w:r><w:fldChar w:fldCharType="begin"/></w:r>';
const S = '<w:r><w:fldChar w:fldCharType="separate"/></w:r>';
const E = '<w:r><w:fldChar w:fldCharType="end"/></w:r>';
const I = (t: string) => `<w:r><w:instrText xml:space="preserve">${t}</w:instrText></w:r>`;
const save = async (html: string, r: Awaited<ReturnType<typeof importDocx>>, extra: { comments?: typeof r.comments } = {}) =>
  exportDocx(html, { source: r.source, snapshot: snapshotBlocks(r.html), pageSize: r.page?.pageSize, landscape: r.page?.landscape, margins: r.page?.margins, ...extra });
const NS = 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';
const drawing = `<w:drawing><wp:inline ${NS}><wp:extent cx="457200" cy="304800"/><wp:docPr id="1" name="Anh"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="a.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImg"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>`;
const count = (s: string, re: RegExp) => (s.match(re) ?? []).length;

describe("rà soát ô trường/công thức", () => {
  it("INCLUDEPICTURE (kết quả là hình) và HYPERLINK không thành ô chữ: hình và liên kết còn", async () => {
    const png = readFileSync(new URL("../../pdf-ops/test/fixtures/ocr-vi.png", import.meta.url));
    const body = `<w:p>${run("Ảnh: ")}${B}${I(' INCLUDEPICTURE "https://vidu.example/a.png" \\* MERGEFORMATINET ')}${S}<w:r>${drawing}</w:r>${E}</w:p><w:p>${run("Xem ")}${B}${I(' HYPERLINK "https://vidu.example/" ')}${S}${run("trang ví dụ")}${E}</w:p>${SECT()}`;
    const bytes = await mkDocx(body, { "word/media/a.png": png as unknown as string }, '<Relationship Id="rIdImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/a.png"/>', '<Default Extension="png" ContentType="image/png"/>');
    const r = await importDocx(bytes, { fidelity: true });
    expect(r.html).not.toContain("data-tk-opaque");
    expect(r.html).toMatch(/<img src="data:image\/png/);
    expect(r.html).toMatch(/<a href="https:\/\/vidu\.example\/">trang ví dụ<\/a>/);
  });

  it("nhận xét neo trong kết quả trường: không gộp, nhận xét còn khi sửa đoạn", async () => {
    const F = `${B}${I(" DATE ")}${S}<w:commentRangeStart w:id="0"/>${run("02/12/2026")}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>${E}`;
    const comments = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments ${W}><w:comment w:id="0" w:author="Lan" w:date="2026-01-01T00:00:00Z"><w:p>${run("Kiểm tra ngày")}</w:p></w:comment></w:comments>`;
    const src = await mkDocx(`<w:p>${run("Ngày ")}${F}${run(" xong")}</w:p>${SECT()}`, { "word/comments.xml": comments }, '<Relationship Id="rIdC" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>', '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>');
    const r = await importDocx(src, { fidelity: true });
    expect(r.html).not.toContain("data-tk-opaque");
    const out = await save(r.html.replace("Ngày", "Hôm nay"), r, { comments: r.comments });
    const xml = await docXml(out);
    const z = await JSZip.loadAsync(out);
    const refs = [...xml.matchAll(/<w:commentReference\b[^>]*w:id="([^"]+)"/g)].map((m) => m[1]);
    expect(refs.length).toBe(1);
    const cx = (await z.file("word/comments.xml")?.async("string")) ?? "";
    expect(cx).toContain(`w:id="${refs[0]}"`);
    expect(cx).toContain("Kiểm tra ngày");
    expect(xml).toContain("Hôm nay");
  });

  it("bookmark nằm trong trường: không nhân đôi khi sửa đoạn", async () => {
    const F = `${B}${I(" DATE ")}${S}<w:bookmarkStart w:id="7" w:name="_Ngay"/>${run("02/12/2026")}<w:bookmarkEnd w:id="7"/>${E}`;
    const r = await importDocx(await mkDocx(`<w:p>${run("Ngày ")}${F}${run(" xong")}</w:p>${SECT()}`), { fidelity: true });
    const xml = await docXml(await save(r.html.replace("Ngày", "Hôm nay"), r));
    expect(count(xml, /<w:bookmarkStart\b[^>]*w:id="7"/g)).toBe(1);
    expect(count(xml, /<w:bookmarkEnd\b[^>]*w:id="7"/g)).toBe(1);
    expect(xml).toContain(F);
  });

  it("ô dán từ tài liệu khác (khóa khác tiền tố) thành chữ, không lấy nhầm trường của tài liệu này", async () => {
    const F1 = `${B}${I(" MERGEFIELD So_tai_khoan ")}${S}${run("«So_tai_khoan»")}${E}`;
    const r = await importDocx(await mkDocx(`${P("Đoạn một")}<w:p>${run("TK: ")}${F1}</w:p>${SECT()}`), { fidelity: true });
    const foreign = '<span data-tk-opaque="op:khac123:0" data-label="02/12/2026">02/12/2026</span>';
    const legacy = '<span data-tk-opaque="op:0" data-label="01/01/2026">01/01/2026</span>';
    const xml = await docXml(await save(r.html.replace("Đoạn một", `Ngày lập ${foreign} ${legacy}`).replace("TK: ", "Số TK: "), r));
    expect(count(xml, /MERGEFIELD So_tai_khoan/g)).toBe(1);
    expect(xml.indexOf("MERGEFIELD")).toBeGreaterThan(xml.indexOf("Số TK: "));
    expect(xml).toContain("02/12/2026");
    expect(xml).toContain("01/01/2026");
  });

  it("sao chép ô trong cùng tài liệu: cả hai bản giữ trường (như Word), bookmark chỉ một lần — kể cả dán trước bản gốc", async () => {
    const F1 = `${B}${I(" MERGEFIELD So_tai_khoan ")}${S}<w:bookmarkStart w:id="3" w:name="_TK"/>${run("«So_tai_khoan»")}<w:bookmarkEnd w:id="3"/>${E}`;
    const r = await importDocx(await mkDocx(`${P("Đoạn một")}<w:p>${run("TK: ")}${F1}</w:p>${SECT()}`), { fidelity: true });
    const chip = /<span data-tk-opaque="op:[^"]+"[^>]*>[^<]*<\/span>/.exec(r.html)![0];
    const xml = await docXml(await save(r.html.replace("Đoạn một", `Bản sao ${chip}`).replace("TK: ", "Số TK: "), r));
    expect(count(xml, /MERGEFIELD So_tai_khoan/g)).toBe(2);
    expect(count(xml, /<w:bookmarkStart\b/g)).toBe(1);
    expect(count(xml, /<w:bookmarkEnd\b/g)).toBe(1);
    expect(xml).not.toMatch(/[]/);
  });

  it("trường lồng: nhãn là kết quả của trường ngoài cùng", async () => {
    const F = `${B}${I(" IF ")}${B}${I(" MERGEFIELD Gioi_tinh ")}${S}${run("«Gioi_tinh»")}${E}${I(' = "Nam" "Ông" "Bà" ')}${S}${run("Bà")}${E}`;
    const xml = await docXml(await mkDocx(`<w:p>${F}</w:p>${SECT()}`));
    expect(findInlineObjects(xml).map((o) => o.label)).toEqual(["Bà"]);
    const noResult = `${B}${I(" IF ")}${B}${I(" MERGEFIELD Gioi_tinh ")}${S}${run("«Gioi_tinh»")}${E}${I(' = "Nam" "Ông" "Bà" ')}${E}`;
    expect(findInlineObjects(await docXml(await mkDocx(`<w:p>${noResult}</w:p>${SECT()}`))).map((o) => o.label)).toEqual(["{IF}"]);
  });
});

describe("tham chiếu chú thích trong vùng bị xóa", () => {
  it("mở: ô tham chiếu nằm trong <del>; sửa đoạn rồi lưu: run tham chiếu vẫn trong w:del", async () => {
    const W2 = `${W} xmlns:wp="x"`;
    const fn = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes ${W2}><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r>${run(" Chú thích đã xóa.")}</w:p></w:footnote></w:footnotes>`;
    const REF = '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="1"/></w:r>';
    const body = `<w:p>${run("Câu giữ lại.")}<w:del w:id="9" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:delText xml:space="preserve"> Câu bị xóa</w:delText></w:r>${REF}</w:del>${run(" Câu sau.")}</w:p>${SECT()}`;
    const src = await mkDocx(body, { "word/footnotes.xml": fn }, '<Relationship Id="rIdF" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>', '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>');
    const r = await importDocx(src, { fidelity: true });
    expect(r.html).toMatch(/<del data-rev="\d+"[^>]*><span data-tk-opaque="fn:1"/);
    const xml = await docXml(await save(r.html.replace("Câu sau.", "Câu sau đã sửa."), r));
    expect(xml).toContain("Câu sau đã sửa.");
    expect(xml).toMatch(/<w:del\b[^>]*>(?:(?!<\/w:del>)[\s\S])*<w:footnoteReference w:id="1"\/>/);
    expect(count(xml, /<w:footnoteReference\b/g)).toBe(1);
  });
});
