/**
 * Hồi quy rà soát chú thích cuối trang và đầu/chân trang có ảnh (dữ liệu hư cấu): dữ liệu gửi sang Main.
 * Đặt TAKI_DUMP_R3=<thư mục> để ghi các payload ra JSON (dựng PDF thật bằng Electron ngoài bộ test).
 */
import { readFileSync, writeFileSync } from "node:fs";
import path from "node:path";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { importDocx, partHeightPt } from "@taki/docx-engine";
import { buildPdfSections } from "../src/pdfSections";
import { fnFixture } from "./fn-fixture";

const run = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const ref = (id: number, extra = "") => `<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference ${extra} w:id="${id}"/></w:r>`;
const LOREM = "Nội dung hư cấu của báo cáo quý dùng để chiếm chỗ trên trang, mô tả tình hình kinh doanh, doanh thu, chi phí và kế hoạch của Công ty TNHH Ví Dụ.";
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';
const DUMP = process.env.TAKI_DUMP_R3;
const dump = (name: string, secs: unknown) => DUMP && writeFileSync(path.join(DUMP, `${name}.json`), JSON.stringify({ sections: secs, evenAndOdd: false }));

/** fnFixture với thân, chú thích (XML trong w:footnote) và settings thay thế. */
async function mk(bodyParas: string, notes: Record<number, string>, opts: { settings?: string; header?: boolean; rawNotes?: boolean } = {}) {
  const z = await JSZip.loadAsync(await fnFixture(1));
  const doc = await z.file("word/document.xml")!.async("string");
  const sect = /<w:sectPr>[\s\S]*<\/w:sectPr>/.exec(doc)![0];
  z.file("word/document.xml", doc.replace(/<w:body>[\s\S]*<\/w:body>/, `<w:body>${bodyParas}${opts.header === false ? sect.replace(/<w:headerReference[^>]*\/>/, "") : sect}</w:body>`));
  const sep = `<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>`;
  const ns = Object.entries(notes)
    .map(([id, t]) => `<w:footnote w:id="${id}">${opts.rawNotes ? t : `<w:p><w:r><w:footnoteRef/></w:r>${run(" " + t)}</w:p>`}</w:footnote>`)
    .join("");
  z.file("word/footnotes.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes ${W}>${sep}${ns}</w:footnotes>`);
  if (opts.settings) z.file("word/settings.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings ${W}>${opts.settings}</w:settings>`);
  return z.generateAsync({ type: "uint8array" });
}
async function sections(bytes: Uint8Array, final = false, edit?: (html: string) => string) {
  const r = await importDocx(bytes, { fidelity: true });
  const setup = { pageSize: "A4", landscape: false, margins: r.page!.margins! };
  return { r, secs: buildPdfSections({ html: edit ? edit(r.html) : r.html, model: r.headerFooter!, prefix: r.source?.prefix, setup, setupChanged: false, initialSetup: setup, print: r.print, title: "t", css: "", final }) };
}

describe("chú thích cuối trang — rà soát", () => {
  it("nhiều chú thích dài ở trang cuối: đủ cả 40 chú thích trong dữ liệu (Main thêm trang nối tiếp)", async () => {
    let body = "";
    for (let i = 0; i < 3; i++) body += `<w:p>${run(`Đoạn ${i + 1}. ${LOREM}`)}</w:p>`;
    const notes: Record<number, string> = {};
    let p = run("Đoạn cuối có nhiều tham chiếu.");
    for (let k = 1; k <= 40; k++) {
      notes[k] = `Chú thích số ${k} ` + "giải thích chi tiết nguồn số liệu và phương pháp tính của bộ phận kế toán ".repeat(2) + `KẾT-${k}.`;
      p += run(" x") + ref(k);
    }
    const { secs } = await sections(await mk(body + `<w:p>${p}</w:p>`, notes));
    expect(secs[0].footnotes).toHaveLength(40);
    expect(secs[0].footnotes!.map((n) => n.label)).toEqual(Array.from({ length: 40 }, (_, i) => String(i + 1)));
    dump("F1", secs);
  });

  it("một trang nhiều chú thích (dựng thật bằng Electron: xem tests/e2e/docx-hf.mjs)", async () => {
    let body = "";
    for (let i = 0; i < 90; i++) {
      if (i === 5) {
        let p = run(`Đoạn ${i + 1}. ${LOREM}`);
        for (let k = 1; k <= 12; k++) p += ref(k);
        body += `<w:p>${p}</w:p>`;
      } else body += `<w:p>${run(`Đoạn ${i + 1}. ${LOREM}`)}</w:p>`;
    }
    const notes = Object.fromEntries(Array.from({ length: 12 }, (_, k) => [k + 1, `Chú thích ${k + 1}: ` + "nguồn số liệu ".repeat(20)]));
    const { secs } = await sections(await mk(body, notes));
    expect(secs[0].footnotes).toHaveLength(12);
    dump("F2", secs);
    dump("F2none", (await sections(await mk(body.replace(/<w:r><w:rPr><w:rStyle w:val="FootnoteReference"\/><\/w:rPr><w:footnoteReference[^>]*\/><\/w:r>/g, ""), {}))).secs);
  });

  it("tham chiếu nằm trong liên kết: không lồng <a>, liên kết người dùng còn ở cả hai phía", async () => {
    const z = await JSZip.loadAsync(await mk(`<w:p>${run("Xem ")}<w:hyperlink r:id="rIdLink">${run("trang thông tin")}${ref(1)}${run(" của công ty ví dụ")}</w:hyperlink>${run(" hết.")}</w:p>`, { 1: "Chú thích về trang." }));
    const rels = (await z.file("word/_rels/document.xml.rels")!.async("string")).replace("</Relationships>", '<Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://vidu.example/thong-tin" TargetMode="External"/></Relationships>');
    z.file("word/_rels/document.xml.rels", rels);
    const { secs } = await sections(await z.generateAsync({ type: "uint8array" }));
    const p = /<p>Xem[\s\S]*?<\/p>/.exec(secs[0].html)![0];
    // Không có <a> mở bên trong <a> khác.
    let depth = 0;
    for (const t of p.matchAll(/<a\b|<\/a>/g)) {
      depth += t[0] === "<a" ? 1 : -1;
      expect(depth).toBeLessThanOrEqual(1);
    }
    expect(p).toMatch(/<a href="https:\/\/vidu\.example\/thong-tin">trang thông tin<\/a><a class="dx-fnl"[^>]*><sup[^>]*>1<\/sup><\/a><a href="https:\/\/vidu\.example\/thong-tin"> của công ty ví dụ<\/a>/);
    dump("F3", secs);
  });

  it("dấu tùy chỉnh (customMarkFollows): nhãn là dấu, không chiếm số, không in dấu hai lần", async () => {
    const body = `<w:p>${run("Câu có dấu tùy chỉnh")}<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:customMarkFollows="1" w:id="1"/><w:t>*</w:t></w:r>${run(" và câu thường")}${ref(2)}.</w:p>`;
    const { secs } = await sections(await mk(body, { 1: "Chú thích dấu sao.", 2: "Chú thích số một." }));
    expect(secs[0].footnotes!.map((n) => [n.label, !!n.custom])).toEqual([
      ["*", true],
      ["1", false],
    ]);
    const p = /<p>Câu[\s\S]*?<\/p>/.exec(secs[0].html)![0];
    expect(p).not.toMatch(/\*\s*\*/);
    expect((p.replace(/<[^>]+>/g, "").match(/\*/g) ?? []).length).toBe(1);
  });

  it("bản cuối: tham chiếu trong đoạn bị xóa (theo dõi thay đổi) không in, không chiếm số", async () => {
    const body = `<w:p>${run("Câu giữ lại.")}<w:del w:id="9" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:delText xml:space="preserve"> Câu bị xóa</w:delText></w:r><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="1"/></w:r></w:del>${run(" Câu sau")}${ref(2)}</w:p>`;
    const { secs, r: r0 } = await sections(await mk(body, { 1: "Chú thích của câu đã xóa.", 2: "Chú thích còn lại." }), true);

    expect(secs[0].footnotes!.map((n) => [n.label, n.paras.join("")])).toEqual([["1", "Chú thích còn lại."]]);
  });

  it("tham chiếu bị nhân đôi khi sao chép: bản in giữ một tham chiếu như tệp lưu", async () => {
    const body = `<w:p>${run("Câu một")}${ref(1)}${run(" câu hai")}${ref(2)}</w:p>`;
    const { secs } = await sections(await mk(body, { 1: "Chú thích một.", 2: "Chú thích hai." }), false, (html) => {
      const span = /<span data-tk-opaque="fn:1"[^>]*>[^<]*<\/span>/.exec(html)![0];
      return html.replace("câu hai", "câu hai " + span);
    });
    expect(secs[0].footnotes!.map((n) => n.label)).toEqual(["1", "2"]);
    expect((secs[0].html.match(/class="dx-fnl"/g) ?? []).length).toBe(2);
  });

  it("đánh số lại mỗi section, kể cả section liền mạch gộp chung trang", async () => {
    const sp = `<w:pPr><w:sectPr><w:type w:val="continuous"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1701" w:right="1134" w:bottom="1134" w:left="1701" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr></w:pPr>`;
    const body = `<w:p>${sp}${run("Phần một")}${ref(1)}</w:p><w:p>${run("Phần hai")}${ref(2)}</w:p>`;
    const z = await JSZip.loadAsync(await mk(body, { 1: "Chú thích phần một.", 2: "Chú thích phần hai." }, { settings: '<w:footnotePr><w:numRestart w:val="eachSect"/></w:footnotePr>' }));
    z.file("word/document.xml", (await z.file("word/document.xml")!.async("string")).replace(/(<w:body>[\s\S]*)<w:sectPr>/, (_m, a) => a + '<w:sectPr><w:type w:val="continuous"/>'));
    const { r, secs } = await sections(await z.generateAsync({ type: "uint8array" }));
    expect(r.print?.footnoteRestart).toBe("eachSect");
    expect(secs.flatMap((s) => (s.footnotes ?? []).map((n) => n.label))).toEqual(["1", "1"]);
  });

  it("nội dung chú thích đầy đủ: định dạng, xuống dòng, bảng, danh sách số; đoạn rỗng <w:p/> không gộp", async () => {
    const numbering = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering ${W}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%1)"/></w:lvl></w:abstractNum><w:num w:numId="5"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;
    const num = `<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="5"/></w:numPr></w:pPr>`;
    const note = `<w:p><w:r><w:footnoteRef/></w:r><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve"> Đậm</w:t></w:r><w:r><w:br/><w:t>dòng hai</w:t></w:r></w:p><w:p/><w:p>${num}${run("mục một")}</w:p><w:p>${num}${run("mục hai")}</w:p><w:tbl><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p>${run("Ô A")}</w:p></w:tc><w:tc><w:p>${run("Ô B")}</w:p></w:tc></w:tr></w:tbl>`;
    const z = await JSZip.loadAsync(await mk(`<w:p>${run("Câu")}${ref(1)}</w:p>`, { 1: note }, { rawNotes: true }));
    z.file("word/numbering.xml", numbering);
    const { secs } = await sections(await z.generateAsync({ type: "uint8array" }));
    const n = secs[0].footnotes![0];

    expect(n.html).toContain('<sup class="tk-fnlabel"></sup>');
    expect(n.html).toMatch(/font-weight:700"> Đậm<\/span><br>dòng hai/);
    expect(n.html).toContain("a)\t</span>mục một");
    expect(n.html).toContain("b)\t</span>mục hai");
    expect(n.html).toMatch(/<table[\s\S]*Ô A[\s\S]*Ô B[\s\S]*<\/table>/);
    // Đoạn chữ thuần (dự phòng) không gộp đoạn rỗng với đoạn sau.
    expect(n.paras.join("|")).toBe("Đậm\ndòng hai||mục một|mục hai|Ô A|Ô B");
  });
});

/* ------------------------- đầu/chân trang ------------------------- */

async function withHeader(header: string, extraRels = "", media: Record<string, Uint8Array> = {}) {
  const z = await JSZip.loadAsync(await fnFixture(5));
  z.file("word/header1.xml", header);
  const rels = (await z.file("word/_rels/header1.xml.rels")!.async("string")).replace("</Relationships>", extraRels + "</Relationships>");
  z.file("word/_rels/header1.xml.rels", rels);
  for (const [k, v] of Object.entries(media)) z.file(k, v);
  return z.generateAsync({ type: "uint8array" });
}
const pic = (rid: string, attr = "r:embed") => `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="x"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip ${attr}="${rid}"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic>`;
async function hfBuild(bytes: Uint8Array) {
  const { r, secs } = await sections(bytes);
  return { hdr: r.headerFooter!.sections[0].parts.find((p) => p.kind === "header")!, secs };
}
const hdrXml = (inner: string) => `<?xml version="1.0" encoding="UTF-8"?><w:hdr ${W}>${inner}</w:hdr>`;

describe("đầu/chân trang có ảnh — rà soát", () => {
  it("ảnh nền neo sau chữ (cả trang): không tính vào chiều cao đầu trang, định vị theo trang, lớp sau chữ", async () => {
    const anchor = `<w:drawing><wp:anchor behindDoc="1" distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="7560310" cy="10692130"/><wp:wrapNone/><wp:docPr id="2" name="Nen"/>${pic("rIdImg")}</wp:anchor></w:drawing>`;
    const { hdr, secs } = await hfBuild(await withHeader(hdrXml(`<w:p><w:r>${anchor}</w:r><w:r><w:t>CÔNG TY VÍ DỤ</w:t></w:r></w:p>`)));
    expect(partHeightPt(hdr)).toBeLessThan(30);
    expect(secs[0].marginTopPt!).toBeLessThan(secs[0].heightPt / 4);
    expect(secs[0].header.default).toMatch(/<div class="tk-anc tk-behind" style="position:absolute;left:calc\(var\(--tk-ox,0pt\) \+ 0pt \+ 0\.00pt\);top:calc\(var\(--tk-oy,0pt\) \+ 0pt \+ 0\.00pt\);width:595\.3pt;height:841\.9pt/);
    dump("H1", secs);
  });

  it("logo neo trước chữ căn phải theo lề, dọc theo lề trên: định vị tuyệt đối, không đẩy chiều cao", async () => {
    const anchor = `<w:drawing><wp:anchor behindDoc="0" simplePos="0" relativeHeight="2" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:align>right</wp:align></wp:positionH><wp:positionV relativeFrom="topMargin"><wp:posOffset>127000</wp:posOffset></wp:positionV><wp:extent cx="914400" cy="914400"/><wp:wrapNone/><wp:docPr id="2" name="Logo"/>${pic("rIdImg")}</wp:anchor></w:drawing>`;
    const { hdr, secs } = await hfBuild(await withHeader(hdrXml(`<w:p><w:r>${anchor}</w:r><w:r><w:t>CÔNG TY VÍ DỤ</w:t></w:r></w:p>`)));
    expect(partHeightPt(hdr)).toBeLessThan(30);
    expect(secs[0].header.default).toContain('class="tk-anc" style="position:absolute;left:calc(var(--tk-ox,0pt) + var(--tk-ml,0pt) + (var(--tk-pw,0pt) - var(--tk-ml,0pt) - var(--tk-mr,0pt)) - 72.00pt);top:calc(var(--tk-oy,0pt) + 0pt + 10.00pt)');
  });

  it("ảnh PNG khai kích thước khổng lồ (bom giải nén): không nhúng, đánh dấu thiếu", async () => {
    const png = new Uint8Array(readFileSync(path.resolve(__dirname, "../../../packages/pdf-ops/test/fixtures/ocr-vi.png")));
    const bomb = png.slice();
    // IHDR: rộng/cao 60000 × 60000.
    new DataView(bomb.buffer).setUint32(16, 60000);
    new DataView(bomb.buffer).setUint32(20, 60000);
    const d = `<w:drawing><wp:inline><wp:extent cx="457200" cy="457200"/><wp:docPr id="3" name="L"/>${pic("rIdImg")}</wp:inline></w:drawing>`;
    const { hdr } = await hfBuild(await withHeader(hdrXml(`<w:p><w:r>${d}</w:r><w:r><w:t>CÔNG TY BOM</w:t></w:r></w:p>`), "", { "word/media/logo.png": bomb }));
    expect(hdr.printHtml).not.toContain("data:image");
    expect(hdr.printIncomplete).toBe(true);
  });

  it("ảnh liên kết ngoài (r:link): không tải, đánh dấu thiếu", async () => {
    const d = `<w:drawing><wp:inline><wp:extent cx="457200" cy="304800"/><wp:docPr id="3" name="L"/>${pic("rIdExt", "r:link")}</wp:inline></w:drawing>`;
    const { hdr } = await hfBuild(await withHeader(hdrXml(`<w:p><w:r>${d}</w:r><w:r><w:t>X</w:t></w:r></w:p>`), '<Relationship Id="rIdExt" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="https://attacker.example/p.png" TargetMode="External"/>'));
    expect(hdr.printHtml).not.toContain("attacker.example");
    expect(hdr.printIncomplete).toBe(true);
  });

  it("tab định vị (ptab) căn giữa/phải và SECTIONPAGES theo section", async () => {
    const d = `<w:drawing><wp:inline><wp:extent cx="457200" cy="304800"/><wp:docPr id="3" name="L"/>${pic("rIdImg")}</wp:inline></w:drawing>`;
    const fld = (code: string) => `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> ${code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run("1")}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
    const { hdr } = await hfBuild(await withHeader(hdrXml(`<w:p><w:r>${d}</w:r>${run("Trái")}<w:r><w:ptab w:relativeTo="margin" w:alignment="center" w:leader="none"/></w:r>${run("Giữa")}<w:r><w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/></w:r>${run("Trang ")}${fld("PAGE")}${run("/")}${fld("SECTIONPAGES")}</w:p>`)));
    expect(hdr.printHtml).toMatch(/<span style="flex:1 1 0;text-align:left">[\s\S]*Trái<\/span><span style="flex:0 1 auto;text-align:center">Giữa<\/span><span style="flex:1 1 0;text-align:right">Trang <span class="pageNumber"><\/span>\/<span class="sectionPages"><\/span><\/span>/);
  });
});
