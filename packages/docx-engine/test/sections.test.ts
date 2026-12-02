import { describe, expect, it } from "vitest";
import { formatPageNumber, importDocx, readHeaderFooter, sectionEndBlocks, sectionPage, splitSections } from "../src/index";
import { mkDocx, P } from "./mini-docx";

const HREL = (id: string, t: string, target: string) => `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${t}" Target="${target}"/>`;
const PART = (tag: "hdr" | "ftr", text: string) =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:${tag} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:${tag}>`;

/** Hai section: A dọc (đầu trang "Phần A", trang đầu riêng "Bìa A"), B ngang (đầu trang "Phần B", đánh số lại từ 1, số La Mã). */
async function twoSections() {
  const sectA = `<w:sectPr><w:headerReference w:type="default" r:id="rH1"/><w:headerReference w:type="first" r:id="rH2"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1701" w:header="600" w:footer="500" w:gutter="0"/><w:titlePg/></w:sectPr>`;
  const sectB = `<w:sectPr><w:headerReference w:type="default" r:id="rH3"/><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="1000" w:right="1000" w:bottom="1000" w:left="1000" w:header="700" w:footer="700" w:gutter="0"/><w:pgNumType w:start="1" w:fmt="upperRoman"/><w:type w:val="oddPage"/></w:sectPr>`;
  const body = `${P("Một")}<w:p><w:pPr>${sectA}</w:pPr><w:r><w:t>Hai cuối A</w:t></w:r></w:p>${P("Ba")}${sectB}`;
  return mkDocx(
    body,
    { "word/header1.xml": PART("hdr", "Phần A"), "word/header2.xml": PART("hdr", "Bìa A"), "word/header3.xml": PART("hdr", "Phần B") },
    HREL("rH1", "header", "header1.xml") + HREL("rH2", "header", "header2.xml") + HREL("rH3", "header", "header3.xml"),
  );
}

describe("section cho PDF Word (DOC-05)", () => {
  it("đọc khổ, lề, đánh số, kiểu bắt đầu và đoạn kết thúc của từng section", async () => {
    const m = await readHeaderFooter(await twoSections());
    expect(m.sections).toHaveLength(2);
    const [a, b] = m.sections;
    expect(a.page).toMatchObject({ wTw: 11906, hTw: 16838, landscape: false, endBlock: "B1", start: "nextPage" });
    expect(a.page!.margins).toEqual({ top: 1134, right: 1134, bottom: 1134, left: 1701, header: 600, footer: 500 });
    expect(a.titlePg).toBe(true);
    expect(b.page).toMatchObject({ wTw: 16838, hTw: 11906, landscape: true, numStart: 1, numFmt: "upperRoman", start: "oddPage" });
    expect(b.page!.endBlock).toBeUndefined();
  });

  it("thiết lập trang của trình soạn lấy từ section CUỐI (không phải section đầu)", async () => {
    const r = await importDocx(await twoSections());
    expect(r.page?.landscape).toBe(true);
    expect(r.page?.margins?.left).toBe(1000);
  });

  it("sectionEndBlocks tính cả bảng vào thứ tự khối", () => {
    const xml = `<w:document xmlns:w="w"><w:body><w:tbl><w:tr><w:tc>${P("ô")}</w:tc></w:tr></w:tbl>${P("x")}<w:p><w:pPr><w:sectPr/></w:pPr></w:p>${P("y")}<w:sectPr/></w:body></w:document>`;
    expect(sectionEndBlocks(xml)).toEqual(["B2"]);
  });

  it("khổ giấy vô lý trong tệp hỏng → A4; lề âm lấy trị tuyệt đối", () => {
    const p = sectionPage(`<w:sectPr><w:pgSz w:w="99999999" w:h="5"/><w:pgMar w:top="-1440" w:right="0" w:bottom="1440" w:left="1440"/></w:sectPr>`);
    expect([p.wTw, p.hTw]).toEqual([11906, 16838]);
    expect(p.margins.top).toBe(1440);
    expect(p.margins.header).toBe(709);
  });

  it("định dạng số trang", () => {
    expect(formatPageNumber(4)).toBe("4");
    expect(formatPageNumber(4, "lowerRoman")).toBe("iv");
    expect(formatPageNumber(1994, "upperRoman")).toBe("MCMXCIV");
    expect(formatPageNumber(1, "lowerLetter")).toBe("a");
    expect(formatPageNumber(28, "upperLetter")).toBe("BB");
  });

  it("tách HTML trình soạn theo đoạn kết thúc section; đoạn ngắt bị xóa → gộp vào section sau", () => {
    const html = `<p data-tk-id="tk1_B0">Một</p><p data-tk-id="tk1_B1">Hai cuối A</p><ul><li><p data-tk-id="tk1_B2">Ba</p></li></ul>`;
    expect(splitSections(html, ["B1", undefined], "tk1")).toEqual([
      { section: 0, html: `<p data-tk-id="tk1_B0">Một</p><p data-tk-id="tk1_B1">Hai cuối A</p>` },
      { section: 1, html: `<ul><li><p data-tk-id="tk1_B2">Ba</p></li></ul>` },
    ]);
    // Ngắt section nằm trong danh sách → tách sau cả danh sách.
    expect(splitSections(html, ["B2", undefined], "tk1").map((c) => c.section)).toEqual([0, 1]);
    // Đoạn kết thúc section 0 đã bị xóa: mọi nội dung thuộc section cuối.
    expect(splitSections(`<p data-tk-id="tk1_B0">Một</p>`, ["B1", undefined], "tk1")).toEqual([{ section: 1, html: `<p data-tk-id="tk1_B0">Một</p>` }]);
    // Tiền tố khác (dán từ tài liệu khác) không khớp.
    expect(splitSections(html, ["B1", undefined], "tk9")).toEqual([{ section: 1, html }]);
  });

  it("ngắt section trong mục danh sách: tách danh sách tại mục đó, danh sách số đánh số tiếp", () => {
    const html = `<p data-tk-id="t_B0">Mở</p><ol><li data-tk-id="t_B1">Một</li><li data-tk-id="t_B2">Hai</li><li data-tk-id="t_B3">Ba</li></ol><p data-tk-id="t_B4">Kết</p>`;
    const out = splitSections(html, ["B2", undefined], "t");
    expect(out).toEqual([
      { section: 0, html: `<p data-tk-id="t_B0">Mở</p><ol><li data-tk-id="t_B1">Một</li><li data-tk-id="t_B2">Hai</li></ol>` },
      { section: 1, html: `<ol start="3"><li data-tk-id="t_B3">Ba</li></ol><p data-tk-id="t_B4">Kết</p>` },
    ]);
    // Danh sách có start sẵn và hai ngắt section trong cùng danh sách.
    const html2 = `<ol start="5" class="x"><li data-tk-id="t_B0">a</li><li data-tk-id="t_B1">b</li><li data-tk-id="t_B2">c</li></ol>`;
    expect(splitSections(html2, ["B0", "B1", undefined], "t")).toEqual([
      { section: 0, html: `<ol class="x" start="5"><li data-tk-id="t_B0">a</li></ol>` },
      { section: 1, html: `<ol class="x" start="6"><li data-tk-id="t_B1">b</li></ol>` },
      { section: 2, html: `<ol class="x" start="7"><li data-tk-id="t_B2">c</li></ol>` },
    ]);
  });

  it("một khối kết thúc nhiều section → các section sau là section rỗng", () => {
    const html = `<p data-tk-id="t_B0,t_B1">Gộp</p><p data-tk-id="t_B2">Sau</p>`;
    expect(splitSections(html, ["B0", "B1", undefined], "t")).toEqual([
      { section: 0, html: `<p data-tk-id="t_B0,t_B1">Gộp</p>` },
      { section: 1, html: "" },
      { section: 2, html: `<p data-tk-id="t_B2">Sau</p>` },
    ]);
  });

  it("thiết lập trang của section cuối không lấy nhầm sectPr cũ trong w:sectPrChange", async () => {
    const body = `${P("Thân")}<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708"/><w:sectPrChange w:id="1" w:author="X" w:date="2024-01-01T00:00:00Z"><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"/></w:sectPr></w:sectPrChange></w:sectPr>`;
    const r = await importDocx(await mkDocx(body));
    expect(r.page).toMatchObject({ pageSize: "A4", landscape: true });
    expect(r.page?.margins?.left).toBe(1440);
  });
});
