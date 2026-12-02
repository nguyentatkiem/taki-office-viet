/** Hồi quy lượt rà soát 2 (Word, phần engine) — dữ liệu hư cấu. */
import { describe, expect, it } from "vitest";
import { exportDocx, importDocx, snapshotBlocks } from "../src/index";
import { docXml, mkDocx, P } from "./mini-docx";

const A5 = '<w:sectPr><w:pgSz w:w="8391" w:h="11906"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="709" w:footer="709" w:gutter="0"/></w:sectPr>';
const sectOf = async (b: Uint8Array) => /<w:sectPr\b[\s\S]*<\/w:sectPr>/.exec(await docXml(b))![0];

describe("khổ giấy riêng (A5, Legal…)", () => {
  it("chỉ đổi lề: giữ nguyên pgSz gốc, chỉ ghi pgMar mới", async () => {
    const r = await importDocx(await mkDocx(P("Xin chào") + A5), { fidelity: true });
    const out = await exportDocx(r.html, { source: r.source, snapshot: snapshotBlocks(r.html), pageSize: r.page!.pageSize, landscape: r.page!.landscape, margins: { ...r.page!.margins!, left: 2000 } });
    const sect = await sectOf(out);
    expect(sect).toContain('<w:pgSz w:w="8391" w:h="11906"/>');
    expect(sect).toContain('w:left="2000"');
  });
  it("chỉ đổi hướng: giữ kích thước gốc, đổi chiều", async () => {
    const r = await importDocx(await mkDocx(P("Xin chào") + A5), { fidelity: true });
    const out = await exportDocx(r.html, { source: r.source, snapshot: snapshotBlocks(r.html), pageSize: r.page!.pageSize, landscape: true, margins: r.page!.margins });
    expect(await sectOf(out)).toContain('<w:pgSz w:w="11906" w:h="8391" w:orient="landscape"/>');
  });
  it("không đổi gì: sectPr giữ nguyên byte", async () => {
    const r = await importDocx(await mkDocx(P("Xin chào") + A5), { fidelity: true });
    const out = await exportDocx(r.html, { source: r.source, snapshot: snapshotBlocks(r.html), pageSize: r.page!.pageSize, landscape: r.page!.landscape, margins: r.page!.margins });
    expect(await sectOf(out)).toBe(A5);
  });
});

describe("quét khối", () => {
  it('thuộc tính chứa ">" (fldSimple w:instr) không làm lệch mã đoạn: lưu không sửa giữ nguyên', async () => {
    const body = `<w:p><w:fldSimple w:instr=" IF 2 > 1 &quot;có&quot; "><w:r><w:t>có</w:t></w:r></w:fldSimple></w:p>${P("Đoạn hai")}${P("Đoạn ba")}<w:sectPr/>`;
    const src = await mkDocx(body);
    const r = await importDocx(src, { fidelity: true });
    const out = await exportDocx(r.html, { source: r.source, snapshot: snapshotBlocks(r.html), pageSize: r.page?.pageSize, landscape: r.page?.landscape, margins: r.page?.margins });
    const xml = await docXml(out);
    expect(xml).toContain(body.replace("<w:sectPr/>", ""));
  });
});

describe("ngắt section trong w:sdt / w:customXml cấp thân", () => {
  const sect = (o = "") => `<w:sectPr><w:pgSz w:w="11906" w:h="16838"${o}/></w:sectPr>`;
  it("đếm đúng section và gắn đúng khối kết thúc", async () => {
    const { readHeaderFooter, sectionEndBlocks } = await import("../src/index");
    const body =
      P("Một") +
      `<w:sdt><w:sdtPr><w:tag w:val="x"/></w:sdtPr><w:sdtContent>${P("Hai")}<w:p><w:pPr>${sect()}</w:pPr></w:p></w:sdtContent></w:sdt>` +
      P("Ba") +
      `<w:customXml w:element="k">${P("Bốn")}<w:p><w:pPr>${sect(' w:orient="landscape"')}</w:pPr></w:p></w:customXml>` +
      P("Năm") +
      sect();
    const bytes = await mkDocx(body);
    const xml = await docXml(bytes);
    expect(sectionEndBlocks(xml)).toEqual(["B1.1", "B2"]);
    const m = await readHeaderFooter(bytes);
    expect(m.sections.length).toBe(3);
    expect(m.sections.map((s) => s.page?.endBlock)).toEqual(["B1.1", "B2", undefined]);
  });
});
