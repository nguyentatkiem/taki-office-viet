import { execFileSync } from "node:child_process";
import { existsSync, mkdtempSync, readdirSync, rmSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import JSZip from "jszip";
import { XMLValidator } from "fast-xml-parser";
import { afterAll, describe, expect, it } from "vitest";
import { exportDocx, importDocx, snapshotBlocks, type CommentInfo } from "../src/index";
import { assertWellFormedPackage } from "../src/fidelity";
import { docXml, mkDocx, P, SECT, texts, W } from "./mini-docx";
import { PNG_B64 } from "./rich-fixture";

const tmp = mkdtempSync(path.join(os.tmpdir(), "docx-fidrev-"));
afterAll(() => rmSync(tmp, { recursive: true, force: true }));
const hasSoffice = (() => {
  try {
    execFileSync("soffice", ["--version"], { stdio: "ignore" });
    return true;
  } catch {
    return false;
  }
})();

/** LibreOffice mở được và dựng ra PDF (trả chữ của PDF). */
function libreText(bytes: Uint8Array, name: string): string {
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
  if (!existsSync(od) || !readdirSync(od).length) throw new Error(`LibreOffice không mở được ${name}`);
  return execFileSync("pdftotext", ["-layout", path.join(od, readdirSync(od)[0]), "-"]).toString();
}

async function part(b: Uint8Array, n: string) {
  return (await (await JSZip.loadAsync(b)).file(n)?.async("string")) ?? "";
}

async function wellFormed(b: Uint8Array) {
  const z = await JSZip.loadAsync(b);
  for (const n of Object.keys(z.files).filter((x) => /\.(xml|rels)$/.test(x))) expect(XMLValidator.validate(await z.file(n)!.async("string")), n).toBe(true);
}

async function save(src: Uint8Array, edit: (h: string) => string = (h) => h, comments?: CommentInfo[]) {
  const r = await importDocx(src, { fidelity: true });
  const out = await exportDocx(edit(r.html), { source: r.source, snapshot: snapshotBlocks(r.html), comments: comments ?? r.comments, pageSize: r.page?.pageSize, landscape: r.page?.landscape, margins: r.page?.margins });
  await wellFormed(out);
  return { out, r };
}

const tc = (t: string, pr = "") => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${pr}</w:tcPr>${t === "-" ? "<w:p/>" : P(t)}</w:tc>`;

describe("hồi quy rà soát · lưu đè DOCX", () => {
  it("ô gộp dọc có <w:p/> tự đóng: sửa ô khác vẫn ra XML hợp lệ, LibreOffice mở được", async () => {
    const tbl = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${tc("A1", '<w:vMerge w:val="restart"/>')}${tc("B1")}</w:tr><w:tr>${tc("-", "<w:vMerge/>")}${tc("B2")}</w:tr></w:tbl>`;
    const { out } = await save(await mkDocx(P("Trước") + tbl + P("Sau") + SECT()), (h) => h.replace("B1<", "B1 sửa<"));
    const xml = await docXml(out);
    expect(xml).not.toContain("<w:p/></w:p>");
    expect(xml).toContain('<w:vMerge w:val="restart"/>');
    if (hasSoffice) expect(libreText(out, "vmerge.docx")).toContain("B1 sửa");
  }, 120000);

  it("đoạn trống mới và bảng mới (ô trống) trong tệp đã mở: XML hợp lệ", async () => {
    await save(await mkDocx(P("Trước") + P("Sau") + SECT()), (h) => h + '<p></p><table><tbody><tr><th colspan="1" rowspan="1"><p></p></th><td colspan="1" rowspan="1"><p></p></td></tr></tbody></table><p></p>');
  });

  it("gói hỏng không bao giờ được ghi: kiểm tra hợp lệ ném lỗi", async () => {
    const z = new JSZip();
    z.file("word/document.xml", "<w:document><w:body><w:p/></w:p></w:body></w:document>");
    await expect(assertWellFormedPackage(await z.generateAsync({ type: "uint8array" }))).rejects.toThrow(/DOCX_INVALID_OUTPUT/);
  });

  it("mở-lưu nhiều lần, mỗi lần thêm ảnh: không trùng rId; ảnh trùng nội dung dùng lại tệp; ảnh bị xóa không để lại tệp mồ côi", async () => {
    let bytes = await mkDocx(P("Đầu") + SECT());
    for (let i = 0; i < 3; i++) {
      ({ out: bytes } = await save(bytes, (h) => h + `<p>Ảnh ${i} <img src="data:image/png;base64,${PNG_B64}" width="20" height="20"></p>`));
      const ids = [...(await part(bytes, "word/_rels/document.xml.rels")).matchAll(/Id="([^"]+)"/g)].map((m) => m[1]);
      expect(new Set(ids).size).toBe(ids.length);
    }
    const media = Object.keys((await JSZip.loadAsync(bytes)).files).filter((n) => n.startsWith("word/media/") && !n.endsWith("/"));
    expect(media.length).toBe(1);
    // Xóa mọi đoạn có ảnh → quan hệ và tệp ảnh được dọn.
    ({ out: bytes } = await save(bytes, (h) => h.replace(/<p[^>]*>Ảnh \d[^<]*<img[^>]*><\/p>/g, "")));
    expect(await part(bytes, "word/_rels/document.xml.rels")).not.toMatch(/relationships\/image/);
    expect(Object.keys((await JSZip.loadAsync(bytes)).files).filter((n) => n.startsWith("word/media/") && !n.endsWith("/")).length).toBe(0);
  });

  it("không có nhận xét → không thêm comments.xml rỗng và quan hệ của nó", async () => {
    const { out } = await save(await mkDocx(P("A") + SECT()), (h) => h.replace("A<", "A sửa<"));
    expect((await JSZip.loadAsync(out)).file("word/comments.xml")).toBeNull();
    expect(await part(out, "word/_rels/document.xml.rels")).not.toContain("comments");
  });

  it("nhận xét gắn trong header (trình soạn không thấy) được giữ khi lưu", async () => {
    const comments = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments ${W}><w:comment w:id="5" w:author="Lan"><w:p><w:r><w:t>Nhận xét ở đầu trang</w:t></w:r></w:p></w:comment></w:comments>`;
    const hdr = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr ${W}><w:p><w:commentRangeStart w:id="5"/><w:r><w:t>Đầu</w:t></w:r><w:commentRangeEnd w:id="5"/><w:r><w:commentReference w:id="5"/></w:r></w:p></w:hdr>`;
    const src = await mkDocx(
      P("Thân") + `<w:sectPr><w:headerReference w:type="default" r:id="rIdH"/><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>`,
      { "word/comments.xml": comments, "word/header1.xml": hdr },
      `<Relationship Id="rIdC" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/><Relationship Id="rIdH" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>`,
      `<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>`,
    );
    const { out } = await save(src, (h) => h.replace("Thân<", "Thân sửa<"));
    expect(await part(out, "word/comments.xml")).toContain("Nhận xét ở đầu trang");
    expect(await part(out, "word/_rels/document.xml.rels")).toContain("comments.xml");
  });

  it("sửa đoạn có bookmark (mục lục trỏ tới) và nhận xét lạ: bookmark/nhận xét giữ theo vị trí ký tự", async () => {
    const src = await mkDocx(`<w:p><w:bookmarkStart w:id="1" w:name="_Toc111"/><w:r><w:t>Tiêu đề</w:t></w:r><w:bookmarkEnd w:id="1"/><w:r><w:t xml:space="preserve"> cuối</w:t></w:r></w:p>` + P("Sau") + SECT());
    const { out } = await save(src, (h) => h.replace("Tiêu đề", "Tiêu đề mới"));
    const xml = await docXml(out);
    const p = /<w:p\b(?:(?!<\/w:p>)[\s\S])*?_Toc111[\s\S]*?<\/w:p>/.exec(xml)![0];
    const plain = p.replace(/<w:bookmarkStart[^>]*\/>/, "[").replace(/<w:bookmarkEnd[^>]*\/>/, "]").replace(/<[^>]+>/g, "");
    expect(plain.replace(/\s+/g, " ")).toMatch(/^\[Tiêu đề\] ?mới cuối$|^\[Tiêu đề mới\] cuối$/);
  });

  it("bảng lồng: sửa ô bảng ngoài vẫn giữ viền/tô nền của bảng trong", async () => {
    const inner = `<w:tbl><w:tblPr><w:tblW w:w="2000" w:type="dxa"/><w:tblBorders><w:top w:val="double" w:sz="12" w:color="FF0000"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:shd w:val="clear" w:fill="00FF00"/></w:tcPr>${P("Trong")}</w:tc></w:tr></w:tbl>`;
    const outer = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${P("Ngoài")}</w:tc><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${inner}${P("")}</w:tc></w:tr></w:tbl>`;
    for (const edit of [(h: string) => h.replace("Ngoài<", "Ngoài sửa<"), (h: string) => h.replace("Trong<", "Trong sửa<")]) {
      const { out } = await save(await mkDocx(P("a") + outer + P("b") + SECT()), edit);
      const xml = await docXml(out);
      expect(xml).toContain('w:color="FF0000"');
      expect(xml).toContain('w:fill="00FF00"');
    }
  });

  it("hộp văn bản: chữ trong hộp hiện khóa (chỉ đọc); sửa đoạn chứa hộp vẫn giữ hộp", async () => {
    const tb = `<w:p><w:r><w:t xml:space="preserve">Chủ </w:t></w:r><w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:100pt;height:50pt"><v:textbox><w:txbxContent><w:p><w:r><w:t>Nội dung hộp</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>`;
    const src = await mkDocx(P("Trước") + tb + P("Sau") + SECT());
    const r = await importDocx(src, { fidelity: true });
    expect(r.html).toMatch(/<div data-tk-locked="textbox"[^>]*data-text="Nội dung hộp"/);
    const { out } = await save(src, (h) => h.replace("Chủ ", "Chủ sửa "));
    const xml = await docXml(out);
    expect(xml).toContain("Chủ sửa ");
    expect(xml).toContain("<w:txbxContent><w:p><w:r><w:t>Nội dung hộp</w:t>");
    expect((xml.match(/Nội dung hộp/g) ?? []).length).toBe(1);
  });

  it("khối mã (style Code, mammoth gộp thành một <pre>): không sửa giữ nguyên; sửa một dòng vẫn giữ style Code", async () => {
    const code = (t: string) => P(t, '<w:pStyle w:val="Code"/><w:spacing w:after="0"/>');
    const src = await mkDocx(P("Trước") + code("dòng 1") + code("dòng 2") + code("dòng 3") + P("Sau") + SECT());
    const same = await docXml((await save(src)).out);
    expect(same).toContain(code("dòng 1") + code("dòng 2") + code("dòng 3"));
    const { out } = await save(src, (h) => h.replace("dòng 3", "dòng 3X"));
    const xml = await docXml(out);
    expect(texts(xml)).toEqual(["Trước", "dòng 1", "dòng 2", "dòng 3X", "Sau"]);
    expect((xml.match(/<w:pStyle w:val="Code"\/><w:spacing w:after="0"\/>/g) ?? []).length).toBe(3);
  });
});
