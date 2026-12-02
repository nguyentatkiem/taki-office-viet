/** Trường / công thức trong đoạn không mất khi sửa chữ quanh nó (dữ liệu hư cấu). */
import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync, existsSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { exportDocx, importDocx, snapshotBlocks } from "../src/index";
import { findInlineObjects } from "../src/inlineobj";
import { docXml, mkDocx, P, SECT } from "./mini-docx";

const M = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';
const DATE = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> DATE \\@ "dd/MM/yyyy" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>02/12/2026</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>';
const MERGE = '<w:fldSimple w:instr=" MERGEFIELD Ten_khach "><w:r><w:t>«Ten_khach»</w:t></w:r></w:fldSimple>';
const EQ = "<m:oMath><m:r><m:t>a</m:t></m:r><m:r><m:t>+b=c</m:t></m:r></m:oMath>";
const HL = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> HYPERLINK "https://vidu.example" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>trang Ví Dụ</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>';
const run = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const PARA = `<w:p>${run("Hôm nay là ")}${DATE}${run(", kính gửi ")}${MERGE}${run(". Công thức ")}${EQ}${run(" xem ")}${HL}${run(".")}</w:p>`;

async function fixture(body: string) {
  const bytes = await mkDocx(body);
  const z = await JSZip.loadAsync(bytes);
  const d = (await z.file("word/document.xml")!.async("string")).replace("<w:document ", `<w:document ${M} `);
  z.file("word/document.xml", d);
  return z.generateAsync({ type: "uint8array" });
}

const save = async (html: string, r: Awaited<ReturnType<typeof importDocx>>) =>
  exportDocx(html, { source: r.source, snapshot: snapshotBlocks(r.html), pageSize: r.page?.pageSize, landscape: r.page?.landscape, margins: r.page?.margins });

describe("đối tượng nội tuyến (trường, công thức)", () => {
  it("quét đúng thứ tự: DATE, MERGEFIELD, công thức; HYPERLINK và trường nhiều đoạn không gộp", async () => {
    const xml = await docXml(await fixture(PARA + `<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> TOC </w:instrText></w:r></w:p>${P("x")}${SECT()}`));
    const objs = findInlineObjects(xml);
    expect(objs.map((o) => o.label)).toEqual(["02/12/2026", "«Ten_khach»", "a+b=c"]);
    expect(objs.map((o) => o.kind)).toEqual(["field", "field", "equation"]);
  });

  it("mở: mỗi đối tượng thành ô chỉ đọc data-tk-opaque op:<tiền tố>:<n>; HYPERLINK vẫn là liên kết", async () => {
    const r = await importDocx(await fixture(PARA + SECT()), { fidelity: true });
    const pre = r.source!.prefix;
    expect(r.html).toContain(`data-tk-opaque="op:${pre}:0"`);
    expect(r.html).toContain(`data-tk-opaque="op:${pre}:2" data-label="a+b=c"`);
    expect(r.html).toMatch(/<a href="https:\/\/vidu\.example\/?">trang Ví Dụ<\/a>/);
    expect(r.html).not.toContain("tkop-");
  });

  it("sửa chữ quanh trường/công thức: XML gốc của ba đối tượng được giữ nguyên, liên kết còn", async () => {
    const src = await fixture(PARA + P("Đoạn khác") + SECT());
    const r = await importDocx(src, { fidelity: true });
    const edited = r.html.replace("Hôm nay là", "Ngày lập văn bản là").replace("kính gửi", "trân trọng kính gửi");
    expect(edited).not.toBe(r.html);
    const xml = await docXml(await save(edited, r));
    for (const piece of [DATE, MERGE, EQ]) expect(xml).toContain(piece);
    expect(xml).toMatch(/<w:hyperlink\b[^>]*>(?:(?!<\/w:hyperlink>)[\s\S])*trang Ví Dụ/);
    expect(xml).toContain("Ngày lập văn bản là");
    expect(xml).toContain("trân trọng kính gửi");
    // Thứ tự: DATE trước MERGEFIELD trước công thức.
    const pos = [DATE, MERGE, EQ].map((x) => xml.indexOf(x));
    expect([...pos].sort((a, b) => a - b)).toEqual(pos);
    // Không còn ký tự giữ chỗ nội bộ.
    expect(xml).not.toMatch(/[]|op:\d/);
  });

  it("không sửa: đoạn chứa đối tượng giữ nguyên byte", async () => {
    const r = await importDocx(await fixture(PARA + SECT()), { fidelity: true });
    expect(await docXml(await save(r.html, r))).toContain(PARA);
  });

  it("xóa ô trường trong trình soạn: trường bị xóa, phần còn lại giữ", async () => {
    const r = await importDocx(await fixture(PARA + SECT()), { fidelity: true });
    const edited = r.html.replace(/<span data-tk-opaque="op:\w+:1"[^>]*>[^<]*<\/span>/, "");
    const xml = await docXml(await save(edited, r));
    expect(xml).not.toContain("MERGEFIELD");
    for (const piece of [DATE, EQ]) expect(xml).toContain(piece);
  });

  const soffice = ["/usr/bin/soffice", "/usr/bin/libreoffice"].find((p) => existsSync(p));
  it.skipIf(!soffice)("LibreOffice mở được tệp đã sửa và thấy kết quả trường + công thức", async () => {
    const r = await importDocx(await fixture(PARA + SECT()), { fidelity: true });
    const out = await save(r.html.replace("Hôm nay là", "Ngày lập là"), r);
    const dir = mkdtempSync(path.join(os.tmpdir(), "taki-io-"));
    writeFileSync(path.join(dir, "a.docx"), out);
    execFileSync(soffice!, ["--headless", `-env:UserInstallation=file://${dir}/p`, "--convert-to", "txt:Text (encoded):UTF8", "--outdir", dir, path.join(dir, "a.docx")], { timeout: 120000, stdio: "ignore" });
    const txt = readFileSync(path.join(dir, "a.txt"), "utf8");
    expect(txt).toContain("Ngày lập là");
    expect(txt).toContain("trang Ví Dụ");
    expect(txt).toMatch(/«Ten_khach»|Ten_khach/);
  }, 180000);
});
