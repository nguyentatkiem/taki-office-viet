import { execFileSync } from "node:child_process";
import { existsSync, mkdtempSync, readdirSync, rmSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import JSZip from "jszip";
import { afterAll, describe, expect, it } from "vitest";
import { exportDocx, importDocx, mergeRPr, modelSource, snapshotBlocks, type ImportResult } from "../src/index";
import { XMLValidator } from "fast-xml-parser";
import { PNG_B64, richDocx } from "./rich-fixture";

/** Mọi phần XML của gói phải hợp lệ (well-formed, tiền tố đã khai báo được LibreOffice kiểm ở test riêng). */
async function expectWellFormed(bytes: Uint8Array) {
  const zip = await JSZip.loadAsync(bytes);
  for (const name of Object.keys(zip.files).filter((n) => /\.(xml|rels)$/.test(n))) {
    const xml = await zip.file(name)!.async("string");
    const v = XMLValidator.validate(xml);
    expect(v === true ? true : `${name}: ${JSON.stringify(v)}`).toBe(true);
  }
}

const tmp = mkdtempSync(path.join(os.tmpdir(), "docx-fid-"));
afterAll(() => rmSync(tmp, { recursive: true, force: true }));
const hasSoffice = (() => {
  try {
    execFileSync("soffice", ["--version"], { stdio: "ignore" });
    return true;
  } catch {
    return false;
  }
})();

function libre(bytes: Uint8Array, name: string, to: string): string {
  const dir = mkdtempSync(path.join(tmp, "lo-"));
  const src = path.join(dir, name);
  writeFileSync(src, bytes);
  const od = path.join(dir, "out");
  let log = "";
  // Hồ sơ LibreOffice mới đôi khi chỉ khởi tạo rồi thoát ở lần chạy đầu: thử lại một lần.
  for (let attempt = 0; attempt < 2 && !(existsSync(od) && readdirSync(od).length); attempt++) {
    try {
      log = execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${dir}/profile`, "--convert-to", to, "--outdir", od, src], { timeout: 120000, stdio: ["ignore", "pipe", "pipe"] }).toString();
    } catch (e) {
      log = String((e as { stderr?: Buffer }).stderr ?? e);
    }
  }
  const out = existsSync(od) ? readdirSync(od)[0] : undefined;
  if (!out) throw new Error(`LibreOffice không tạo tệp ${name} → ${to}: ${log}`);
  return path.join(od, out);
}

async function part(bytes: Uint8Array, name: string): Promise<string> {
  return (await (await JSZip.loadAsync(bytes)).file(name)?.async("string")) ?? "";
}

/** Mô phỏng vòng mở → (sửa) → lưu của trình soạn. */
async function roundTrip(bytes: Uint8Array, edit: (html: string, r: ImportResult) => string = (h) => h): Promise<{ out: Uint8Array; r: ImportResult }> {
  const r = await importDocx(bytes, { fidelity: true });
  const snapshot = snapshotBlocks(r.html);
  const html = edit(r.html, r);
  const out = await exportDocx(html, { source: r.source, snapshot, comments: r.comments, pageSize: r.page?.pageSize ?? "A4", landscape: r.page?.landscape, margins: r.page?.margins });
  await expectWellFormed(out);
  return { out, r };
}

function blocksOf(docXml: string) {
  const m = modelSource(docXml)!;
  return { blocks: m.blocks.map((b) => b.xml), sectPr: m.sectPr };
}

describe("lưu đè DOCX giữ định dạng gốc", () => {
  it("mở rồi lưu không sửa: mọi khối, sectPr và phần khác của gói giữ nguyên", async () => {
    const src = await richDocx();
    const { out, r } = await roundTrip(src);
    expect(r.source).toBeTruthy();
    expect(r.warnings).not.toContain("headerFooter");
    expect(r.warnings).not.toContain("sections");
    const a = blocksOf(await part(src, "word/document.xml"));
    const b = blocksOf(await part(out, "word/document.xml"));
    expect(b.blocks).toEqual(a.blocks);
    expect(b.sectPr).toBe(a.sectPr);
    for (const p of ["word/styles.xml", "word/numbering.xml", "word/footnotes.xml", "word/settings.xml"]) expect(await part(out, p)).toBe(await part(src, p));
    const srcZip = await JSZip.loadAsync(src);
    const outZip = await JSZip.loadAsync(out);
    for (const name of Object.keys(srcZip.files).filter((n) => /header|footer|media|theme/.test(n) && !n.endsWith("/"))) expect(outZip.file(name), name).toBeTruthy();
  });

  it("sửa một chữ: đoạn đó giữ pPr và rPr gốc (phông, cỡ, màu); các đoạn khác y nguyên", async () => {
    const src = await richDocx();
    const { out } = await roundTrip(src, (h) => h.replace("TNHH Ví Dụ", "Cổ phần Ví Dụ"));
    const a = blocksOf(await part(src, "word/document.xml")).blocks;
    const b = blocksOf(await part(out, "word/document.xml")).blocks;
    expect(b.length).toBe(a.length);
    const changed = a.findIndex((x) => x.includes("TNHH Ví Dụ"));
    a.forEach((x, i) => {
      if (i !== changed) expect(b[i]).toBe(x);
    });
    const p = b[changed];
    expect(p).toContain("Cổ phần Ví Dụ");
    // pPr gốc (style ThanVanBan) và rsid giữ.
    expect(p).toContain('<w:pStyle w:val="ThanVanBan"/>');
    expect(p).toMatch(/w:rsidR="00A1B2C/);
    // Run "Công ty " giữ đậm + đỏ; run sửa giữ nghiêng + xanh + Times 13.
    expect(p).toMatch(/<w:rPr>(?:(?!<\/w:rPr>).)*<w:b\/>(?:(?!<\/w:rPr>).)*<w:color w:val="C00000"\/>(?:(?!<\/w:rPr>).)*<\/w:rPr><w:t xml:space="preserve">Công ty <\/w:t>/s);
    expect(p).toMatch(/<w:rFonts w:ascii="Times New Roman"[^>]*\/>(?:(?!<\/w:rPr>).)*<w:i\/>(?:(?!<\/w:rPr>).)*<w:color w:val="1F4E9C"\/>(?:(?!<\/w:rPr>).)*<w:sz w:val="26"\/>(?:(?!<\/w:rPr>).)*<\/w:rPr><w:t xml:space="preserve">Cổ phần Ví Dụ<\/w:t>/s);
    // Tham chiếu chú thích cuối trang vẫn còn.
    expect(p).toMatch(/<w:footnoteReference w:id="1"\/>/);
  });

  it("tách đoạn: đoạn mới thừa hưởng pPr; xóa đoạn mang ngắt section vẫn giữ section", async () => {
    const src = await richDocx();
    const srcXml = await part(src, "word/document.xml");
    const { out } = await roundTrip(src, (h) =>
      h
        .replace(/(<p[^>]*data-tk-id="([^"]+)"[^>]*>)Đoạn giãn dòng kép, ([^<]*)<\/p>/, (_m, open: string) => `${open}Đoạn giãn dòng kép,</p>${open}phông Times New Roman 13 pt.</p>`)
        .replace(/<p[^>]*>Kết thúc phần một \(section dọc\)\.<\/p>/, ""),
    );
    const xml = await part(out, "word/document.xml");
    const paras = [...xml.matchAll(/<w:p\b[^>]*>(?:(?!<\/w:p>)[\s\S])*?<\/w:p>/g)].map((m) => m[0]);
    const second = paras.find((p) => p.includes("phông Times New Roman 13 pt."))!;
    expect(second).toContain('<w:spacing w:line="480"/>');
    expect(second).toContain('<w:pStyle w:val="ThanVanBan"/>');
    expect(second).toContain("<w:highlight w:val=\"yellow\"/>");
    expect(second).not.toMatch(/w14:paraId/);
    // Hai section vẫn còn (một sectPr trong đoạn + sectPr cuối thân).
    expect((xml.match(/<w:sectPr\b/g) ?? []).length).toBe((srcXml.match(/<w:sectPr\b/g) ?? []).length);
    expect(xml).not.toContain("Kết thúc phần một");
  });

  it("thêm mục danh sách và đoạn mới có ảnh: đánh số và ảnh được ghép vào gói gốc", async () => {
    const src = await richDocx();
    const img = `data:image/png;base64,${PNG_B64}`;
    const { out } = await roundTrip(src, (h) => h.replace(/<p[^>]*>Phụ lục khổ ngang\.<\/p>/, (m) => `${m}<ol><li><p>Mục mới một</p></li><li><p>Mục mới hai</p></li></ol><p>Ảnh mới <img src="${img}" alt="Ảnh mới"></p>`));
    const xml = await part(out, "word/document.xml");
    const num = await part(out, "word/numbering.xml");
    const nid = /Mục mới một/.test(xml) ? /<w:numId w:val="(\d+)"\/>(?:(?!<\/w:p>)[\s\S])*Mục mới một/.exec(xml)?.[1] : undefined;
    expect(nid).toBeTruthy();
    expect(num).toContain(`<w:num w:numId="${nid}"`);
    const rels = await part(out, "word/_rels/document.xml.rels");
    // Ảnh mới trùng nội dung logo có sẵn → dùng lại quan hệ ảnh gốc (không nhúng bản sao).
    const rid = /Ảnh mới[\s\S]*?<a:blip r:embed="([^"]+)"/.exec(xml)?.[1];
    expect(rid).toBeTruthy();
    expect(rels).toContain(`Id="${rid}"`);
    const zip = await JSZip.loadAsync(out);
    const target = new RegExp(`Id="${rid}"[^>]*Target="([^"]+)"`).exec(rels)?.[1] ?? new RegExp(`Target="([^"]+)"[^>]*Id="${rid}"`).exec(rels)?.[1];
    expect(zip.file(`word/${target}`)).toBeTruthy();
    // docPr id không trùng.
    const ids = [...xml.matchAll(/<wp:docPr\b[^>]*\bid="(\d+)"/g)].map((m) => m[1]);
    expect(new Set(ids).size).toBe(ids.length);
  });

  it("sửa bảng (cùng số hàng/ô) giữ tô nền ô gốc; đổi cấu trúc giữ thuộc tính bảng", async () => {
    const src = await richDocx();
    const { out } = await roundTrip(src, (h) => h.replace("1.250.000.000 ₫", "1.300.000.000 ₫"));
    const xml = await part(out, "word/document.xml");
    const tbl = /<w:tbl>[\s\S]*?<\/w:tbl>/.exec(xml)![0];
    expect(tbl).toContain("1.300.000.000 ₫");
    expect(tbl).toContain('w:fill="D9E2F3"');
    const { out: out2 } = await roundTrip(src, (h) => h.replace(/(<tr>(?:(?!<\/tr>)[\s\S])*?Doanh thu[\s\S]*?<\/tr>)/, "$1<tr><td><p>Lợi nhuận</p></td><td><p>90.000.000 ₫</p></td></tr>"));
    const xml2 = await part(out2, "word/document.xml");
    const tbl2 = /<w:tbl>[\s\S]*?<\/w:tbl>/.exec(xml2)![0];
    expect(tbl2).toContain("Lợi nhuận");
    const srcTblPr = /<w:tblPr>[\s\S]*?<\/w:tblPr>/.exec(await part(src, "word/document.xml"))![0];
    expect(tbl2).toContain(srcTblPr);
  });

  it("đổi lề/khổ trong trình soạn: chỉ pgSz/pgMar của section cuối đổi, header/footer giữ", async () => {
    const src = await richDocx();
    const r = await importDocx(src, { fidelity: true });
    const out = await exportDocx(r.html, { source: r.source, snapshot: snapshotBlocks(r.html), pageSize: "A4", landscape: false, margins: { top: 1440, right: 1440, bottom: 1440, left: 1440 } });
    const xml = await part(out, "word/document.xml");
    const last = /<w:sectPr\b(?:(?!<w:sectPr\b)[\s\S])*<\/w:sectPr>\s*<\/w:body>/.exec(xml)![0];
    expect(last).toMatch(/<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/);
    expect(last).not.toContain('w:orient="landscape"');
    // Section đầu (sectPr trong đoạn) giữ nguyên header/footer và khổ dọc.
    const first = /<w:pPr>(?:(?!<\/w:pPr>)[\s\S])*?(<w:sectPr\b[\s\S]*?<\/w:sectPr>)/.exec(xml)![1];
    expect(first).toBe(/<w:pPr>(?:(?!<\/w:pPr>)[\s\S])*?(<w:sectPr\b[\s\S]*?<\/w:sectPr>)/.exec(await part(src, "word/document.xml"))![1]);
    expect(first).toMatch(/<w:footerReference\b/);
  });

  it("căn lề gốc hiện trong HTML; đổi sang trái được ghi, không đổi thì giữ w:jc gốc", async () => {
    const src = await richDocx();
    const r = await importDocx(src, { fidelity: true });
    // Đoạn style ThanVanBan căn đều nằm ở style (không trực tiếp) → không thêm; đoạn header căn phải không thuộc thân.
    expect(r.html).not.toMatch(/Công ty[^<]*<\/strong>[^]*text-align/);
    const xmlSrc = await part(src, "word/document.xml");
    const withJc = xmlSrc.replace(/(<w:p\b[^>]*>)(<w:pPr>)(<w:pStyle w:val="ThanVanBan"\/>)/, '$1$2$3<w:jc w:val="center"/>');
    const zip = await JSZip.loadAsync(src);
    zip.file("word/document.xml", withJc);
    const src2 = await zip.generateAsync({ type: "uint8array" });
    const r2 = await importDocx(src2, { fidelity: true });
    expect(r2.html).toMatch(/style="text-align: center"[^>]*>|text-align: center/);
    const snap = snapshotBlocks(r2.html);
    const left = r2.html.replace("text-align: center", "text-align: left");
    const out = await exportDocx(left, { source: r2.source, snapshot: snap, pageSize: r2.page?.pageSize, landscape: r2.page?.landscape, margins: r2.page?.margins });
    expect(await part(out, "word/document.xml")).toMatch(/<w:jc w:val="left"\/>(?:(?!<\/w:p>)[\s\S])*Công ty/);
  });

  it("mergeRPr: đậm/nghiêng theo trình soạn, phông/cỡ/màu giữ của gốc, tắt tường minh không mất", () => {
    const orig = '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:b w:val="0"/><w:color w:val="C00000"/><w:sz w:val="26"/><w:u w:val="double"/></w:rPr>';
    expect(mergeRPr(orig, "<w:rPr><w:i/><w:u w:val=\"single\"/></w:rPr>")).toBe('<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:b w:val="0"/><w:i/><w:color w:val="C00000"/><w:sz w:val="26"/><w:u w:val="double"/></w:rPr>');
    // Bỏ gạch chân trong trình soạn → mất u; người dùng chọn màu khác → màu mới.
    expect(mergeRPr(orig, '<w:rPr><w:color w:val="00FF00"/></w:rPr>')).toBe('<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:b w:val="0"/><w:color w:val="00FF00"/><w:sz w:val="26"/></w:rPr>');
  });

  it("dán khối từ lần mở khác (khác tiền tố) bị coi là nội dung mới", async () => {
    const src = await richDocx();
    const other = await importDocx(src, { fidelity: true });
    const pasted = /<p[^>]*>Dòng cuối phụ lục\.<\/p>/.exec(other.html)![0];
    const { out } = await roundTrip(src, (h) => h + pasted);
    const xml = await part(out, "word/document.xml");
    expect((xml.match(/Dòng cuối phụ lục\./g) ?? []).length).toBe(2);
  });

  it("nhận xét và thay đổi theo dõi ở đoạn không sửa được giữ, số nhận xét khớp", async () => {
    const base = await exportDocx(
      `<p>Đoạn một <span data-comment-ids="c1">có nhận xét</span>.</p><p>Đoạn hai có <ins data-author="Lan" data-date="2026-01-01T00:00:00Z">chữ chèn</ins>.</p><p>Đoạn ba sẽ sửa.</p>`,
      { comments: [{ id: "c1", author: "Lan Nguyễn", initials: "LN", date: "2026-01-15T10:24:00Z", text: "Kiểm tra lại số liệu." }] },
    );
    const { out, r } = await roundTrip(base, (h) => h.replace("Đoạn ba sẽ sửa.", "Đoạn ba đã sửa."));
    expect(r.comments.length).toBe(1);
    const xml = await part(out, "word/document.xml");
    const cid = /<w:commentRangeStart w:id="(\d+)"/.exec(xml)?.[1];
    expect(cid).toBeTruthy();
    expect(await part(out, "word/comments.xml")).toContain(`w:id="${cid}"`);
    expect(xml).toMatch(/<w:ins\b[^>]*w:author="Lan"/);
    expect(xml).toContain("Đoạn ba đã sửa.");
    if (hasSoffice) {
      const odt = libre(out, "nx.docx", "odt");
      const content = await part(new Uint8Array((await import("node:fs")).readFileSync(odt)), "content.xml");
      expect(content).toContain("office:annotation");
      expect(content).toContain("text:tracked-changes");
    }
  }, 120000);

  it.skipIf(!hasSoffice)("LibreOffice mở bản đã sửa: chữ đúng, phông Times New Roman, số trang trong footer", async () => {
    const src = await richDocx();
    const { out } = await roundTrip(src, (h) => h.replace("TNHH Ví Dụ", "Cổ phần Ví Dụ"));
    const pdf = libre(out, "sua.docx", "pdf");
    const text = execFileSync("pdftotext", ["-layout", pdf, "-"]).toString();
    expect(text).toContain("Cổ phần Ví Dụ");
    expect(text).toContain("CÔNG TY TNHH VÍ DỤ");
    expect(text).toMatch(/Trang 1\s*\/\s*\d/);
    expect(text).toContain("Phụ lục khổ ngang");
    const fonts = execFileSync("pdffonts", [pdf]).toString();
    expect(fonts).toMatch(/Times|Liberation\s*Serif|LiberationSerif/i);
    const pages = Number(/Pages:\s+(\d+)/.exec(execFileSync("pdfinfo", [pdf]).toString())?.[1]);
    expect(pages).toBeGreaterThanOrEqual(2);
  }, 120000);

  it.skipIf(!hasSoffice)("tệp do LibreOffice lưu: mở/lưu không sửa giữ nguyên khối", async () => {
    const lo = libre(await richDocx(), "goc.docx", "docx:MS Word 2007 XML");
    const src = new Uint8Array((await import("node:fs")).readFileSync(lo));
    const { out } = await roundTrip(src);
    expect(blocksOf(await part(out, "word/document.xml")).blocks).toEqual(blocksOf(await part(src, "word/document.xml")).blocks);
    const { out: out2 } = await roundTrip(src, (h) => h.replace("Đào tạo nhân sự mới", "Đào tạo nhân sự mới năm 2027"));
    const text = execFileSync("pdftotext", [libre(out2, "lo2.docx", "pdf"), "-"]).toString();
    expect(text).toContain("Đào tạo nhân sự mới năm 2027");
  }, 120000);
});
