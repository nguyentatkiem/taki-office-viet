import { execFileSync } from "node:child_process";
import { mkdtempSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { acceptAllChanges, compareDocx, compareHtml, exportDocx, fileNameFor, importDocx, inspectDocx, mergeDocx, uniqueName } from "../src/index";

const docXml = async (b: Uint8Array) => (await JSZip.loadAsync(b)).file("word/document.xml")!.async("string");
const hasSoffice = (() => {
  try {
    execFileSync("soffice", ["--version"], { stdio: "ignore" });
    return true;
  } catch {
    return false;
  }
})();
export function libreText(bytes: Uint8Array, name = "x.docx"): string {
  const dir = mkdtempSync(path.join(os.tmpdir(), "w2-"));
  writeFileSync(path.join(dir, name), bytes);
  execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${dir}/lo`, "--convert-to", "txt:Text (encoded):UTF8", "--outdir", dir, path.join(dir, name)], { stdio: "ignore", timeout: 120000 });
  const f = readdirSync(dir).find((n) => n.endsWith(".txt"));
  return f ? readFileSync(path.join(dir, f), "utf8") : "";
}
const tocHtml = (title: string) => {
  const entries = JSON.stringify([{ level: 1, text: title }]).replace(/"/g, "&quot;");
  return `<div data-toc="true" data-entries="${entries}"></div><h1>${title.replace(/&/g, "&amp;")}</h1><p>Thân bài ${title.replace(/&/g, "&amp;")}</p>`;
};

describe("bug 2 · xuất song song không lẫn trạng thái", () => {
  it("10 lần xuất đồng thời với mục lục/nhận xét khác nhau cho kết quả độc lập", async () => {
    const jobs = Array.from({ length: 10 }, (_, i) => {
      if (i % 2 === 0) return exportDocx(tocHtml(`Chương ${i}`));
      const html = `<p><span data-comment-ids="c${i}">Đoạn ${i}</span></p>`;
      return exportDocx(html, { comments: [{ id: `c${i}`, author: `Tác giả ${i}`, initials: "T", date: "2026-01-01T00:00:00Z", text: `Nhận xét ${i}`, done: i % 3 === 0 }] });
    });
    const outs = await Promise.all(jobs);
    for (let i = 0; i < 10; i++) {
      const zip = await JSZip.loadAsync(outs[i]);
      const x = await zip.file("word/document.xml")!.async("string");
      expect(x).not.toMatch(/TOC/);
      if (i % 2 === 0) {
        expect((x.match(/fldCharType="begin"/g) ?? []).length).toBe(1);
        expect(x).toContain(`Chương ${i}`);
      } else {
        const cx = await zip.file("word/comments.xml")!.async("string");
        expect(cx).toContain(`Nhận xét ${i}`);
        expect(cx).toContain(`Tác giả ${i}`);
        expect(x).toContain(`Đoạn ${i}`);
        expect(x).toMatch(/commentRangeStart/);
      }
    }
  });
});

describe("bug 3 · ký tự $ trong tiêu đề mục lục", () => {
  it("$' $& $` không làm hỏng document.xml", async () => {
    const b = await exportDocx(tocHtml("Giá $' USD và $& x $` y"));
    const x = await docXml(b);
    expect((x.match(/<w:body>/g) ?? []).length).toBe(1);
    expect((x.match(/<\/w:body>/g) ?? []).length).toBe(1);
    expect(x).toContain("Giá $&apos; USD và $&amp; x $` y".replace("&apos;", "'"));
    if (hasSoffice) expect(libreText(b)).toContain("Thân bài Giá $' USD");
  });
});

const PNG = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";
const OPT = { author: "Kiểm thử", date: "2026-01-02T00:00:00Z" };

describe("bug 8 · so sánh ở mức nội dòng", () => {
  it("giữ đậm, ảnh, liên kết ở phần không đổi", () => {
    const r = compareHtml(
      `<p><strong>Đậm</strong> chữ cũ <img src="${PNG}"> <a href="https://vd.vn">liên kết</a></p>`,
      `<p><strong>Đậm</strong> chữ mới <img src="${PNG}"> <a href="https://vd.vn">liên kết</a></p>`,
      OPT,
    );
    expect(r.html).toContain("<strong>Đậm</strong>");
    expect(r.html).toContain(`<img src="${PNG}">`);
    expect(r.html).toContain('<a href="https://vd.vn">liên kết</a>');
    expect(r.html).toMatch(/<del[^>]*>cũ<\/del><ins[^>]*>mới<\/ins>/);
    expect(r.stats).toMatchObject({ modified: 1 });
  });
  it("chữ bị xóa giữ định dạng cũ; ảnh bị xóa mang data-tracked-del", () => {
    const r = compareHtml(`<p>Một <em>hai</em> <img src="${PNG}"> ba</p>`, `<p>Một ba</p>`, OPT);
    expect(r.html).toMatch(/<em><del[^>]*>hai<\/del><\/em>/);
    expect(r.html).toMatch(/<img data-tracked-del="Kiểm thử"[^>]*src=/);
  });
  it("bảng: chỉ ô đổi bị đánh dấu", () => {
    const r = compareHtml(
      "<table><tbody><tr><td><p>a</p></td><td><p>b</p></td></tr></tbody></table>",
      "<table><tbody><tr><td><p>a</p></td><td><p>c</p></td></tr></tbody></table>",
      OPT,
    );
    expect(r.html).toMatch(/^<table><tbody><tr><td><p>a<\/p><\/td><td><p><del[^>]*>b<\/del><ins[^>]*>c<\/ins><\/p><\/td><\/tr><\/tbody><\/table>$/);
    expect(r.stats).toEqual({ inserted: 0, deleted: 0, modified: 1, unchanged: 1 });
  });
  it("danh sách: chỉ mục đổi bị đánh dấu, thêm mục là chèn", () => {
    const r = compareHtml("<ul><li><p>1</p></li><li><p>2</p></li><li><p>3</p></li></ul>", "<ul><li><p>1</p></li><li><p>2x</p></li><li><p>3</p></li><li><p>4</p></li></ul>", OPT);
    expect((r.html.match(/<ul>/g) ?? []).length).toBe(1);
    expect(r.html).toContain("<li><p>1</p></li>");
    expect(r.html).toContain("<li><p>3</p></li>");
    expect(r.html).toMatch(/<li><p><del[^>]*>2<\/del><ins[^>]*>2x<\/ins><\/p><\/li>/);
    expect(r.html).toMatch(/<li><p><ins[^>]*>4<\/ins><\/p><\/li>/);
  });
  it("compareDocx giữ đậm/ảnh, ảnh bị xóa xuất thành w:del quanh run ảnh; LibreOffice mở được", async () => {
    const a = await exportDocx(`<p><strong>Đậm</strong> chữ cũ <img src="${PNG}" width="20" height="20"></p><table><tbody><tr><td><p>a</p></td><td><p>b</p></td></tr></tbody></table>`);
    const b = await exportDocx(`<p><strong>Đậm</strong> chữ mới</p><table><tbody><tr><td><p>a</p></td><td><p>c</p></td></tr></tbody></table>`);
    const r = await compareDocx(a, b, { author: "Kiểm thử" });
    const x = await docXml(r.docx);
    expect(x).toMatch(/<w:b\/>[\s\S]*?Đậm/);
    expect(x).toMatch(/<w:del\b[^>]*w:author="Kiểm thử"[^>]*>(?:(?!<\/w:del>)[\s\S])*<w:drawing>/);
    expect(x).not.toContain("takiTrkImg");
    expect((x.match(/<w:tbl>/g) ?? []).length).toBe(1);
    if (hasSoffice) {
      const t = libreText(r.docx, "cmp.docx");
      expect(t).toContain("Đậm");
      expect(t).toContain("mới");
    }
  }, 120000);
});

describe("trộn thư", () => {
  it("tên tệp an toàn và hậu tố không chồng", () => {
    expect(fileNameFor("{Tên}", { Tên: "CON" }, 0)).toBe("_CON");
    expect(fileNameFor("{Tên}", { Tên: "x. " }, 0)).toBe("x");
    expect(fileNameFor("{Tên}", { Tên: "a/b:c" }, 0)).toBe("a-b-c");
    expect(fileNameFor("{Tên}", { Tên: "" }, 4)).toBe("Ban-ghi-5");
    const used = new Set<string>();
    expect(["An", "An", "An-2", "An", "an"].map((n) => uniqueName(n, used))).toEqual(["An", "An-2", "An-2-2", "An-3", "an-4"]);
  });
  it("zip nhiều tệp: không trùng tên, không tên dành riêng", async () => {
    const r = await mergeDocx('<p>Chào <span data-merge="Tên">«Tên»</span></p>', [{ Tên: "An" }, { Tên: "An" }, { Tên: "An" }, { Tên: "CON" }, { Tên: "x.." }], { mode: "multiple", fileNamePattern: "{Tên}" });
    const names = Object.keys((await JSZip.loadAsync(r.bytes)).files).sort();
    expect(names).toEqual(["An-2.docx", "An-3.docx", "An.docx", "_CON.docx", "x.docx"]);
  });
  it("mẫu có thay đổi theo dõi: chấp nhận hết trước khi trộn", async () => {
    const tpl = `<p>Kính gửi <del data-author="A" data-date="2026-01-01">ông</del><ins data-author="A" data-date="2026-01-01">bà</ins> <span data-merge="Tên">«Tên»</span> <img data-tracked-del="A" src="${PNG}"></p>`;
    const acc = acceptAllChanges(tpl);
    expect(acc.count).toBe(3);
    expect(acc.html).not.toMatch(/<(ins|del)\b|<img/);
    expect(acc.html).toContain("Kính gửi bà");
    const r = await mergeDocx(tpl, [{ Tên: "Lan" }, { Tên: "Huệ" }]);
    expect(r.acceptedChanges).toBe(3);
    const x = await docXml(r.bytes);
    expect(x).not.toMatch(/<w:(ins|del)\b/);
    expect(x).not.toContain("<w:drawing>");
    expect(x).toContain("Lan");
  });
});

describe("cảnh báo khi mở tệp có lịch sử định dạng", () => {
  it("rPrChange/pPrChange → formatChanges; dấu đoạn ins/del → trackChanges", async () => {
    const base = await exportDocx("<p>Một</p><p>Hai</p>");
    const zip = await JSZip.loadAsync(base);
    let x = await zip.file("word/document.xml")!.async("string");
    expect((await inspectDocx(base)).warnings).not.toContain("formatChanges");
    x = x.replace(/<w:r>(\s*<w:t)/, '<w:r><w:rPr><w:b/><w:rPrChange w:id="91" w:author="A" w:date="2026-01-01T00:00:00Z"><w:rPr/></w:rPrChange></w:rPr>$1');
    x = x.replace(/<w:p>/, '<w:p><w:pPr><w:rPr><w:ins w:id="92" w:author="A" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr>');
    zip.file("word/document.xml", x);
    const bytes = await zip.generateAsync({ type: "uint8array" });
    const r = await importDocx(bytes);
    expect(r.warnings).toContain("formatChanges");
    expect(r.warnings).toContain("trackChanges");
    expect(r.html).toContain("Một");
  });
});
