import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { docxToMarkdown, docxToText, exportDocx, htmlToMarkdown, importDocx, inspectDocx } from "../src/index";

// PNG 2×1 hợp lệ.
const PNG =
  "iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAIAAAB7QOjdAAAAEElEQVR4nGP4z8DAwMDAAAAGAQH/Gm6R5wAAAABJRU5ErkJggg==";

const SAMPLE = `
<p class="title">Báo giá Phương Nam</p>
<h1>Thông tin khách hàng</h1>
<p>Kính gửi <strong>Công ty Minh An</strong>, chúng tôi trân trọng <em>gửi</em> <u>báo giá</u> như sau.</p>
<p style="text-align: center"><span style="color: #ff0000; font-size: 16pt; font-family: Arial">Chữ đỏ căn giữa</span> <mark data-color="#ffff00">tô sáng</mark></p>
<h2>Danh mục</h2>
<ul><li><p>Mục một</p><ul><li><p>Mục con</p></li></ul></li><li><p>Mục hai</p></li></ul>
<ol><li><p>Bước một</p></li><li><p>Bước hai</p></li></ol>
<table><tbody>
<tr><th><p>STT</p></th><th><p>Hàng hóa</p></th><th><p>Thành tiền</p></th></tr>
<tr><td><p>1</p></td><td><p>Máy in Đà Nẵng</p></td><td><p>1.250.000 ₫</p></td></tr>
<tr><td colspan="2"><p>Tổng cộng</p></td><td><p>1.250.000 ₫</p></td></tr>
</tbody></table>
<p><img src="data:image/png;base64,${PNG}" alt="Logo công ty" width="40"></p>
<blockquote><p>Ghi chú trích dẫn</p></blockquote>
<pre><code>dòng 1
dòng 2</code></pre>
<p>Xem <a href="https://example.com/a">liên kết</a>.</p>
`;

describe("exportDocx", () => {
  it("tạo gói DOCX hợp lệ, khổ A4", async () => {
    const bytes = await exportDocx(SAMPLE, { title: "Báo giá" });
    expect(bytes[0]).toBe(0x50);
    const zip = await JSZip.loadAsync(bytes);
    const doc = await zip.file("word/document.xml")!.async("string");
    expect(doc).toContain('w:w="11906"');
    expect(doc).toContain('w:h="16838"');
    expect(doc).toContain("Máy in Đà Nẵng");
    expect(doc).toContain("w:gridSpan");
    expect(Object.keys(zip.files).some((n) => n.startsWith("word/media/"))).toBe(true);
    expect(zip.file("word/numbering.xml")).toBeTruthy();
  });

  it("khổ ngang và lề tùy chỉnh", async () => {
    const bytes = await exportDocx("<p>x</p>", { landscape: true, margins: { top: 567, right: 567, bottom: 567, left: 567 } });
    const doc = await (await JSZip.loadAsync(bytes)).file("word/document.xml")!.async("string");
    expect(doc).toMatch(/w:orient="landscape"/);
    expect(doc).toContain('w:left="567"');
    const info = await inspectDocx(bytes);
    expect(info.page?.landscape).toBe(true);
    expect(info.page?.margins?.left).toBe(567);
  });

  it("HTML rỗng vẫn ra tài liệu hợp lệ", async () => {
    const r = await importDocx(await exportDocx(""));
    expect(r.html).toBeDefined();
  });
});

describe("vòng lưu import → export → import", () => {
  it("giữ chữ Việt, đề mục, đậm, bảng, danh sách, ảnh", async () => {
    const first = await importDocx(await exportDocx(SAMPLE));
    const second = await importDocx(await exportDocx(first.html));
    for (const r of [first, second]) {
      const h = r.html;
      expect(h).toContain('<p class="title">Báo giá Phương Nam</p>');
      expect(h).toContain("<h1>Thông tin khách hàng</h1>");
      expect(h).toContain("<h2>Danh mục</h2>");
      expect(h).toContain("<strong>Công ty Minh An</strong>");
      expect(h).toContain("<em>gửi</em>");
      expect(h).toMatch(/<table>[\s\S]*Máy in Đà Nẵng[\s\S]*<\/table>/);
      expect(h).toMatch(/<thead><tr><th><p>STT<\/p><\/th>/);
      expect(h).toMatch(/<td><p>Máy in Đà Nẵng<\/p><\/td>/);
      expect(h).toMatch(/<ul><li>Mục một<ul><li>Mục con<\/li><\/ul><\/li><li>Mục hai<\/li><\/ul>/);
      expect(h).toMatch(/<ol><li>Bước một<\/li><li>Bước hai<\/li><\/ol>/);
      expect(h).toMatch(/<img [^>]*src="data:image\/png;base64,/);
      expect(h).toContain('alt="Logo công ty"');
      expect(h).toContain('<a href="https://example.com/a">liên kết</a>');
      expect(h).toMatch(/<pre>dòng 1\ndòng 2<\/pre>/);
      expect(r.warnings).toEqual([]);
    }
  });

  it("docxToText và docxToMarkdown", async () => {
    const bytes = await exportDocx(SAMPLE);
    expect(await docxToText(bytes)).toContain("Máy in Đà Nẵng");
    const md = await docxToMarkdown(bytes);
    expect(md).toContain("# Thông tin khách hàng");
    expect(md).toContain("**Công ty Minh An**");
    expect(md).toContain("| STT | Hàng hóa | Thành tiền |\n| --- | --- | --- |\n| 1 | Máy in Đà Nẵng | 1.250.000 ₫ |");
    expect(md).toContain("```\ndòng 1\ndòng 2\n```");
    expect(md).toContain("- Mục một\n  - Mục con");
    expect(md).toContain("1. Bước một\n2. Bước hai");
  });
});

describe("cảnh báo năng lực", () => {
  it("phát hiện header/footer, nhiều section; không cảnh báo nhận xét/track changes", async () => {
    const zip = await JSZip.loadAsync(await exportDocx("<p>a</p>"));
    let doc = await zip.file("word/document.xml")!.async("string");
    doc = doc.replace("<w:body>", '<w:body><w:p><w:pPr><w:sectPr/></w:pPr><w:ins w:id="1" w:author="A"><w:r><w:t>x</w:t></w:r></w:ins></w:p>');
    zip.file("word/document.xml", doc);
    zip.file("word/header1.xml", "<w:hdr/>");
    zip.file("word/comments.xml", "<w:comments><w:comment w:id=\"0\"/></w:comments>");
    const info = await inspectDocx(await zip.generateAsync({ type: "uint8array" }));
    expect(info.warnings).toEqual(expect.arrayContaining(["headerFooter", "sections"]));
    // Nhận xét và theo dõi thay đổi đã được hỗ trợ (DOC-07) — không còn cảnh báo.
    expect(info.warnings).not.toContain("trackChanges");
    expect(info.warnings).not.toContain("comments");
  });
});

describe("htmlToMarkdown", () => {
  it("chuyển cơ bản và thoát ký tự", () => {
    expect(htmlToMarkdown("<h2>A</h2><p>x *y* <code>z</code></p>")).toBe("## A\n\nx \\*y\\* `z`\n");
    expect(htmlToMarkdown('<ul data-type="taskList"><li data-checked="true"><label><input type="checkbox"></label><div><p>Xong</p></div></li></ul>')).toBe("- [x] Xong\n");
  });
});

describe("hồi quy sau rà soát", () => {
  const PNG_1x1 = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";

  it("ký tự điều khiển không làm hỏng document.xml (item 7)", async () => {
    const bytes = await exportDocx("<p>Dán\u0007 từ Word\u0001 và PDF\u0008</p><p>Dòng 1\u000bDòng 2\u000cTrang mới</p>");
    const zip = await JSZip.loadAsync(bytes);
    const xml = await zip.file("word/document.xml")!.async("string");
    expect(/[\x00-\x08\x0B\x0C\x0E-\x1F]/.test(xml)).toBe(false);
    expect(xml).toContain('w:br w:type="page"');
    const { html } = await importDocx(bytes);
    expect(html).toContain("Dán từ Word và PDF");
    expect(html).toContain("Dòng 1");
    expect(html).toContain("Trang mới");
  });

  it("đoạn trống được giữ khi mở lại (item 8)", async () => {
    const bytes = await exportDocx("<p>Một</p><p></p><p></p><p>Hai</p>");
    const { html } = await importDocx(bytes);
    expect((html.match(/<p><\/p>/g) ?? []).length).toBe(2);
  });

  it("ảnh trong liên kết không bị mất (item 9)", async () => {
    const bytes = await exportDocx(`<p><a href="https://example.com"><img src="${PNG_1x1}" alt="logo"> Trang chủ</a></p>`);
    const xml = await (await JSZip.loadAsync(bytes)).file("word/document.xml")!.async("string");
    expect(xml).toContain("<w:hyperlink");
    expect(xml).toMatch(/<w:hyperlink[^]*<w:drawing>[^]*<\/w:hyperlink>/);
  });

  it("<ol start> được giữ (item 11)", async () => {
    const bytes = await exportDocx('<ol start="5"><li>Năm</li><li>Sáu</li></ol><ol><li>Một</li></ol>');
    const numbering = await (await JSZip.loadAsync(bytes)).file("word/numbering.xml")!.async("string");
    expect(numbering).toContain('w:start w:val="5"');
  });

  it("khối lồng trong phần tử nội dòng không bị mất", async () => {
    const bytes = await exportDocx('<span style="color:#ff0000"><p>Đoạn A</p><p>Đoạn B</p></span><a href="https://x.vn"><div>Khối trong liên kết</div></a>');
    const { html } = await importDocx(bytes);
    expect(html).toContain("Đoạn A");
    expect(html).toContain("Đoạn B");
    expect(html).toContain("Khối trong liên kết");
  });
});

describe("task list của markdown-it khi xuất DOCX", () => {
  it("giữ chữ nằm trong <label> và đánh dấu ☑/☐ (trước đây mất toàn bộ chữ)", async () => {
    const html =
      '<ul class="contains-task-list"><li class="task-list-item"><label><input class="task-list-item-checkbox" checked="" disabled="" type="checkbox"> Chốt số liệu – <em>Kế toán</em></label></li>' +
      '<li class="task-list-item"><label><input class="task-list-item-checkbox" disabled="" type="checkbox"> Lấy báo giá</label></li></ul>';
    const back = await importDocx(await exportDocx(html));
    expect(back.html).toContain("<li>☑ Chốt số liệu – <em>Kế toán</em></li>");
    expect(back.html).toContain("<li>☐ Lấy báo giá</li>");
  });
  it("task item của Tiptap (label chỉ có checkbox) không đổi", async () => {
    const back = await importDocx(await exportDocx('<ul data-type="taskList"><li data-type="taskItem" data-checked="true"><label><input type="checkbox"><span></span></label><div><p>Xong</p></div></li></ul>'));
    expect(back.html).toContain("☑ Xong");
  });
});
