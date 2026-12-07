import { describe, expect, it } from "vitest";
import { bundleHtml, checkLinks, hasMath, listAssets, mermaidBlocks, previewDocument, renderMarkdown, renderMath, replaceMermaidBlocks } from "../src/index";

describe("công thức toán (MD-04)", () => {
  it("$…$ nội dòng và $$…$$ khối", () => {
    const html = renderMarkdown("Diện tích $S = \\pi r^2$ của hình tròn.\n\n$$\n\\frac{a}{b} + \\sqrt{x}\n$$\n");
    expect(html).toContain('class="math math-inline"');
    expect(html).toContain('class="math math-display"');
    expect(html).toContain("katex");
    expect(html).not.toContain("$S");
  });
  it("không nhầm tiền tệ là công thức", () => {
    const html = renderMarkdown("Giá $5 và $10 mỗi cái.");
    expect(html).not.toContain("katex");
    expect(hasMath("Giá $5 và $10")).toBe(false);
    expect(hasMath("Công thức $x^2$")).toBe(true);
  });
  it("```math và lỗi từng khối", () => {
    const html = renderMarkdown("```math\nE = mc^2\n```\n\n$$\\frac{1}{$$\n\nĐoạn sau vẫn hiển thị.");
    expect(html).toContain("math-display");
    expect(html).toContain('class="math-error"');
    expect(html).toContain("Đoạn sau vẫn hiển thị.");
  });
  it("KaTeX HTML sống sót qua bộ lọc preview", () => {
    const doc = previewDocument(renderMath("x^2", false), { isFragment: true });
    expect(doc).toContain("katex");
    expect(doc).toContain("vlist");
  });
});

describe("Mermaid (MD-04)", () => {
  const src = "# Sơ đồ\n\n```mermaid\ngraph TD\n  A[Bắt đầu] --> B{Kiểm tra}\n```\n\n```mermaid\nsai cú pháp\n```\n";
  it("tạo chỗ giữ và trích mã", () => {
    const html = renderMarkdown(src);
    expect(mermaidBlocks(html)).toEqual(["graph TD\n  A[Bắt đầu] --> B{Kiểm tra}\n", "sai cú pháp\n"]);
    expect(html).toContain('class="mermaid-src"');
  });
  it("thay từng khối: SVG hoặc lỗi riêng", () => {
    const html = renderMarkdown(src);
    const out = replaceMermaidBlocks(html, [{ svg: '<svg viewBox="0 0 10 10"><rect width="5" height="5"/></svg>' }, { error: "Parse error on line 1" }]);
    expect(out).toContain("<svg");
    expect(out).toContain("Lỗi sơ đồ Mermaid: Parse error on line 1");
    expect(out).not.toContain("mermaid-src");
  });
});

describe("liên kết và tài nguyên (HTML-04)", () => {
  const html = `<html><head><link rel="stylesheet" href="css/style.css"><style>body{background:url('img/bg.png')}</style></head><body>
  <a href="#gioi-thieu">ok</a><a href="#khong-co">hỏng</a><a href="https://taki.vn">ngoài</a><a href="mailto:a@b.vn">mail</a>
  <h2 id="gioi-thieu">Giới thiệu</h2><img src="logo.png"><img src="https://cdn.example.com/x.png"><img src="data:image/png;base64,AAAA"></body></html>`;
  it("kiểm tra neo, phân loại tài nguyên", () => {
    const links = checkLinks(html);
    const by = (u: string) => links.find((l) => l.url === u)!;
    expect(by("#gioi-thieu").status).toBe("ok");
    expect(by("#khong-co").status).toBe("missing");
    expect(by("https://taki.vn").status).toBe("unchecked");
    expect(by("https://cdn.example.com/x.png").status).toBe("blocked");
    expect(by("logo.png").status).toBe("unchecked");
    expect(listAssets(html).map((a) => a.url).sort()).toEqual(["css/style.css", "https://cdn.example.com/x.png", "img/bg.png", "logo.png"]);
  });
  it("đóng gói chỉ tài nguyên được chọn", () => {
    const r = bundleHtml(html, {
      "logo.png": "data:image/png;base64,iVBOR",
      "css/style.css": "data:text/css;base64," + btoa("h1{color:red}"),
      "img/bg.png": "data:image/png;base64,QUJD",
    });
    expect(r.html).toContain('src="data:image/png;base64,iVBOR"');
    expect(r.html).toContain("<style>h1{color:red}</style>");
    expect(r.html).toContain('url("data:image/png;base64,QUJD")');
    expect(r.inlined.sort()).toEqual(["css/style.css", "img/bg.png", "logo.png"]);
    expect(r.remaining).toEqual(["https://cdn.example.com/x.png"]);
  });
});

describe("DOCX: công thức và sơ đồ thành mã nguồn", () => {
  it("plainMath", () => {
    const html = renderMarkdown("Có $x^2$ và\n\n$$a+b$$\n\n```mermaid\ngraph TD\n```\n", { plainMath: true });
    expect(html).toContain("<code>x^2</code>");
    expect(html).toContain("<p><code>a+b</code></p>");
    expect(html).not.toContain("katex");
    expect(html).not.toContain("mermaid-block");
  });
  it("docxMath: công thức thành ô phương trình Word (new:eq) mang LaTeX, Mermaid giữ mã nguồn", () => {
    const html = renderMarkdown('Có $a<b$ và\n\n$$\n\\frac{1}{2}\n$$\n\n```mermaid\ngraph TD\n```\n', { docxMath: true });
    expect(html).toContain('<span data-tk-opaque="new:eq:md" data-tk-src="a&lt;b" data-label="a&lt;b"></span>');
    expect(html).toContain('<p><span data-tk-opaque="new:eq:md" data-tk-src="\\frac{1}{2}"');
    expect(html).not.toContain("katex");
    expect(html).not.toContain("mermaid-block");
    expect(html).toContain("<code>graph TD");
  });
});
