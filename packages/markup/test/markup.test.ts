import { describe, expect, it } from "vitest";
import { bodyOf, findExternalRefs, markdownOutline, previewDocument, renderMarkdown, sanitizeHtml, slugify, wordCount } from "../src/index";

describe("markdown", () => {
  const md = "# Báo cáo tuần\n\n## Doanh thu\n\n| A | B |\n|---|---|\n| 1 | 2 |\n\n- [x] Xong\n- [ ] Chưa\n\n```js\nlet a=1\n```\n\n## Doanh thu\n\n<script>alert(1)</script>";
  it("render GFM", () => {
    const h = renderMarkdown(md);
    expect(h).toContain('id="bao-cao-tuan"');
    expect(h).toContain("<table");
    expect(h).toContain('type="checkbox"');
    expect(h).toContain("language-js");
    expect(h).toContain('id="doanh-thu-1"');
    expect(h).not.toContain("<script>");
  });
  it("raw html được sanitize khi bật", () => {
    const h = renderMarkdown('<b onclick="x()">đậm</b><script>alert(1)</script>', { allowRawHtml: true });
    expect(h).toContain("<b>đậm</b>");
    expect(h).not.toContain("script");
  });
  it("outline", () => {
    const o = markdownOutline(md);
    expect(o.map((x) => [x.level, x.text, x.line, x.id])).toEqual([
      [1, "Báo cáo tuần", 0, "bao-cao-tuan"],
      [2, "Doanh thu", 2, "doanh-thu"],
      [2, "Doanh thu", 15, "doanh-thu-1"],
    ]);
  });
  it("slug và đếm từ", () => {
    expect(slugify("Đề nghị thanh toán!")).toBe("de-nghi-thanh-toan");
    expect(wordCount("Xin chào **thế giới** 2026")).toBe(5);
  });
});

describe("sanitize", () => {
  it("bỏ script, on*, javascript:, iframe, base, meta refresh", () => {
    const h = sanitizeHtml('<html><head><base href="http://x/"><meta http-equiv="refresh" content="0;url=http://x"></head><body><p onclick="a()">Chào</p><a href="javascript:alert(1)">x</a><iframe src="http://x"></iframe><script>bad()</script><img src="data:image/png;base64,AA" onerror="x"></body></html>');
    expect(h).not.toMatch(/script|onclick|onerror|javascript:|iframe|<base|refresh/i);
    expect(h).toContain("<p>Chào</p>");
    expect(h).toContain('src="data:image/png;base64,AA"');
  });
  it("tìm tài nguyên ngoài", () => {
    const refs = findExternalRefs('<link rel="stylesheet" href="style.css"><img src="https://cdn.x/a.png"><img src="data:image/png;base64,A"><a href="https://site">link</a><style>body{background:url(bg.jpg)}</style>');
    expect(refs.sort()).toEqual(["bg.jpg", "https://cdn.x/a.png", "style.css"]);
  });
  it("preview có CSP", () => {
    expect(previewDocument("<p>x</p>")).toContain("Content-Security-Policy");
    expect(previewDocument("<html><head><title>t</title></head><body>x</body></html>")).toMatch(/<head><meta http-equiv="Content-Security-Policy"/);
  });
  it("bodyOf", () => {
    expect(bodyOf("<html><body><p>a</p></body></html>")).toBe("<p>a</p>");
  });
});
