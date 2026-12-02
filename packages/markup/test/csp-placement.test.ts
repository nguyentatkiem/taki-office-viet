import { describe, expect, it } from "vitest";
import { previewDocument, sanitizeHtml } from "../src/index";

/** CSP chỉ có hiệu lực khi thẻ meta nằm trong <head>. */
function cspInHead(doc: string): boolean {
  const head = /<head(\s[^>]*)?>([\s\S]*?)<\/head>/i.exec(doc);
  const metaIdx = doc.search(/<meta[^>]+Content-Security-Policy/i);
  return !!head && metaIdx >= 0 && metaIdx > (head.index ?? 0) && metaIdx < (head.index ?? 0) + head[0].length;
}

describe("vị trí CSP trong tài liệu xem trước", () => {
  const cases = {
    fragment: "<h1>Tiêu đề</h1><p>Đoạn</p>",
    full: '<!doctype html><html lang="vi"><head><meta charset="utf-8"><title>T</title></head><body><header>đầu</header><p>a</p></body></html>',
    noHead: "<!doctype html><html><body><p>a</p></body></html>",
    headerOnly: "<header><h1>x</h1></header><p>b</p>",
  };
  for (const [name, src] of Object.entries(cases)) {
    it(name, () => {
      const out = previewDocument(sanitizeHtml(src));
      expect(cspInHead(out), out.slice(0, 300)).toBe(true);
      expect((out.match(/Content-Security-Policy/g) ?? []).length).toBe(1);
    });
  }
});

describe("vị trí CSP — đúng cách gọi của editor", () => {
  it("HTML editor: nguồn thô đầy đủ", () => {
    const src = '<!doctype html>\n<html lang="vi">\n<head>\n  <meta charset="utf-8">\n  <title>Trang</title>\n</head>\n<body>\n<h1>Xin chào</h1>\n</body>\n</html>\n';
    const out = previewDocument(src);
    expect(cspInHead(out), out.slice(0, 400)).toBe(true);
  });
  it("Markdown: isFragment", async () => {
    const { renderMarkdown } = await import("../src/index");
    const out = previewDocument(renderMarkdown("# Tiêu đề\n\n<header>x</header>\n\nđoạn"), { baseCss: "body{}", isFragment: true });
    expect(cspInHead(out), out.slice(0, 400)).toBe(true);
  });
});

describe("doctype không bị biến thành chữ", () => {
  it("doctype có xuống dòng/BOM/chữ hoa", () => {
    for (const src of ["<!doctype html>\n<html><head><title>a</title></head><body>x</body></html>", "﻿<!DOCTYPE html>\r\n<html lang=\"vi\">\n<head>\n</head>\n<body><p>y</p></body></html>\n<!-- c -->"]) {
      const clean = sanitizeHtml(src);
      expect(clean).not.toContain("&lt;!doctype");
      expect(clean).not.toMatch(/&lt;!DOCTYPE/i);
      const out = previewDocument(src);
      expect(cspInHead(out), out.slice(0, 200)).toBe(true);
      expect(out.indexOf("<html")).toBeLessThan(30);
    }
  });
});
