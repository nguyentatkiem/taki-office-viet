import { describe, expect, it } from "vitest";
import { formatHtml, tokenizeHtml } from "../src/format";

const strip = (s: string) => s.replace(/\s+/g, "");

describe("formatHtml không làm mất ký tự (#5)", () => {
  const inputs = [
    "<p>if a < b and 3<4 then</p>",
    "<script>for(i=0;i<10;i++){x=a<b}</script><p>sau</p>",
    '<div title="a > b" data-x=\'<p>\'><span>x</span></div>',
    "<p>chưa đóng <b>đậm</p><p>tiếp",
    "<!doctype html><html><head><style>a>b{color:red}</style></head><body><textarea>  <b>  </textarea><pre>  giữ\n  khoảng</pre></body></html>",
    "<p>a <</p> b <3 <!-- ghi chú < > --> c",
  ];
  for (const src of inputs) {
    it(JSON.stringify(src.slice(0, 40)), () => {
      expect(tokenizeHtml(src).join("")).toBe(src);
      expect(strip(formatHtml(src))).toBe(strip(src));
    });
  }
  it("script không nuốt phần còn lại của tài liệu", () => {
    const out = formatHtml("<body><script>x=a<b}</script><p>Sau script</p></body>");
    expect(out).toMatch(/\n\s*<p>Sau script<\/p>/);
  });
  it("pre giữ nguyên khoảng trắng bên trong", () => {
    expect(formatHtml("<div><pre>  a\n    b</pre></div>")).toContain("<pre>  a\n    b</pre>");
  });
});
