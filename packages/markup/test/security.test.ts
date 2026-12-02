import { describe, expect, it } from "vitest";
import { HEAD_OPEN, markdownOutline, previewDocument, renderMarkdown, sanitizeHtml } from "../src/index";

/** Không còn bất kỳ thứ gì có thể chạy script hoặc tải mạng trong đầu ra. */
function assertInert(out: string) {
  expect(out).not.toMatch(/<script|<iframe|<object|<embed|<base|<link|<math|<animate|<set[\s>]|<foreignobject|<use[\s>]/i);
  expect(out).not.toMatch(/\son[a-z]+\s*=/i);
  expect(out).not.toMatch(/javascript:|vbscript:/i);
  expect(out).not.toMatch(/@import/i);
  expect(out).not.toMatch(/url\(\s*['"]?https?:/i);
}

describe("sanitize: các kiểu vượt qua từ review (#12)", () => {
  const cases: [string, string][] = [
    ["pre không còn là raw text", "<pre><img src=x onerror=alert(1)><script>alert(1)</script></pre>"],
    ["img/src/onerror dính dấu /", "<img/src=x/onerror=alert(1)>"],
    ["svg animate href javascript", '<svg><a><animate attributeName="href" values="javascript:alert(1)"/><text x="20" y="20">X</text></a></svg>'],
    ["svg set", '<svg><set attributeName="onmouseover" to="alert(1)"/></svg>'],
    ["math/mglyph/style lệch bộ phân tích", "<math><mtext><table><mglyph><style><img src=x onerror=alert(1)>"],
    ["link stylesheet", '<link rel="stylesheet" href="https://evil.example/x.css"><p>a</p>'],
    ["style @import + url", '<style>@import url(https://evil.example/a.css); body{background:url("https://evil.example/t.gif")}</style>'],
    ["svg onload", "<svg onload=alert(1)><circle r=5 /></svg>"],
    ["thực thể javascript", '<a href="&#106;avascript:alert(1)">x</a><a href="jAvAscript:alert(1)">y</a><a href="java&#x09;script:alert(1)">z</a>'],
    ["data:text/html", '<a href="data:text/html,<script>alert(1)</script>">x</a>'],
    ["meta refresh", '<meta http-equiv="refresh" content="0;url=https://evil.example">'],
    ["chữ hoa", "<SCRIPT>alert(1)</SCRIPT><IMG SRC=x ONERROR=alert(1)>"],
    ["noscript lồng", "<noscript><p title=\"</noscript><img src=x onerror=alert(1)>\"></noscript>"],
    ["form action", '<form action="javascript:alert(1)"><button formaction="javascript:alert(2)">b</button></form>'],
    ["style attr url", '<p style="background:url(https://evil.example/x.png);color:red">a</p>'],
    ["srcdoc", '<iframe srcdoc="<script>alert(1)</script>"></iframe>'],
  ];
  for (const [name, input] of cases) it(name, () => assertInert(sanitizeHtml(input)));

  it("giữ nội dung hợp lệ", () => {
    const out = sanitizeHtml('<!doctype html><html lang="vi"><head><meta charset="utf-8"><title>T</title><style>p{color:red}</style></head><body><h1 id="a" class="x">Tiêu đề</h1><p style="color:blue">Chữ <b>đậm</b> &amp; &lt;thẻ&gt;</p><a href="https://example.com">l</a><img src="data:image/png;base64,AA" alt="ảnh"><table><tr><td colspan="2">ô</td></tr></table><pre><code>if (a &lt; b) {}</code></pre><svg viewBox="0 0 10 10"><circle cx="5" cy="5" r="4" fill="red"/></svg></body></html>');
    expect(out.startsWith("<!doctype html>")).toBe(true);
    expect(out).toContain('<h1 id="a" class="x">Tiêu đề</h1>');
    expect(out).toContain("Chữ <b>đậm</b> &amp; &lt;thẻ&gt;");
    expect(out).toContain('href="https://example.com"');
    expect(out).toContain('src="data:image/png;base64,AA"');
    expect(out).toContain('colspan="2"');
    expect(out).toContain("if (a &lt; b) {}");
    expect(out).toContain('viewBox="0 0 10 10"');
    expect(out).toContain("<style>p{color:red}</style>");
  });

  it("markdown raw HTML trong pre vẫn được lọc", () => {
    assertInert(renderMarkdown("<pre><img src=x onerror=alert(1)></pre>\n\n<script>x</script>", { allowRawHtml: true }));
  });
  it("task list checkbox bị vô hiệu", () => {
    const out = sanitizeHtml('<input type="checkbox" checked onclick="x()"><input type="text" value="a">');
    expect(out).toContain('<input type="checkbox" checked="" disabled>');
    expect(out).not.toContain('type="text"');
  });
});

describe("<head> không khớp nhầm <header> (#13)", () => {
  it("previewDocument chèn CSP vào head thật", () => {
    const doc = previewDocument("<html><body><header><h1>x</h1></header></body></html>");
    expect(doc).toMatch(/<html[^>]*><head><meta http-equiv="Content-Security-Policy"/);
    expect(doc).not.toMatch(/<header><meta/);
    expect(HEAD_OPEN.test("<header>")).toBe(false);
    expect(HEAD_OPEN.test('<head lang="vi">')).toBe(true);
  });
});

describe("id đề mục không trùng (#14)", () => {
  it("tiêu đề có sẵn hậu tố -1 và tiêu đề trùng tên", () => {
    const md = "# Báo cáo-1\n\n# Báo cáo\n\n# Báo cáo\n";
    const ids = markdownOutline(md).map((o) => o.id);
    expect(new Set(ids).size).toBe(3);
    const html = renderMarkdown(md);
    for (const id of ids) expect(html).toContain(`id="${id}"`);
  });
});
