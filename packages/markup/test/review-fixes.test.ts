import { describe, expect, it } from "vitest";
import { bundleHtml, checkLinks, fixDataUriMime, sanitizeCss, sanitizeHtml, stripMermaidConfig } from "../src";

const b64 = (s: string) => Buffer.from(s, "utf8").toString("base64");

describe("sanitizeCss — không thể thoát khỏi <style>", () => {
  it("chuỗi lồng </sty</stylele> không tạo lại </style>", () => {
    const out = sanitizeHtml(`<style>a{}</sty</stylele><script>alert(1)</script></style><p>x</p>`);
    expect(out.toLowerCase()).not.toMatch(/<\/style[^>]*>\s*<script/);
    expect(out.toLowerCase()).not.toContain("<script");
    expect(out.match(/<\/style/gi)?.length ?? 0).toBeLessThanOrEqual(1);
  });
  it("biến thể img onerror không thoát được", () => {
    const out = sanitizeCss(`a{}</sty</stylele><img src=x onerror=alert(1)>`);
    expect(out).not.toContain("<");
    expect(out.toLowerCase()).not.toContain("</style");
  });
  it("escape CSS không qua mặt bộ lọc url()/@import", () => {
    expect(sanitizeCss(`a{background:\\75rl(https://evil.example/x.png)}`)).not.toMatch(/evil\.example/);
    expect(sanitizeCss(`@\\69mport "https://evil.example/a.css"; a{}`)).not.toMatch(/evil\.example|@import/i);
    expect(sanitizeCss(`a{background:u\\72l("//evil.example/y")}`)).not.toMatch(/evil\.example/);
    expect(sanitizeCss(`a{background-image:image-set("https://evil.example/z.png" 1x)}`)).not.toMatch(/image-set\(/i);
    expect(sanitizeCss(`a{x:\\3c/style\\3e}`)).not.toContain("<");
  });
  it("data: ảnh vẫn được giữ, ổn định khi làm sạch nhiều lần", () => {
    const once = sanitizeCss(`a{background:url("data:image/png;base64,AAAA")}`);
    expect(once).toContain(`url("data:image/png;base64,AAAA")`);
    expect(sanitizeCss(once)).toBe(once);
  });
});

describe("kiểm tra liên kết — neo hỏng mã %", () => {
  it("#%E0%A4%A không làm hỏng checkLinks", () => {
    const r = checkLinks(`<a href="#%E0%A4%A">x</a><a href="#ok">y</a><p id="ok"></p>`);
    expect(r.find((l) => l.url === "#%E0%A4%A")?.status).toBe("missing");
    expect(r.find((l) => l.url === "#ok")?.status).toBe("ok");
  });
});

describe("đóng gói HTML", () => {
  const img = "data:image/png;base64,iVBORw0KGgo=";
  it("không đụng tới url() trong script và văn bản", () => {
    const html = `<p>Gõ url(a.png) để chèn</p><pre>url(a.png)</pre><script>var s="url(a.png)";</script><div style="background:url(a.png)"></div><style>.x{background:url('a.png')}</style>`;
    const r = bundleHtml(html, { "a.png": img });
    expect(r.html).toContain("<p>Gõ url(a.png) để chèn</p>");
    expect(r.html).toContain("<pre>url(a.png)</pre>");
    expect(r.html).toContain(`var s="url(a.png)";`);
    expect(r.html).toContain(`.x{background:url("${img}")}`);
    expect(r.html).toMatch(/style="background:url\(&quot;data:image\/png|style="background:url\(.data:image\/png/);
    expect(r.inlined).toEqual(["a.png"]);
  });
  it("srcset được nhúng từng ứng viên", () => {
    const r = bundleHtml(`<img src="a.png" srcset="a.png 1x, b.png 2x">`, { "a.png": img, "b.png": img });
    expect(r.html).toContain(`srcset="${img} 1x, ${img} 2x"`);
    expect(r.remaining).toEqual([]);
  });
  it("CSS nhúng: chấp nhận mime lạ, url() giải theo vị trí tệp CSS", () => {
    const css = `.h{background:url(../img/bg.png)}`;
    const r = bundleHtml(`<link rel="stylesheet" href="css/site.css"><div class="h"></div>`, {
      "css/site.css": `data:application/octet-stream;base64,${b64(css)}`,
      "img/bg.png": img,
    });
    expect(r.html).toContain(`<style>.h{background:url("${img}")}</style>`);
    expect(r.inlined.sort()).toEqual(["css/site.css", "img/bg.png"]);
  });
  it("url() chưa cung cấp trong CSS nhúng được viết lại theo trang và báo còn thiếu", () => {
    const r = bundleHtml(`<link rel="stylesheet" href="css/site.css">`, { "css/site.css": `data:text/css;base64,${b64(".h{background:url(../img/x.png)}")}` });
    expect(r.html).toContain(`url("img/x.png")`);
    expect(r.remaining).toContain("img/x.png");
  });
  it("fixDataUriMime đặt text/css cho .css", () => {
    expect(fixDataUriMime("data:application/octet-stream;base64,QQ==", "a.CSS")).toBe("data:text/css;base64,QQ==");
    expect(fixDataUriMime("data:;base64,QQ==", "x.png")).toBe("data:image/png;base64,QQ==");
    expect(fixDataUriMime("data:image/png;base64,QQ==", "x.unknown")).toBe("data:image/png;base64,QQ==");
  });
});

describe("Mermaid — cấu hình chèn CSS", () => {
  it("bỏ chỉ thị init có themeCSS, giữ theme hợp lệ", () => {
    const code = `%%{init: {"themeCSS": "body{display:none} </style><script>alert(1)</script>"}}%%\nflowchart LR\nA-->B`;
    const out = stripMermaidConfig(code);
    expect(out).not.toMatch(/themecss/i);
    expect(out).toContain("A-->B");
    expect(stripMermaidConfig(`%%{init: {"theme": "dark"}}%%\nflowchart LR\nA-->B`)).toContain(`"theme": "dark"`);
  });
  it("bỏ themeCSS nhiều dòng trong frontmatter", () => {
    const code = `---\nconfig:\n  theme: forest\n  themeCSS: |\n    body { display:none }\n    .x{}\n---\nflowchart LR\nA-->B`;
    const out = stripMermaidConfig(code);
    expect(out).not.toMatch(/themecss|display:none/i);
    expect(out).toContain("theme: forest");
    expect(out).toContain("A-->B");
  });
  it("chỉ thị bị cắt lệch bằng chuỗi chứa }%% vẫn bị bỏ", () => {
    const out = stripMermaidConfig(`%%{init:{"x":"}%%","themeCSS":"body{}"}}%%\nflowchart LR\nA-->B`);
    expect(out).not.toMatch(/themecss/i);
    expect(out).toContain("A-->B");
  });
});

describe("srcset có data URI", () => {
  it("sanitizeHtml giữ nguyên ứng viên data: chứa dấu phẩy", async () => {
    const { parseSrcset } = await import("../src");
    expect(parseSrcset("data:image/png;base64,AAA= 1x, b.png 2x")).toEqual([
      { url: "data:image/png;base64,AAA=", desc: "1x" },
      { url: "b.png", desc: "2x" },
    ]);
    expect(sanitizeHtml(`<img srcset="data:image/png;base64,AAA= 1x, javascript:alert(1) 2x">`)).toContain(`srcset="data:image/png;base64,AAA= 1x"`);
  });
});
