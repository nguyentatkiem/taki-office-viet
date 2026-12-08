// Phông tiếng Việt đóng gói: danh sách khớp gói @fontsource đã cài, nhận diện phông trong HTML in, ô chọn phông.
import { existsSync, readFileSync } from "node:fs";
import path from "node:path";
import { renderToStaticMarkup } from "react-dom/server";
import { describe, expect, it } from "vitest";
import { BUNDLED_FONTS, FontOptions, bundledFont, bundledFontsIn } from "../src/fonts";

const root = path.resolve(__dirname, "../../..");
const pkgDir = (pkg: string) => path.join(root, "node_modules/@fontsource", pkg);

describe("BUNDLED_FONTS", () => {
  it("mỗi phông có gói @fontsource với bộ latin + vietnamese (400, 700 nếu có), giấy phép OFL hoặc Apache, đúng tên họ phông", () => {
    for (const f of BUNDLED_FONTS) {
      const dir = pkgDir(f.pkg);
      // 400 bắt buộc; 700 nếu phông có (Pacifico, Lobster, Sriracha chỉ có một độ đậm — in đậm do trình duyệt giả lập).
      for (const w of ["400", "700"].filter((x) => x === "400" || existsSync(path.join(dir, `${x}.css`)))) {
        const css = readFileSync(path.join(dir, `${w}.css`), "utf8");
        expect(css, `${f.pkg} ${w}`).toContain(`font-family: '${f.family}'`);
        // Bộ vietnamese có chữ dựng sẵn (Ạ…ỹ: U+1EA0–1EF9) và tệp woff2 của bộ latin + vietnamese tồn tại.
        expect(css).toMatch(/U\+1EA0-1EF9/i);
        for (const sub of ["latin", "vietnamese"]) expect(existsSync(path.join(dir, "files", `${f.pkg}-${sub}-${w}-normal.woff2`)), `${f.pkg} ${sub} ${w}`).toBe(true);
      }
      const pj = JSON.parse(readFileSync(path.join(dir, "package.json"), "utf8")) as { license: string };
      expect(["OFL-1.1", "Apache-2.0"]).toContain(pj.license);
    }
  });

  it("gói được ghim phiên bản trong package.json và ghi trong NOTICE.md", () => {
    const pj = JSON.parse(readFileSync(path.join(root, "package.json"), "utf8")) as { dependencies: Record<string, string> };
    const notice = readFileSync(path.join(root, "NOTICE.md"), "utf8");
    for (const f of BUNDLED_FONTS) {
      const v = pj.dependencies[`@fontsource/${f.pkg}`];
      expect(v, f.pkg).toMatch(/^\d+\.\d+\.\d+$/);
      expect(notice, f.pkg).toContain(`@fontsource/${f.pkg}`);
    }
  });

  it("không trùng tên", () => {
    expect(new Set(BUNDLED_FONTS.map((f) => f.family.toLowerCase())).size).toBe(BUNDLED_FONTS.length);
  });
});

describe("bundledFontsIn", () => {
  it("nhận phông trong style, CSS và thuộc tính đã mã hóa", () => {
    const html = `<p style="font-family:&quot;Be Vietnam Pro&quot;, Arial">x</p><style>h1{font-family:'Lora',serif}</style><span style="font-family: Dancing Script">y</span>`;
    expect(bundledFontsIn(html).map((f) => f.family).sort()).toEqual(["Be Vietnam Pro", "Dancing Script", "Lora"]);
  });
  it("không khớp một phần từ", () => {
    expect(bundledFontsIn("<p>Interval, Lorax, Tinosaur</p>")).toEqual([]);
  });
  it("không có phông đóng gói → rỗng", () => {
    expect(bundledFontsIn(`<p style="font-family:'Times New Roman'">a</p>`)).toEqual([]);
  });
  it("bundledFont bỏ dấu nháy, không phân biệt hoa thường", () => {
    expect(bundledFont(`"be vietnam pro"`)?.pkg).toBe("be-vietnam-pro");
    expect(bundledFont("Calibri")).toBeUndefined();
  });
});

describe("FontOptions", () => {
  const html = (el: React.ReactNode) => renderToStaticMarkup(<select>{el}</select>);
  it("nhóm phông của máy và phông đóng gói; phông vừa trong máy vừa đóng gói chỉ hiện một lần", () => {
    const out = html(<FontOptions system={["Times New Roman", "Arial", "Roboto"]} />);
    expect(out).toContain('label="Phông của máy"');
    expect(out).toContain('label="Phông tiếng Việt — có chân"');
    expect(out.match(/value="Roboto"/g)).toHaveLength(1);
    expect(out).toContain('value="Be Vietnam Pro"');
  });
  it("phông đang dùng ngoài danh sách được thêm ở đầu", () => {
    const out = html(<FontOptions system={["Arial"]} current={["VNI-Times", undefined, "Arial"]} />);
    expect(out.indexOf('value="VNI-Times"')).toBeLessThan(out.indexOf("Phông của máy"));
    expect(out.match(/value="Arial"/g)).toHaveLength(1);
  });
  it("nhãn tùy biến", () => {
    expect(html(<FontOptions system={[]} label={(f) => `Tiêu đề: ${f}`} />)).toContain(">Tiêu đề: Lora<");
  });
});
