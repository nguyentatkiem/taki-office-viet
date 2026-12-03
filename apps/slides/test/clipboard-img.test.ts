// Hồi quy tự kiểm tra 0.7: imageFromHtml nhận đúng thuộc tính src (không nhầm data-src) và thẻ có ">" trong giá trị thuộc tính.
import { describe, expect, it } from "vitest";
import { imageFromHtml } from "../src/clipboard";

const PNG = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";

describe("imageFromHtml", () => {
  it("bỏ qua data-src, lấy src thật", () => {
    expect(imageFromHtml(`<img data-src="http://vi-du.invalid/a.png" src="${PNG}">`)).toBe(PNG);
  });
  it("giá trị thuộc tính chứa '>' không cắt thẻ sớm", () => {
    expect(imageFromHtml(`<p>x</p><img alt="a > b" src="${PNG}">`)).toBe(PNG);
  });
  it("srcset/ảnh http không được nhận", () => {
    expect(imageFromHtml(`<img srcset="${PNG} 1x" src="http://vi-du.invalid/a.png">`)).toBeNull();
  });
  it("vẫn tuyến tính trên HTML lớn kiểu tấn công", () => {
    const html = "<img alt='".repeat(1) + "<img src ".repeat(400_000);
    const t0 = performance.now();
    expect(imageFromHtml(html)).toBeNull();
    expect(performance.now() - t0).toBeLessThan(1000);
  });
});
