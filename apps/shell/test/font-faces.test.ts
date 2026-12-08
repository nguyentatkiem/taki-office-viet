// Tách CSS @fontsource thành mặt phông: chỉ giữ bộ latin + vietnamese (có unicode-range), bỏ latin-ext/cyrillic…
import { readFileSync } from "node:fs";
import path from "node:path";
import { describe, expect, it } from "vitest";
import { faceBlocks } from "../src/renderer/fontFaces";

const css = (pkg: string, file: string) => readFileSync(path.resolve(__dirname, "../../../node_modules/@fontsource", pkg, file), "utf8");

describe("faceBlocks", () => {
  it("Be Vietnam Pro 400: đúng hai mặt latin + vietnamese, có unicode-range và tên tệp", () => {
    const b = faceBlocks(css("be-vietnam-pro", "400.css"));
    expect(b.map((x) => x.subset).sort()).toEqual(["latin", "vietnamese"]);
    for (const x of b) {
      expect(x.family).toBe("Be Vietnam Pro");
      expect(x.weight).toBe(400);
      expect(x.style).toBe("normal");
      expect(x.range).toMatch(/^U\+/);
      expect(x.file).toBe(`be-vietnam-pro-${x.subset}-400-normal.woff2`);
    }
    expect(b.find((x) => x.subset === "vietnamese")!.range).toContain("U+1EA0-1EF9");
  });
  it("kiểu nghiêng đọc đúng font-style; phông có cyrillic/greek vẫn chỉ giữ hai bộ", () => {
    const b = faceBlocks(css("roboto", "700-italic.css"));
    expect(b.map((x) => x.subset).sort()).toEqual(["latin", "vietnamese"]);
    expect(b.every((x) => x.style === "italic" && x.weight === 700)).toBe(true);
  });
  it("CSS lạ / thiếu trường → bỏ qua", () => {
    expect(faceBlocks("@font-face{font-family:'X';src:url(./files/x-latin-400-normal.woff2)}")).toEqual([]);
    expect(faceBlocks("")).toEqual([]);
  });
});
