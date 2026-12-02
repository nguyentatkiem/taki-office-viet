import { readFileSync } from "node:fs";
import path from "node:path";
import { describe, expect, it } from "vitest";
import { normalizeOcr } from "../src/index";

const root = path.resolve(__dirname, "../../..");

describe("OCR tiếng Việt offline (tesseract + dữ liệu cục bộ)", () => {
  it("nhận dạng ảnh mẫu, không tải mạng, trả độ tin cậy của engine", async () => {
    const { createWorker } = await import("tesseract.js");
    const worker = await createWorker("vie", 1, {
      langPath: path.join(root, "node_modules/@tesseract.js-data/vie/4.0.0_best_int"),
      cachePath: path.join(root, "node_modules/.cache/taki-ocr-test"),
      gzip: true,
    });
    try {
      const { data } = await worker.recognize(readFileSync(path.join(__dirname, "fixtures/ocr-vi.png")), {}, { blocks: true, text: true });
      const page = normalizeOcr(0, data as never);
      expect(page.text).toContain("Việt Nam");
      expect(page.text).toMatch(/Độc lập/);
      expect(page.text).toMatch(/kinh doanh/);
      expect(page.words.length).toBeGreaterThan(10);
      expect(page.words.every((w) => typeof w.confidence === "number")).toBe(true);
    } finally {
      await worker.terminate();
    }
  }, 120000);

  it("không có độ tin cậy từ engine → không bịa", () => {
    const p = normalizeOcr(2, { text: "Xin chào", words: [{ text: "Xin" }, { text: "chào" }] });
    expect(p.lowConfidence).toEqual([]);
    expect(p.meanConfidence).toBeUndefined();
    expect(p.words[0].confidence).toBeUndefined();
  });
});
