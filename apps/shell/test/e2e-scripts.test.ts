import { readdirSync, readFileSync } from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { describe, expect, it } from "vitest";

/**
 * Hồi quy cho lỗi chập chờn của tests/e2e/p2-sync.mjs: `page.waitForFunction(async () => …)` của Playwright
 * KHÔNG chờ Promise mà hàm điều kiện trả về (Promise luôn "truthy") nên trả về ngay — bài E2E đọc dữ liệu
 * trước khi ứng dụng xử lý xong và báo sai (hoặc báo đạt mà không kiểm gì). Cấm mẫu này trong mọi script E2E.
 */
describe("script E2E", () => {
  const dir = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../../../tests/e2e");
  const files = readdirSync(dir).filter((f) => f.endsWith(".mjs"));

  it("có script để kiểm", () => {
    expect(files.length).toBeGreaterThan(5);
  });

  it("không dùng waitForFunction với hàm điều kiện async (Playwright không chờ Promise)", () => {
    const bad: string[] = [];
    for (const f of files) {
      const src = readFileSync(path.join(dir, f), "utf8");
      const re = /waitForFunction\(\s*async\b/g;
      for (let m = re.exec(src); m; m = re.exec(src)) bad.push(`${f}:${src.slice(0, m.index).split("\n").length}`);
    }
    expect(bad).toEqual([]);
  });
});
