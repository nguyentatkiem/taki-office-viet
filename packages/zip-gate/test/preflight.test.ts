/**
 * Hồi quy rà soát lượt 2: ZIP có hàng trăm nghìn mục từng chặn luồng chính hàng chục giây vì JSZip phân tích cả
 * thư mục trung tâm trước khi đếm. preflightZip đọc EOCD và tự đếm trong phạm vi khai báo — từ chối ngay.
 */
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { openZipSafely, preflightZip, ZIP_LIMITS } from "../src";

/** Thư mục trung tâm gồm `n` mục rỗng tên 1 ký tự + EOCD khai báo `declared` mục (có thể nói dối). */
function manyEntries(n: number, declared = n): Uint8Array {
  const cd = Buffer.alloc(n * 47);
  for (let i = 0; i < n; i++) {
    const o = i * 47;
    cd.writeUInt32LE(0x02014b50, o);
    cd.writeUInt16LE(1, o + 28); // độ dài tên
    cd[o + 46] = 0x61;
  }
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(Math.min(declared, 0xffff), 8);
  eocd.writeUInt16LE(Math.min(declared, 0xffff), 10);
  eocd.writeUInt32LE(cd.length, 12);
  eocd.writeUInt32LE(0, 16);
  return new Uint8Array(Buffer.concat([cd, eocd]));
}

describe("preflightZip", () => {
  it("ZIP thật (JSZip tạo) đi qua; số mục đếm đúng", async () => {
    const z = new JSZip();
    z.file("a.txt", "xin chào");
    z.file("thư mục/b.xml", "<a/>");
    const bytes = await z.generateAsync({ type: "uint8array" });
    expect(preflightZip(bytes).entries).toBe(3); // 2 tệp + mục thư mục
    await expect(openZipSafely(bytes)).resolves.toBeTruthy();
  });

  it("200.000 mục bị từ chối ngay, không đưa cho JSZip", () => {
    const b = manyEntries(200_000);
    const t = Date.now();
    expect(() => preflightZip(b)).toThrow(/zipTooManyEntries/);
    expect(Date.now() - t).toBeLessThan(500);
  });

  it("EOCD khai báo ít mục nhưng thư mục trung tâm thật nhiều mục → tự đếm và từ chối", async () => {
    const b = manyEntries(ZIP_LIMITS.maxEntries + 5, 3);
    const t = Date.now();
    await expect(openZipSafely(b)).rejects.toThrow(/zipTooManyEntries/);
    expect(Date.now() - t).toBeLessThan(500);
  });

  it("không có EOCD / thư mục trung tâm lệch → INVALID_FILE", () => {
    expect(() => preflightZip(new Uint8Array(100))).toThrow(/INVALID_FILE/);
    const b = manyEntries(3);
    const bad = Buffer.from(b);
    bad.writeUInt32LE(0x12345678, 47); // phá chữ ký mục thứ hai
    expect(() => preflightZip(new Uint8Array(bad))).toThrow(/INVALID_FILE/);
  });
});
