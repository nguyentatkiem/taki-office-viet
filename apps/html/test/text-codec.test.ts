import { describe, expect, it } from "vitest";
import { decodeSource, encodeSource, textSaveWarnings } from "../src/text-codec";

const enc = (s: string) => new TextEncoder().encode(s);

describe("text-codec", () => {
  it("một dòng CRLF lạc không đổi cả tệp sang CRLF", () => {
    const { text, meta } = decodeSource(enc("a\nb\nc\r\nd\n"));
    expect(meta.eol).toBe("\n");
    expect(meta.mixedEol).toBe(true);
    expect(new TextDecoder().decode(encodeSource(text, meta))).toBe("a\nb\nc\nd\n");
    expect(textSaveWarnings(meta).join(" ")).toContain("LF");
  });
  it("tệp CRLF thuần giữ nguyên, không cảnh báo", () => {
    const src = "# A\r\nb\r\n";
    const { text, meta } = decodeSource(enc(src));
    expect(new TextDecoder().decode(encodeSource(text, meta))).toBe(src);
    expect(textSaveWarnings(meta)).toEqual([]);
  });
  it("BOM được giữ", () => {
    const b = new Uint8Array([0xef, 0xbb, 0xbf, ...enc("x\n")]);
    const { text, meta } = decodeSource(b);
    expect(Array.from(encodeSource(text, meta))).toEqual(Array.from(b));
  });
  it("tệp windows-1258 được cảnh báo trước khi lưu thành UTF-8", () => {
    const { text, meta } = decodeSource(new Uint8Array([0x54, 0xea, 0x6e])); // "Tên"
    expect(text).toBe("Tên");
    expect(meta.encoding).toBe("windows-1258");
    expect(textSaveWarnings(meta)[0]).toContain("UTF-8");
  });
});
