import { describe, expect, it } from "vitest";
import { applySchema, decodeText, looksLikeFormula, parseCsv, parseCsvRecords } from "../src/csv";
import { safeFileName } from "../src/text";

describe("chống CSV injection (review shell #9)", () => {
  it("biểu thức bắt đầu bằng dấu và số vẫn bị cảnh báo", () => {
    expect(looksLikeFormula("-2+3+cmd|' /C calc'!A0")).toBe(true);
    expect(looksLikeFormula("+1+HYPERLINK(\"http://x\")")).toBe(true);
    expect(looksLikeFormula("=SUM(A1)")).toBe(true);
    expect(looksLikeFormula("@SUM(1)")).toBe(true);
  });
  it("số thật không bị cảnh báo", () => {
    for (const v of ["-50.000", "+1250000", "-1.234,5", "+84912345678", "-12,5%"]) expect(looksLikeFormula(v)).toBe(false);
    expect(looksLikeFormula("Hà Nội")).toBe(false);
  });
});

describe("safeFileName (review shell #11)", () => {
  it("tên dành riêng Windows kể cả khi có đuôi", () => {
    expect(safeFileName("con.txt")).toBe("_con.txt");
    expect(safeFileName("NUL.docx")).toBe("_NUL.docx");
    expect(safeFileName("Console.docx")).toBe("Console.docx");
  });
  it("giới hạn ~200 byte UTF-8, giữ đuôi và không cắt đôi ký tự", () => {
    const long = "Báo cáo ".repeat(60) + ".docx";
    const out = safeFileName(long);
    expect(new TextEncoder().encode(out).length).toBeLessThanOrEqual(200);
    expect(out.endsWith(".docx")).toBe(true);
    expect(out).toBe(out.normalize("NFC"));
    expect(out.includes("�")).toBe(false);
  });
});

describe("số dòng nguồn và dòng trống (review shell #12)", () => {
  it("parseCsvRecords trả dòng bắt đầu đúng khi ô có xuống dòng", () => {
    const recs = parseCsvRecords('a;b\r\n"x\r\ny";1\r\nbad;2\r\n', ";");
    expect(recs.map((r) => r.line)).toEqual([1, 2, 4]);
  });
  it("giữ dòng trống ở giữa, bỏ dòng trống cuối tệp", () => {
    expect(parseCsv("A\n1\n\n2\n\n\n")).toEqual([["A"], ["1"], [""], ["2"]]);
  });
  it("applySchema dùng số dòng nguồn khi được truyền", () => {
    const recs = parseCsvRecords('N;S\n"a\nb";1\nc;x\n', ";");
    const table = recs.map((r) => r.fields);
    const res = applySchema(table, { hasHeader: true, schema: [{ name: "N", type: "text" }, { name: "S", type: "number" }], lines: recs.slice(1).map((r) => r.line) });
    expect(res.errors.map((e) => e.line)).toEqual([4]);
  });
});

describe("decodeText chuẩn hóa NFC (review shell #15)", () => {
  it("UTF-8 không BOM cũng trả NFC", () => {
    const nfd = "Việt";
    const a = decodeText(new TextEncoder().encode(nfd)).text;
    const bomBytes = new Uint8Array([0xef, 0xbb, 0xbf, ...new TextEncoder().encode(nfd)]);
    const b = decodeText(bomBytes).text;
    expect(a).toBe("Việt");
    expect(a).toBe(b);
  });
});
