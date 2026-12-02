import { describe, expect, it } from "vitest";
import { applyChp, applyPap, eachSprm, readInlineImage } from "../src/docfmt";
import { tableGrid } from "../src/doc";

const bytes = (...xs: number[]) => new Uint8Array(xs);

describe("DOC: SPRM định dạng", () => {
  it("CHPX: đậm, nghiêng, gạch chân, cỡ chữ, màu COLORREF, ẩn", () => {
    // sprmCFBold 0x0835=1, sprmCFItalic 0x0836=1, sprmCKul 0x2A3E=1, sprmCHps 0x4A43=36, sprmCCv 0x6870=0x00D15F1F, sprmCFVanish 0x083C=1
    const g = bytes(0x35, 0x08, 1, 0x36, 0x08, 1, 0x3e, 0x2a, 1, 0x43, 0x4a, 36, 0, 0x70, 0x68, 0x1f, 0x5f, 0xd1, 0x00, 0x3c, 0x08, 1);
    const c = applyChp(g, 0, g.length, {});
    expect(c).toMatchObject({ bold: true, italic: true, underline: true, hps: 36, color: "1F5FD1", hidden: true });
  });
  it("toggle 0x81 đảo giá trị của kiểu", () => {
    const g = bytes(0x35, 0x08, 0x81);
    expect(applyChp(g, 0, g.length, { bold: true }).bold).toBe(false);
  });
  it("PAPX: căn giữa, thụt lề, giãn đoạn", () => {
    // sprmPJc80 0x2403=1, sprmPDxaLeft 0x840F=720, sprmPDyaAfter 0xA414=120
    const g = bytes(0x03, 0x24, 1, 0x0f, 0x84, 0xd0, 0x02, 0x14, 0xa4, 120, 0);
    expect(applyPap(g, 0, g.length, { istd: 0 })).toMatchObject({ align: "center", left: 720, after: 120 });
  });
  it("grpprl cụt / toán hạng vượt biên: dừng, không ném", () => {
    const seen: number[] = [];
    eachSprm(bytes(0x35, 0x08, 1, 0x08, 0xd6, 0xff, 0xff), 0, 7, (op) => seen.push(op));
    expect(seen).toEqual([0x0835]);
  });
  it("PICF hỏng → null", () => {
    expect(readInlineImage(new Uint8Array(100), 0, 1 << 20)).toBeNull();
    expect(readInlineImage(new Uint8Array(10), 5, 1 << 20)).toBeNull();
  });
});

describe("DOC: lưới bảng", () => {
  it("hàng có ô gộp ngang → colSpan theo lưới chung", () => {
    const g = tableGrid(
      [[1, 2, 3], [1, 2]],
      [
        [0, 1000, 2000, 3000],
        [0, 2000, 3000],
      ],
    );
    expect(g.colWidthsTw).toEqual([1000, 1000, 1000]);
    expect(g.spans).toEqual([
      [1, 1, 1],
      [2, 1],
    ]);
  });
  it("thiếu mép một hàng hoặc lệch tổng → bỏ (chia đều)", () => {
    expect(tableGrid([[1], [1]], [[0, 100], null])).toEqual({});
    expect(tableGrid([[1, 2], [1]], [[0, 100, 200], [0, 100]])).toEqual({});
  });
});
