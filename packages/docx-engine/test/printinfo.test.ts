import { describe, expect, it } from "vitest";
import { applyPrintNumbering, endnotesBlock, footnotesBlock, formatNumber, type PrintInfo } from "../src/index";

const info: PrintInfo = {
  numbering: { "1": [{ fmt: "decimal", text: "%1.", start: 1 }, { fmt: "lowerLetter", text: "%1.%2)", start: 1 }], "2": [{ fmt: "bullet", text: "•", start: 1 }] },
  paraNum: { B0: { numId: "1", ilvl: 0 }, B1: { numId: "1", ilvl: 1 }, B2: { numId: "1", ilvl: 0 } },
  footnotes: { "3": ["Chú <b> thích"] },
  endnotes: { "1": ["Cuối"] },
  footnoteFmt: "decimal",
  endnoteFmt: "lowerRoman",
};

describe("đánh số cho bản in", () => {
  it("cấp lồng nhau theo lvlText (kể cả %1.%2), mục mới theo mục liền trước", () => {
    const html = `<ol><li data-tk-id="p_B0"><p>a</p><ol><li data-tk-id="p_B1"><p>b</p></li><li><p>mới</p></li></ol></li><li data-tk-id="p_B2"><p>c</p></li></ol>`;
    const out = applyPrintNumbering(html, "p", info);
    expect([...out.matchAll(/list-style-type:'([^']*)'/g)].map((x) => x[1].trim())).toEqual(["1.", "1.a)", "1.b)", "2."]);
  });
  it("danh sách không có trong tệp: 1. / a. / i.", () => {
    const out = applyPrintNumbering(`<ol><li><p>x</p><ol><li><p>y</p><ol><li><p>z</p></li></ol></li></ol></li></ol>`, "p", info);
    expect([...out.matchAll(/list-style-type:'([^']*)'/g)].map((x) => x[1].trim())).toEqual(["1.", "a.", "i."]);
  });
  it("chú thích: số theo thứ tự xuất hiện, nội dung được thoát HTML", () => {
    const out = applyPrintNumbering(`<p>A<span data-tk-opaque="fn:3" data-label="3">3</span> B<span data-tk-opaque="en:1" data-label="1">1</span></p>`, "p", info);
    expect(out).toContain('data-note="fn:3" data-n="1">1</sup>');
    expect(out).toContain('data-note="en:1" data-n="i">i</sup>');
    expect(footnotesBlock(out, info)).toContain("Chú &lt;b&gt; thích");
    expect(endnotesBlock(out, info)).toContain("Cuối");
  });
  it("định dạng số", () => {
    expect([formatNumber(4, "lowerRoman"), formatNumber(3, "upperLetter"), formatNumber(7, "decimalZero"), formatNumber(2, "lạ")]).toEqual(["iv", "C", "07", "2"]);
  });
});
