/** Chú thích cuối trang ở chân trang chứa tham chiếu; logo + bảng trong đầu trang (dữ liệu PDF, phần renderer). */
import { writeFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { importDocx, partHeightPt } from "@taki/docx-engine";
import { buildPdfSections, hfTemplate } from "../src/pdfSections";
import { fnFixture, NOTES } from "./fn-fixture";

describe("chú thích cuối trang + đầu trang có logo/bảng", () => {
  it("tham chiếu thành liên kết đánh dấu; chú thích đi kèm section; đầu trang có ảnh và bảng", async () => {
    const bytes = await fnFixture();
    const r = await importDocx(bytes, { fidelity: true });
    const hdr = r.headerFooter!.sections[0].parts.find((p) => p.kind === "header")!;
    expect(hdr.editable).toBe(false);
    expect(hdr.printHtml).toContain('<img src="data:image/png;base64,');
    expect(hdr.printHtml).toContain("<table");
    expect(hdr.printHtml).toContain("CÔNG TY TNHH VÍ DỤ");
    expect(partHeightPt(hdr)).toBeGreaterThan(20);
    const secs = buildPdfSections({ html: r.html, model: r.headerFooter!, prefix: r.source?.prefix, setup: { pageSize: "A4", landscape: false, margins: r.page!.margins! }, setupChanged: false, initialSetup: { pageSize: "A4", landscape: false, margins: r.page!.margins! }, print: r.print, title: "t", css: "", final: false });
    expect(secs).toHaveLength(1);
    const s = secs[0];
    expect(s.footnotes?.map((n) => n.paras[0])).toEqual(Object.values(NOTES));
    expect(s.footnotes?.map((n) => n.label)).toEqual(["1", "2", "3"]);
    expect((s.html.match(/href="https:\/\/taki\.invalid\/fn\/\d+"/g) ?? []).length).toBe(3);
    // Chú thích không còn in thành khối cuối section.
    expect(s.html).not.toContain(`class="dx-footnotes"`);
    expect(s.header.default).toContain("<img");
    expect(s.marginBottomPt).toBeCloseTo(56.7, 1);
    if (process.env.TAKI_DUMP_FN) writeFileSync(process.env.TAKI_DUMP_FN, JSON.stringify({ sections: secs, evenAndOdd: false }));
  });

  it("numRestart eachPage: gửi cờ đánh số lại mỗi trang", async () => {
    const bytes = await fnFixture(10);
    const r = await importDocx(bytes, { fidelity: true });
    const print = { ...r.print!, footnoteRestart: "eachPage" as const };
    const secs = buildPdfSections({ html: r.html, model: r.headerFooter!, prefix: r.source?.prefix, setup: { pageSize: "A4", landscape: false, margins: r.page!.margins! }, setupChanged: false, print, title: "t", css: "", final: false });
    expect(secs[0].footnoteRestartPage).toBe(true);
  });

  it("đầu trang chỉ có bảng/ảnh (không có đoạn cấp trên) vẫn có mẫu in", () => {
    const tpl = hfTemplate({ kind: "header", type: "default", paragraphs: [], editable: false, reason: "table", printHtml: '<table><tr><td><img src="data:image/png;base64,AAAA"></td></tr></table>', printHeightPt: 30 });
    expect(tpl).toContain("<img");
    expect(hfTemplate({ kind: "header", type: "default", paragraphs: [], editable: false })).toBeUndefined();
  });
});
