import { describe, expect, it } from "vitest";
import type { HeaderFooterModel, HFPart } from "@taki/docx-engine";
import { buildPdfSections } from "../src/pdfSections";

const part = (kind: "header" | "footer", type: "default" | "first" | "even", text: string, page = false): HFPart => ({
  kind,
  type,
  editable: true,
  paragraphs: [{ align: "center", bold: false, italic: false, segments: page ? [{ text }, { field: "PAGE" }, { text: "/" }, { field: "NUMPAGES" }] : [{ text }] }],
});

const pg = (o: object) => ({ wTw: 11906, hTw: 16838, landscape: false, margins: { top: 1134, right: 1134, bottom: 1134, left: 1701, header: 600, footer: 500 }, start: "nextPage" as const, ...o });

const model: HeaderFooterModel = {
  evenAndOdd: false,
  sections: [
    { titlePg: true, landscape: false, page: pg({ endBlock: "B1" }), parts: [part("header", "default", "Phần A"), part("header", "first", "Bìa A"), part("footer", "default", "Trang ", true)] },
    { titlePg: false, landscape: true, page: pg({ wTw: 16838, hTw: 11906, landscape: true, numStart: 1, numFmt: "upperRoman" }), parts: [part("header", "default", "Phần B")] },
  ],
};
const setup = { pageSize: "A4", landscape: true, margins: { top: 1000, right: 1000, bottom: 1000, left: 1000 } };
const html = `<p data-tk-id="tk1_B0">Một</p><p data-tk-id="tk1_B1">Hai</p><p data-tk-id="tk1_B2">Ba</p>`;

describe("dữ liệu PDF theo section của Word", () => {
  it("section 1 dùng khổ/lề gốc; section cuối dùng thiết lập trình soạn; đầu/chân trang kế thừa", () => {
    const out = buildPdfSections({ html, model, prefix: "tk1", setup, title: "T", css: ".dx-doc{}", final: false });
    expect(out).toHaveLength(2);
    const [a, b] = out;
    expect([Math.round(a.widthPt), Math.round(a.heightPt), a.marginLeftPt, a.headerPt, a.footerPt]).toEqual([595, 842, 85.05, 30, 25]);
    expect(a.titlePg).toBe(true);
    expect(a.header.default).toContain("Phần A");
    expect(a.header.first).toContain("Bìa A");
    expect(a.footer.default).toContain('<span class="pageNumber"></span>/<span class="totalPages"></span>');
    expect(a.html).toContain("Hai");
    expect(a.html).not.toContain("Ba");
    expect(a.html).not.toContain("data-tk-id");
    expect(a.html).toContain("@page{size:595.30pt 841.90pt;margin:56.70pt 56.70pt 56.70pt 85.05pt}");
    expect([Math.round(b.widthPt), Math.round(b.heightPt), b.marginLeftPt]).toEqual([842, 595, 50]);
    expect(b.numStart).toBe(1);
    expect(b.numFmt).toBe("upperRoman");
    expect(b.header.default).toContain("Phần B");
    // Chân trang của section 1 được kế thừa (Word: section không tự định nghĩa thì dùng của section trước).
    expect(b.footer.default).toContain("Trang ");
    expect(b.html).toContain("Ba");
  });

  it("section liền mạch gộp vào section trước; tài liệu mới là một section theo thiết lập trình soạn", () => {
    const cont: HeaderFooterModel = { ...model, sections: [model.sections[0], { ...model.sections[1], page: { ...model.sections[1].page!, wTw: 11906, hTw: 16838, landscape: false, start: "continuous" } }] };
    const out = buildPdfSections({ html, model: cont, prefix: "tk1", setup, title: "T", css: "", final: false });
    expect(out).toHaveLength(1);
    expect(out[0].html).toContain("Ba");
    const fresh = buildPdfSections({ html: "<p>x</p>", model: { evenAndOdd: false, sections: [{ titlePg: false, landscape: false, parts: [] }] }, setup, title: "T", css: "", final: false });
    expect(fresh).toHaveLength(1);
    expect(Math.round(fresh[0].widthPt)).toBe(842);
    expect(fresh[0].header).toEqual({});
  });

  it("section liền mạch KHÁC khổ/hướng giấy vẫn sang trang mới; section rỗng giữ một trang và đánh số lại", () => {
    const land = pg({ wTw: 16838, hTw: 11906, landscape: true, start: "continuous", endBlock: "B2", numStart: 7 });
    const m3: HeaderFooterModel = {
      evenAndOdd: false,
      sections: [
        { titlePg: false, landscape: false, page: pg({ endBlock: "B0" }), parts: [part("header", "default", "Đầu")] },
        { titlePg: false, landscape: true, page: land, parts: [] },
        { titlePg: false, landscape: false, page: pg({}), parts: [] },
      ],
    };
    const h = `<p data-tk-id="tk1_B0">Một</p><p data-tk-id="tk1_B1"></p><p data-tk-id="tk1_B2"></p><p data-tk-id="tk1_B3">Bốn</p>`;
    const out = buildPdfSections({ html: h, model: m3, prefix: "tk1", setup, setupChanged: false, title: "T", css: "", final: false });
    expect(out).toHaveLength(3);
    expect(Math.round(out[1].widthPt)).toBe(842);
    expect(out[1].numStart).toBe(7);
    expect(out[1].header.default).toContain("Đầu");
    // Section rỗng (chỉ đoạn trống) vẫn là một section riêng.
    const empty: HeaderFooterModel = { evenAndOdd: false, sections: [m3.sections[0], { ...m3.sections[1], page: { ...land, start: "nextPage", endBlock: "B1" } }, m3.sections[2]] };
    const out2 = buildPdfSections({ html: `<p data-tk-id="tk1_B0">Một</p><p data-tk-id="tk1_B1"></p><p data-tk-id="tk1_B3">Bốn</p>`, model: empty, prefix: "tk1", setup, setupChanged: false, title: "T", css: "", final: false });
    expect(out2.map((x) => Math.round(x.widthPt))).toEqual([595, 842, 595]);
  });

  it("section cuối giữ khổ gốc (A5) khi người dùng chưa đổi thiết lập trang", () => {
    const a5 = pg({ wTw: 8391, hTw: 11906 });
    const one: HeaderFooterModel = { evenAndOdd: false, sections: [{ titlePg: false, landscape: false, page: a5, parts: [] }] };
    const keep = buildPdfSections({ html: "<p>x</p>", model: one, setup: { pageSize: "A4", landscape: false, margins: setup.margins }, setupChanged: false, title: "T", css: "", final: false });
    expect([Math.round(keep[0].widthPt), Math.round(keep[0].heightPt)]).toEqual([420, 595]);
    const changed = buildPdfSections({ html: "<p>x</p>", model: one, setup: { pageSize: "A4", landscape: false, margins: setup.margins }, setupChanged: true, title: "T", css: "", final: false });
    expect(Math.round(changed[0].widthPt)).toBe(595);
  });
});
