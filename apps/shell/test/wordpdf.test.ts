import { describe, expect, it } from "vitest";
import { PDFDocument, PDFName, PDFDict } from "pdf-lib";
import { fillTemplate, overlayHtml, planPages, renderSectionedPdf, type PdfSection } from "../src/main/wordpdf";
import { needsPdfPrint, printDpi, printPagesHtml } from "../src/renderer/printPdf";

const sec = (o: Partial<PdfSection> = {}): PdfSection => ({
  html: "<p>x</p>",
  widthPt: 595.3,
  heightPt: 841.9,
  marginLeftPt: 85,
  marginRightPt: 56.7,
  headerPt: 35,
  footerPt: 35,
  titlePg: false,
  header: { default: '<div>Đầu <span class="pageNumber"></span>/<span class="totalPages"></span></div>' },
  footer: {},
  ...o,
});

describe("lập kế hoạch trang PDF Word theo section (DOC-05)", () => {
  it("trang → section, số trang, loại đầu trang (trang đầu riêng, chẵn/lẻ)", () => {
    const { pages, total } = planPages([3, 2], [{ titlePg: true }, { titlePg: false }], true);
    expect(total).toBe(5);
    expect(pages.map((p) => [p.section, p.local, p.number, p.variant])).toEqual([
      [0, 0, 1, "first"],
      [0, 1, 2, "even"],
      [0, 2, 3, "default"],
      [1, 0, 4, "even"],
      [1, 1, 5, "default"],
    ]);
  });

  it("đánh số lại và định dạng La Mã của section sau", () => {
    const { pages } = planPages([2, 2], [{ titlePg: false }, { titlePg: true, numStart: 1, numFmt: "lowerRoman" }], false);
    expect(pages.map((p) => p.label)).toEqual(["1", "2", "i", "ii"]);
    expect(pages[2].variant).toBe("first");
  });

  it("section bắt đầu trang lẻ: chèn một trang trắng mang đầu trang section trước", () => {
    const { pages, total } = planPages([1, 1], [{ titlePg: false }, { titlePg: false, start: "oddPage" }], false);
    expect(total).toBe(3);
    expect(pages.map((p) => [p.section, p.local, p.number])).toEqual([
      [0, 0, 1],
      [0, -1, 2],
      [1, 0, 3],
    ]);
    // Đã đúng chẵn/lẻ → không chèn.
    expect(planPages([2, 1], [{ titlePg: false }, { titlePg: false, start: "oddPage" }], false).total).toBe(3);
  });

  it("điền số trang vào mẫu, không đụng chữ khác", () => {
    expect(fillTemplate('<b>Trang <span class="pageNumber"></span> / <span class="totalPages"></span></b>', "iv", 12)).toBe("<b>Trang <span>iv</span> / <span>12</span></b>");
  });

  it("HTML lớp phủ: khổ trang của section, đầu trang theo lề, trang cuối không ngắt thêm", () => {
    const s = sec({ widthPt: 841.9, heightPt: 595.3 });
    const html = overlayHtml(s, planPages([2], [s], false).pages, 2);
    expect(html).toContain("@page{size:841.90pt 595.30pt;margin:0}");
    expect(html).toContain("left:85.00pt;right:56.70pt");
    expect(html).toContain("Đầu <span>1</span>/<span>2</span>");
    expect(html.match(/break-after:page/g)).toHaveLength(1);
    expect(html).toContain("default-src 'none'");
  });
});

/** Bộ dựng giả: tạo PDF đúng khổ, số trang theo số đoạn `<p>` (nội dung) hoặc số `.pg` (lớp phủ). */
async function fakeRender(html: string, size: { widthPt: number; heightPt: number }): Promise<Uint8Array> {
  const d = await PDFDocument.create();
  const n = (html.match(/class="pg"/g) ?? html.match(/<p>/g) ?? ["x"]).length;
  for (let i = 0; i < n; i++) d.addPage([size.widthPt, size.heightPt]).drawRectangle({ x: 10, y: 10, width: 5, height: 5 });
  return d.save();
}

describe("ghép PDF nhiều section", () => {
  it("mỗi trang đúng khổ section, có lớp phủ đầu trang; section không đầu/chân trang không phủ", async () => {
    const a = sec({ html: "<p>1</p><p>2</p>", titlePg: true, header: { first: "<div>Bìa</div>", default: "<div>A</div>" } });
    const b = sec({ html: "<p>3</p>", widthPt: 841.9, heightPt: 595.3, header: {}, footer: {} });
    const out = await PDFDocument.load(await renderSectionedPdf([a, b], false, fakeRender));
    expect(out.getPageCount()).toBe(3);
    const sizes = out.getPages().map((p) => [Math.round(p.getWidth()), Math.round(p.getHeight())]);
    expect(sizes).toEqual([
      [595, 842],
      [595, 842],
      [842, 595],
    ]);
    const xobjs = out.getPages().map((p) => {
      const res = p.node.Resources();
      const xo = res?.lookup(PDFName.of("XObject"));
      return xo instanceof PDFDict ? xo.keys().length : 0;
    });
    expect(xobjs).toEqual([1, 1, 0]);
  });
});

describe("in qua PDF (ảnh từng trang)", () => {
  it("khổ trang theo từng trang bằng @page có tên; trang cuối không ngắt", () => {
    const html = printPagesHtml([
      { src: "data:image/jpeg;base64,AA", widthPt: 595.3, heightPt: 841.9 },
      { src: "data:image/jpeg;base64,AA", widthPt: 841.9, heightPt: 595.3 },
      { src: "data:image/jpeg;base64,AA", widthPt: 595.3, heightPt: 841.9 },
    ]);
    expect(html).toContain("@page k0{size:595.30pt 841.90pt;margin:0}");
    expect(html).toContain("@page k1{size:841.90pt 595.30pt;margin:0}");
    expect(html.match(/page:k0/g)).toHaveLength(2);
    expect(html.match(/break-after:page/g)).toHaveLength(2);
    expect(html).toContain("img-src data:");
  });

  it("chỉ in qua PDF khi cần (nhiều section hoặc có đầu/chân trang); mật độ ảnh giảm theo độ dài", () => {
    expect(needsPdfPrint({ sections: [{ header: {}, footer: {} }] })).toBe(false);
    expect(needsPdfPrint({ sections: [{ header: { default: "<div>x</div>" }, footer: {} }] })).toBe(true);
    expect(needsPdfPrint({ sections: [{ header: {}, footer: {} }, { header: {}, footer: {} }] })).toBe(true);
    expect([printDpi(10), printDpi(100), printDpi(400)]).toEqual([200, 150, 110]);
  });
});
