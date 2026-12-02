/** Chú thích cuối trang ở chân trang chứa tham chiếu (lập kế hoạch + gỡ liên kết đánh dấu) — không cần Chromium. */
import { describe, expect, it } from "vitest";
import { PDFArray, PDFDocument, PDFName, PDFString } from "pdf-lib";
import { assignNotes, FOOTNOTE_LINK, footnotePages, noteHeightPt, renderSectionedPdf, stripFootnoteLinks, type PageNote, type PdfSection } from "../src/main/wordpdf";

/** PDF giả: mỗi tham chiếu (liên kết) đặt ở trang `perPage` tham chiếu một trang; có thêm một liên kết thường. */
async function fakePdf(ids: string[], perPage: number, pages: number): Promise<Uint8Array> {
  const doc = await PDFDocument.create();
  for (let i = 0; i < pages; i++) doc.addPage([595, 842]).drawRectangle({ x: 10, y: 10, width: 5, height: 5 });
  ids.forEach((id, k) => {
    const page = doc.getPage(Math.min(pages - 1, Math.floor(k / perPage)));
    const link = doc.context.obj({ Type: "Annot", Subtype: "Link", Rect: [10, 10, 20, 20], A: { S: "URI", URI: PDFString.of(FOOTNOTE_LINK + id) } });
    const other = doc.context.obj({ Type: "Annot", Subtype: "Link", Rect: [30, 30, 40, 40], A: { S: "URI", URI: PDFString.of("https://vidu.example") } });
    let arr = page.node.lookup(PDFName.of("Annots")) as PDFArray | undefined;
    if (!arr) {
      arr = PDFArray.withContext(doc.context);
      arr.push(doc.context.register(other));
      page.node.set(PDFName.of("Annots"), arr);
    }
    arr.push(doc.context.register(link));
  });
  return doc.save();
}

const note = (id: string, text = "Chú thích ngắn."): PageNote => ({ id, label: id, paras: [text] });

describe("chú thích cuối trang", () => {
  it("đọc trang của từng tham chiếu và gỡ liên kết đánh dấu", async () => {
    const doc = await PDFDocument.load(await fakePdf(["1", "2", "3"], 2, 3));
    expect([...footnotePages(doc)]).toEqual([
      ["1", 0],
      ["2", 0],
      ["3", 1],
    ]);
    stripFootnoteLinks(doc);
    expect(footnotePages(doc).size).toBe(0);
  });

  it("xếp chú thích theo trang; quá chỗ thì chuyển sang trang sau", () => {
    const long = note("2", "x".repeat(2000));
    const h = (n: PageNote) => noteHeightPt(n, 450);
    const pages = assignNotes([note("1"), long, note("3")], new Map([["1", 0], ["2", 0], ["3", 0]]), 3, [40, 400, 40], h, 700);
    expect(pages[0].map((n) => n.id)).toEqual(["1"]);
    expect(pages[1].map((n) => n.id)).toEqual(["2", "3"]);
    expect(pages[2]).toEqual([]);
    expect(noteHeightPt(long, 450)).toBeGreaterThan(noteHeightPt(note("1"), 450) * 10);
    // Trang cuối hết chỗ: thêm trang nối tiếp, không mất chú thích, giữ thứ tự.
    const tail = assignNotes([note("1"), long, note("3")], new Map([["1", 0], ["2", 0], ["3", 0]]), 1, [40], h, 700);
    expect(tail.map((p) => p.map((n) => n.id))).toEqual([["1"], ["2", "3"]]);
  });

  it("dựng: dành chỗ chân trang, lớp phủ in đúng chú thích ở đúng trang, đánh số lại mỗi trang", async () => {
    const html = `<html><head></head><body>${["1", "2", "3"].map((id) => `<a class="dx-fnl" href="${FOOTNOTE_LINK}${id}"><sup class="dx-noteref" data-fn="${id}">${id}</sup></a>`).join("")}</body></html>`;
    const sec: PdfSection = {
      html,
      widthPt: 595,
      heightPt: 842,
      marginLeftPt: 72,
      marginRightPt: 72,
      marginTopPt: 72,
      marginBottomPt: 56,
      headerPt: 30,
      footerPt: 30,
      titlePg: false,
      header: {},
      footer: {},
      footnotes: [note("1", "Chú thích An."), note("2", "Chú thích Bình."), note("3", "Chú thích Chi.")],
      footnoteRestartPage: true,
    };
    const overlays: string[] = [];
    const bodies: string[] = [];
    const render = async (h: string) => {
      if (h.includes('class="pg"')) {
        overlays.push(h);
        const d = await PDFDocument.create();
        for (let i = 0; i < (h.match(/class="pg"/g) ?? []).length; i++) d.addPage([595, 842]).drawRectangle({ x: 1, y: 1, width: 2, height: 2 });
        return d.save();
      }
      if (h.includes('class="dx-fnl"')) bodies.push(h);
      return fakePdf(["1", "2", "3"], 2, 2);
    };
    const out = await PDFDocument.load(await renderSectionedPdf([sec], false, render));
    expect(out.getPageCount()).toBe(2);
    // Lề dưới được nới (dành chỗ chú thích).
    expect(bodies[0]).toMatch(/@page\{margin-bottom:\d+\.\d+pt\}/);
    const ov = overlays[0];
    const pages = ov.split('class="pg"').slice(1);
    expect(pages[0]).toContain("Chú thích An.");
    expect(pages[0]).toContain("Chú thích Bình.");
    expect(pages[0]).not.toContain("Chú thích Chi.");
    expect(pages[1]).toContain("Chú thích Chi.");
    // Đánh số lại mỗi trang: chú thích Chi là số 1 của trang 2, tham chiếu trong thân cũng đổi theo.
    expect(pages[1]).toContain("<sup>1</sup> Chú thích Chi.");
    expect(bodies[bodies.length - 1]).toContain('data-fn="3">1</sup>');
    // Bản cuối không còn liên kết đánh dấu.
    expect(footnotePages(out).size).toBe(0);
  });
});
