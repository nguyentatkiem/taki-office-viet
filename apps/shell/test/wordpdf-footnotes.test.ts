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

describe("tách theo dòng / chú thích dài", () => {
  const M = "https://taki.invalid/";
  it("tách đoạn trước từ thứ n: đóng/mở lại thẻ nội tuyến, dấu đầu/cuối và mã khối mới", async () => {
    const { markBlocks, splitBlockAt } = await import("../src/main/wordpdf");
    const { html } = markBlocks('<body><p style="text-align: justify">Một hai <b>ba bốn <i>năm</i></b> sáu</p><p>Khác</p></body>');
    const out = splitBlockAt(html, 0, 3, 7)!;
    expect(out).toContain('<p data-tkb="0" style="text-align: justify" class="tk-split1">');
    // Phần 1 kết thúc bằng dấu cuối khối 0 sau khi đóng <b>; phần 2 mở lại <b> và có dấu đầu khối 7.
    expect(out).toMatch(new RegExp(`Một hai <b>ba </b><a class="tkm-e" href="${M}e/0"></a></p><p data-tkb="7"[^>]*class="tk-split2"[^>]*><a class="tkm-s" href="${M}s/7"></a><b>bốn <i>năm</i></b> sáu<a class="tkm-e" href="${M}e/7"></a></p>`));
    expect(out).toContain("<p data-tkb=\"1\"");
    expect(splitBlockAt(html, 0, 0, 8)).toBeNull();
    // Không tách bên trong liên kết.
    const { html: h2 } = markBlocks('<body><p>Trước <a href="https://vidu.example">liên kết dài</a> sau đó</p></body>');
    expect(splitBlockAt(h2, 0, 1, 9)).not.toBeNull();
  });
  it("chú thích nhiều đoạn quá chỗ: phần đầu ở trang tham chiếu, phần sau nối tiếp trang sau", () => {
    const long: PageNote = { id: "1", label: "1", paras: Array.from({ length: 6 }, (_, k) => `Đoạn ${k + 1} của chú thích dài.`) };
    const pages = assignNotes([long, note("2")], new Map([["1", 0], ["2", 1]]), 2, [60, 200], (n) => n.heightPt ?? (n.id === "1" ? 120 : 20));
    expect(pages[0].length).toBe(1);
    expect(pages[0][0].cont).toBeFalsy();
    expect(pages[0][0].paras.length).toBeGreaterThan(0);
    expect(pages[1][0].cont).toBe(true);
    expect(pages[0][0].paras.length + pages[1][0].paras.length).toBe(6);
    expect(pages[1][1].id).toBe("2");
  });
  it("tách đoạn giữ đủ chữ (không mất/lặp) với mọi n", async () => {
    const { markBlocks, splitBlockAt } = await import("../src/main/wordpdf");
    const { html } = markBlocks('<body><p style="text-align: justify">Một hai <b>ba bốn <i>năm</i></b> sáu <span style="color:red">bảy tám</span> chín<br>mười</p></body>');
    const strip = (h: string) => h.replace(/<[^>]*>/g, "");
    let tried = 0;
    for (let n = 1; n < 10; n++) {
      const out = splitBlockAt(html, 0, n, 9);
      if (!out) continue;
      tried++;
      expect(strip(out)).toBe(strip(html));
    }
    expect(tried).toBeGreaterThan(5);
  });
  it("thuộc tính chứa '>' (img alt): không đếm từ/không tách bên trong thẻ", async () => {
    const { markBlocks, splitBlockAt } = await import("../src/main/wordpdf");
    const img = '<img alt="x > yyy" src="data:image/png;base64,AAAA">';
    const { html } = markBlocks(`<body><p title="a > b">aaa bbb ${img} ccc ddd eee</p></body>`);
    expect(html).toContain('<p data-tkb="0" title="a > b">');
    for (let n = 1; n < 5; n++) expect(splitBlockAt(html, 0, n, 9)!).toContain(img);
    expect(splitBlockAt(html, 0, 5, 9)).toBeNull();
    const two = splitBlockAt(html, 0, 2, 9)!;
    expect(two).toContain(`aaa bbb ${img} <a class="tkm-e" href="https://taki.invalid/e/0"></a></p>`);
    expect(two).toContain('<a class="tkm-s" href="https://taki.invalid/s/9"></a>ccc ddd');
  });
  it("chú thích dài có định dạng: tách theo khối, giữ HTML (in nghiêng/đậm), dùng chiều cao đo từng khối", async () => {
    const { splitNote, noteBlocks } = await import("../src/main/wordpdf");
    const n: PageNote = { id: "1", label: "1", paras: ["Đoạn một dài.", "", "Đoạn hai.", "Đoạn ba."], html: '<div><sup class="tk-fnlabel"></sup> <i>Đoạn một dài.</i></div><div></div><div><b>Đoạn hai.</b></div><div>Đoạn ba.</div>' };
    expect(noteBlocks(n)).toHaveLength(3);
    const parts = splitNote({ ...n, blockPt: [12, 12, 12] }, 36, 25)!;
    expect(parts[0].html).toBe('<div><sup class="tk-fnlabel"></sup> <i>Đoạn một dài.</i></div><div><b>Đoạn hai.</b></div>');
    expect(parts[0].heightPt).toBe(24);
    expect(parts[1]).toMatchObject({ cont: true, html: "<div>Đoạn ba.</div>", paras: ["Đoạn ba."] });
    // Chữ thuần (không html) vẫn tách theo đoạn.
    expect(splitNote({ id: "2", label: "2", paras: ["a", "b", "c"] }, 30, 15)).not.toBeNull();
  });
  it("assignNotes có tách: mỗi đoạn xuất hiện đúng một lần, giữ thứ tự", () => {
    const mk = (id: string, k: number): PageNote => ({ id, label: id, paras: Array.from({ length: k }, (_, i) => `p${i} `.repeat(30)) });
    const notes = [mk("1", 8), mk("2", 1), mk("3", 6), mk("4", 1)];
    const pages = assignNotes(notes, new Map([["1", 0], ["2", 0], ["3", 1], ["4", 1]]), 2, [80, 80], (n) => n.heightPt ?? n.paras.length * 20, 700);
    expect(pages.flat().reduce((a, x) => a + x.paras.length, 0)).toBe(16);
    expect(pages.flat().filter((x) => !x.cont).map((x) => x.id)).toEqual(["1", "2", "3", "4"]);
  });
});
