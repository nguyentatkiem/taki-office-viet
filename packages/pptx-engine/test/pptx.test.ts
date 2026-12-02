import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { loadPptx, newDeck, pptxSummary, pptxToText, savePptx, type Shape } from "../src/index";
import { parseXml, serializeXml } from "../src/xml";

const PNG = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

async function twoSlideDeck() {
  const base = await newDeck({ title: "Báo cáo tuần" });
  const { deck, handle } = await loadPptx(base);
  // thêm slide thứ 2 (mới) rồi lưu để có deck 2 slide thật
  deck.slides.push({ key: "s2", path: null, hidden: false, shapes: [{ id: "new-1", kind: "text", name: "", x: 914400, y: 914400, w: 4000000, h: 800000, rot: 0, editable: true, paragraphs: [{ runs: [{ text: "Slide hai" }] }] }] });
  return savePptx(deck, handle);
}

describe("xml", () => {
  it("vòng parse/serialize giữ nguyên byte", () => {
    const src = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<a:x xmlns:a="u" b='1'><a:t>A &amp; B</a:t><!-- c --><a:e/></a:x>`;
    const out = serializeXml(parseXml(src));
    expect(out).toBe(src.replace("b='1'", 'b="1"'));
  });
});

describe("pptx-engine", () => {
  it("deck mới 16:9 đọc lại được", async () => {
    const bytes = await newDeck();
    const { deck } = await loadPptx(bytes);
    expect(deck.size.cx / deck.size.cy).toBeCloseTo(16 / 9, 2);
    expect(deck.slides).toHaveLength(1);
    expect(deck.slides[0].shapes.length).toBeGreaterThanOrEqual(2);
  });

  it("sửa chữ tiếng Việt, di chuyển, thêm text box, thêm ảnh", async () => {
    const bytes = await newDeck();
    const { deck, handle } = await loadPptx(bytes);
    const title = deck.slides[0].shapes[0];
    title.paragraphs = [{ align: "ctr", lineSpacing: 1.5, spaceAfter: 6, runs: [{ text: "Doanh thu Quý 3 — Đà Nẵng & Hà Nội", b: true, sz: 36, color: "C2541B", font: "Arial", strike: false }] }];
    title.x += 914400;
    title.rot = 15;
    deck.slides[0].shapes.push({ id: "n-text", kind: "text", name: "", x: 100000, y: 200000, w: 3000000, h: 600000, rot: 0, editable: true, paragraphs: [{ runs: [{ text: "Ghi chú <mới>", i: true, highlight: "FFFF00" }] }, { bullet: true, runs: [{ text: "Gạch đầu dòng" }] }] });
    deck.slides[0].shapes.push({ id: "n-rect", kind: "rect", name: "", x: 0, y: 0, w: 500000, h: 500000, rot: 0, editable: true, fill: "FF0000", line: null });
    deck.slides[0].shapes.push({ id: "n-img", kind: "image", name: "", x: 10, y: 10, w: 914400, h: 914400, rot: 0, editable: true, image: { dataUri: PNG } });
    const out = await savePptx(deck, handle);
    const re = await loadPptx(out);
    const shapes = re.deck.slides[0].shapes;
    const t = shapes.find((s) => s.paragraphs?.[0]?.runs[0]?.text.startsWith("Doanh thu"))!;
    expect(t.paragraphs![0].runs[0]).toMatchObject({ b: true, sz: 36, color: "C2541B", font: "Arial" });
    expect(t.paragraphs![0]).toMatchObject({ align: "ctr", lineSpacing: 1.5, spaceAfter: 6 });
    expect(t.x).toBe(title.x);
    expect(t.rot).toBe(15);
    const nt = shapes.find((s) => s.paragraphs?.[0]?.runs[0]?.text === "Ghi chú <mới>")!;
    expect(nt.paragraphs![0].runs[0]).toMatchObject({ i: true, highlight: "FFFF00" });
    expect(nt.paragraphs![1].bullet).toBe(true);
    expect(shapes.find((s) => s.kind === "rect")?.fill).toBe("FF0000");
    const img = shapes.find((s) => s.kind === "image")!;
    expect(img.image?.dataUri.startsWith("data:image/png;base64,")).toBe(true);
    const zip = await JSZip.loadAsync(out);
    const ct = await zip.file("[Content_Types].xml")!.async("string");
    expect(ct).toContain('Extension="png"');
  });

  it("nhân bản, đổi thứ tự, xóa, ẩn slide; slide không sửa giữ nguyên byte và ID", async () => {
    const two = await twoSlideDeck();
    const z0 = await JSZip.loadAsync(two);
    const { deck, handle } = await loadPptx(two);
    expect(deck.slides).toHaveLength(2);
    const [s1, s2] = deck.slides;
    const s2xml = await z0.file(s2.path!)!.async("string");
    const presIdsBefore = (await z0.file("ppt/presentation.xml")!.async("string")).match(/<p:sldId [^>]+>/g)!;
    // nhân bản s1, đặt cuối; ẩn bản sao; giữ s2 nguyên
    const dup = JSON.parse(JSON.stringify(s1));
    dup.key = "dup";
    dup.path = null;
    dup.source = s1.path;
    dup.hidden = true;
    dup.shapes[0].paragraphs = [{ runs: [{ text: "Bản sao" }] }];
    deck.slides = [s2, s1, dup];
    const out = await savePptx(deck, handle);
    const z1 = await JSZip.loadAsync(out);
    expect(await z1.file(s2.path!)!.async("string")).toBe(s2xml);
    const presAfter = (await z1.file("ppt/presentation.xml")!.async("string")).match(/<p:sldId [^>]+>/g)!;
    expect(presAfter[0]).toBe(presIdsBefore[1]);
    expect(presAfter[1]).toBe(presIdsBefore[0]);
    const re = await loadPptx(out);
    expect(re.deck.slides.map((s) => s.hidden)).toEqual([false, false, true]);
    expect(re.deck.slides[2].shapes[0].paragraphs![0].runs[0].text).toBe("Bản sao");
    expect(re.deck.slides[1].shapes[0].paragraphs![0].runs[0].text).toBe("Báo cáo tuần");
    // xóa slide đầu
    re.deck.slides.splice(0, 1);
    const out2 = await savePptx(re.deck, re.handle);
    const z2 = await JSZip.loadAsync(out2);
    expect(z2.file(s2.path!)).toBeNull();
    const ct = await z2.file("[Content_Types].xml")!.async("string");
    expect(ct).not.toContain(`/${s2.path}"`);
    for (const m of ct.matchAll(/PartName="\/([^"]+)"/g)) expect(z2.file(m[1]), m[1]).not.toBeNull();
    const re2 = await loadPptx(out2);
    expect(re2.deck.slides).toHaveLength(2);
    expect((await pptxSummary(out2)).hiddenCount).toBe(1);
  });

  it("lưu lặp lại là idempotent và xóa shape", async () => {
    const bytes = await newDeck();
    const { deck, handle } = await loadPptx(bytes);
    deck.slides[0].shapes = deck.slides[0].shapes.slice(1) as Shape[];
    const a = await loadPptx(await savePptx(deck, handle));
    const b = await loadPptx(await savePptx(deck, handle));
    expect(a.deck.slides[0].shapes.length).toBe(1);
    expect(b.deck.slides[0].shapes.length).toBe(1);
  });

  it("pptxToText", async () => {
    const t = await pptxToText(await twoSlideDeck());
    expect(t).toContain("--- Slide 2 ---");
    expect(t).toContain("Slide hai");
  });
});

describe("tên đối tượng", () => {
  it("deck mới có ô Tiêu đề/Phụ đề và tên được giữ sau khi lưu", async () => {
    const { loadPptx, newDeck, savePptx } = await import("../src/index");
    const a = await loadPptx(await newDeck());
    expect(a.deck.slides[0].shapes.map((s) => s.name)).toEqual(["Tiêu đề", "Phụ đề"]);
    a.deck.slides[0].shapes[1].name = "Phụ đề chính";
    const b = await loadPptx(await savePptx(a.deck, a.handle));
    expect(b.deck.slides[0].shapes[1].name).toBe("Phụ đề chính");
  });
});
