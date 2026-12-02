import JSZip from "jszip";
import PptxGenJS from "pptxgenjs";
import { describe, expect, it } from "vitest";
import { loadPptx, savePptx } from "../src/index";
import type { Slide } from "../src/model";

const PNG = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

async function fixture(): Promise<Uint8Array> {
  const Ctor = ((PptxGenJS as unknown as { default?: typeof PptxGenJS }).default ?? PptxGenJS) as typeof PptxGenJS;
  const p = new Ctor();
  p.layout = "LAYOUT_WIDE";
  const s1 = p.addSlide();
  s1.addText("Xin chào", { x: 1, y: 1, w: 5, h: 1 });
  s1.addImage({ data: PNG, x: 6, y: 1, w: 1, h: 1 });
  const s2 = p.addSlide();
  s2.addText("Slide hai", { x: 1, y: 1, w: 5, h: 1 });
  s2.addNotes("Ghi chú người thuyết trình");
  s2.addChart(p.ChartType.bar, [{ name: "A", labels: ["x", "y"], values: [1, 2] }], { x: 1, y: 2, w: 5, h: 3 });
  p.addSlide().addText("Slide ba", { x: 1, y: 1, w: 5, h: 1 });
  const out = (await p.write({ outputType: "uint8array" })) as Uint8Array;
  return out instanceof Uint8Array ? out : new Uint8Array(out);
}

async function mutate(src: Uint8Array, part: string, fn: (s: string) => string) {
  const z = await JSZip.loadAsync(src);
  z.file(part, fn(await z.file(part)!.async("string")));
  return new Uint8Array(await z.generateAsync({ type: "uint8array" }));
}
const read = async (b: Uint8Array, part: string) => (await JSZip.loadAsync(b)).file(part)?.async("string");
const dup = (s: Slide): Slide => ({ ...structuredClone(s), key: s.key + "-copy", path: null, source: s.path ?? undefined } as Slide);

describe("PPTX hồi quy sau review", () => {
  it("#2 shape trùng cNvPr id không bị mất khi lưu", async () => {
    const src = await mutate(await fixture(), "ppt/slides/slide1.xml", (s) => s.replace(/(<p:pic>[\s\S]*?<p:cNvPr id=")\d+/, "$12"));
    const { deck, handle } = await loadPptx(src);
    const ids = deck.slides[0].shapes.map((s) => s.id);
    expect(new Set(ids).size).toBe(ids.length);
    deck.slides[0].shapes.find((s) => s.kind === "text")!.x += 100000;
    const xml = (await read(await savePptx(deck, handle), "ppt/slides/slide1.xml"))!;
    expect((xml.match(/<p:sp>/g) ?? []).length).toBe(1);
    expect((xml.match(/<p:pic>/g) ?? []).length).toBe(1);
  });

  it("#3 p:contentPart được giữ trên slide (kể cả khi sửa)", async () => {
    const src = await mutate(await fixture(), "ppt/slides/slide1.xml", (s) => s.replace("</p:spTree>", '<p:contentPart r:id="rId99"/></p:spTree>'));
    const { deck, handle } = await loadPptx(src);
    deck.slides[0].shapes.reverse();
    const xml = (await read(await savePptx(deck, handle), "ppt/slides/slide1.xml"))!;
    expect(xml).toContain("p:contentPart");
  });

  it("#4 p14:sectionLst được cập nhật khi xóa/thêm slide", async () => {
    const base = await fixture();
    const pres = (await read(base, "ppt/presentation.xml"))!;
    const ids = [...pres.matchAll(/<p:sldId id="(\d+)"/g)].map((m) => m[1]);
    const sec = `<p:extLst><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"><p14:section name="A" id="{A}"><p14:sldIdLst>${ids.map((i) => `<p14:sldId id="${i}"/>`).join("")}</p14:sldIdLst></p14:section></p14:sectionLst></p:ext></p:extLst>`;
    const src = await mutate(base, "ppt/presentation.xml", (s) => (s.includes("<p:extLst>") ? s.replace(/<p:extLst>[\s\S]*<\/p:extLst>/, sec) : s.replace("</p:presentation>", sec + "</p:presentation>")));
    const { deck, handle } = await loadPptx(src);
    deck.slides.splice(2, 1); // xóa slide 3
    deck.slides.splice(1, 0, dup(deck.slides[0])); // thêm bản sao sau slide 1
    const out = await savePptx(deck, handle);
    const x = (await read(out, "ppt/presentation.xml"))!;
    const order = [...x.matchAll(/<p:sldId id="(\d+)"/g)].map((m) => m[1]);
    const inSec = [...x.matchAll(/<p14:sldId id="(\d+)"/g)].map((m) => m[1]);
    expect(inSec).toEqual(order);
  });

  it("#6 ký tự điều khiển không làm hỏng XML; \\v thành ngắt dòng", async () => {
    const { deck, handle } = await loadPptx(await fixture());
    const t = deck.slides[0].shapes.find((s) => s.kind === "text")!;
    t.paragraphs = [{ runs: [{ text: "Dòng 1\u000bDòng 2\u0007!" }] }];
    const xml = (await read(await savePptx(deck, handle), "ppt/slides/slide1.xml"))!;
    expect(xml).not.toMatch(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/);
    expect(xml).toContain("<a:br>");
    const again = await loadPptx(await savePptx(deck, handle));
    expect(again.deck.slides[0].shapes.find((s) => s.kind === "text")!.paragraphs![0].runs.map((r) => r.text).join("")).toBe("Dòng 1\nDòng 2!");
  });

  it("#7 b=0/i=0/u=none được giữ sau khi sửa chữ", async () => {
    const src = await mutate(await fixture(), "ppt/slides/slide1.xml", (s) => s.replace(/<a:rPr lang="[^"]+"/, (m) => `${m} b="0" i="0" u="none"`));
    const { deck, handle } = await loadPptx(src);
    const t = deck.slides[0].shapes.find((s) => s.kind === "text")!;
    expect(t.paragraphs![0].runs[0]).toMatchObject({ b: false, i: false, u: false });
    t.paragraphs![0].runs[0].text += "!";
    const xml = (await read(await savePptx(deck, handle), "ppt/slides/slide1.xml"))!;
    const rPr = xml.match(/<a:rPr[^>]*>/)![0];
    expect(rPr).toContain('b="0"');
    expect(rPr).toContain('i="0"');
    expect(rPr).toContain('u="none"');
  });

  it("#10 nhân bản slide giữ ghi chú; biểu đồ được sao chép riêng", async () => {
    const { deck, handle } = await loadPptx(await fixture());
    deck.slides.push(dup(deck.slides[1]));
    const out = await savePptx(deck, handle);
    const z = await JSZip.loadAsync(out);
    const rels = await z.file("ppt/slides/_rels/slide4.xml.rels")!.async("string");
    const notesTarget = /notesSlide"\s+Target="([^"]+)"|Target="([^"]+)"[^>]*notesSlide"/.exec(rels);
    expect(rels).toMatch(/notesSlide/);
    const notesPath = "ppt/" + (notesTarget?.[1] ?? notesTarget?.[2] ?? "").replace("../", "");
    expect(z.file(notesPath)).toBeTruthy();
    expect(notesPath).not.toBe("ppt/notesSlides/notesSlide2.xml");
    const nrels = await z.file(notesPath.replace(/([^/]+)$/, "_rels/$1.rels"))!.async("string");
    expect(nrels).toContain("slide4.xml");
    const srcRels = await z.file("ppt/slides/_rels/slide2.xml.rels")!.async("string");
    const chartOf = (r: string) => /Target="([^"]*chart[^"]*)"/.exec(r)?.[1];
    expect(chartOf(rels)).toBeTruthy();
    expect(chartOf(rels)).not.toBe(chartOf(srcRels));
    const ct = await z.file("[Content_Types].xml")!.async("string");
    expect(ct).toContain(notesPath.replace("ppt/", "/ppt/"));
    const re = await loadPptx(out);
    expect(re.deck.slides[3].notesText).toContain("Ghi chú người thuyết trình");
  });
});

describe("Content_Types", () => {
  it("không còn override cho part không tồn tại sau khi lưu", async () => {
    const { deck, handle } = await loadPptx(await fixture());
    const z = await JSZip.loadAsync(await savePptx(deck, handle));
    const ct = await z.file("[Content_Types].xml")!.async("string");
    for (const m of ct.matchAll(/PartName="\/([^"]+)"/g)) expect(z.file(m[1]), m[1]).toBeTruthy();
  });
});
