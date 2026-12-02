import JSZip from "jszip";
import PptxGenJS from "pptxgenjs";
import { describe, expect, it } from "vitest";
import { loadPptx, savePptx, THEME_PRESETS } from "../src/index";
import type { Slide } from "../src/model";

/** Bản trình bày hư cấu: slide 1 có biểu đồ + ghi chú, slide 2 có biểu đồ, slide 3 chữ. */
async function fixture(): Promise<Uint8Array> {
  const Ctor = ((PptxGenJS as unknown as { default?: typeof PptxGenJS }).default ?? PptxGenJS) as typeof PptxGenJS;
  const p = new Ctor();
  p.layout = "LAYOUT_WIDE";
  const s1 = p.addSlide();
  s1.addText("Doanh thu", { x: 1, y: 0.5, w: 5, h: 1 });
  s1.addChart(p.ChartType.bar, [{ name: "Năm", labels: ["Q1", "Q2"], values: [1, 2] }], { x: 1, y: 2, w: 5, h: 3 });
  s1.addNotes("Ghi chú gốc");
  const s2 = p.addSlide();
  s2.addChart(p.ChartType.line, [{ name: "B", labels: ["x", "y"], values: [3, 4] }], { x: 1, y: 2, w: 5, h: 3 });
  p.addSlide().addText("Slide ba", { x: 1, y: 1, w: 5, h: 1 });
  const out = (await p.write({ outputType: "uint8array" })) as Uint8Array;
  return out instanceof Uint8Array ? out : new Uint8Array(out);
}
const zipOf = (b: Uint8Array) => JSZip.loadAsync(b);
const dup = (s: Slide): Slide => ({ ...structuredClone(s), key: s.key + "-copy", path: null, source: s.path ?? undefined } as Slide);
async function chartOfSlide(z: JSZip, slide: string): Promise<string> {
  const rels = await z.file(slide.replace("slides/", "slides/_rels/") + ".rels")!.async("string");
  const t = /Type="[^"]*\/chart" Target="[^"]*charts\/([^"]+)"/.exec(rels) ?? /Target="[^"]*charts\/([^"]+)"[^>]*Type="[^"]*\/chart"/.exec(rels);
  return z.file(`ppt/charts/${t![1]}`)!.async("string");
}
async function slidePaths(z: JSZip): Promise<string[]> {
  const pres = await z.file("ppt/presentation.xml")!.async("string");
  const rels = await z.file("ppt/_rels/presentation.xml.rels")!.async("string");
  return [...pres.matchAll(/<p:sldId [^>]*r:id="([^"]+)"/g)].map((m) => "ppt/" + new RegExp(`Id="${m[1]}"[^>]*Target="/?(?:ppt/)?([^"]+)"`).exec(rels)![1]);
}

describe("review X2 — pptx-engine", () => {
  it("#1 nhân bản slide rồi sửa biểu đồ/ghi chú của slide gốc: bản sao giữ nội dung gốc", async () => {
    const { deck, handle } = await loadPptx(await fixture());
    deck.slides.splice(1, 0, dup(deck.slides[0]));
    const ch = deck.slides[0].shapes.find((s) => s.kind === "chart")!;
    ch.chart = { ...ch.chart!, categories: ["Q1", "Q2"], series: [{ name: "Sửa", values: [7, 8] }] };
    deck.slides[0].notesText = "Ghi chú đã sửa";
    const out = await savePptx(deck, handle);
    const z = await zipOf(out);
    const [p0, p1] = await slidePaths(z);
    expect(await chartOfSlide(z, p0)).toContain("Sửa");
    const copyChart = await chartOfSlide(z, p1);
    expect(copyChart).toContain("Năm");
    expect(copyChart).not.toContain("Sửa");
    const again = await loadPptx(out);
    expect(again.deck.slides[0].notesText).toBe("Ghi chú đã sửa");
    expect(again.deck.slides[1].notesText).toBe("Ghi chú gốc");
    expect(again.deck.slides[1].shapes.find((s) => s.kind === "chart")!.chart!.series[0].values).toEqual([1, 2]);
  });

  it("xóa slide: chart part + workbook nhúng mồ côi bị bỏ, phần còn dùng được giữ", async () => {
    const src = await fixture();
    const z0 = await zipOf(src);
    const charts0 = Object.keys(z0.files).filter((n) => /^ppt\/charts\/chart\d+\.xml$/.test(n));
    const emb0 = Object.keys(z0.files).filter((n) => /^ppt\/embeddings\//.test(n) && !z0.files[n].dir);
    expect(charts0.length).toBe(2);
    const { deck, handle } = await loadPptx(src);
    deck.slides.splice(1, 1); // xóa slide có biểu đồ đường
    const z = await zipOf(await savePptx(deck, handle));
    const charts = Object.keys(z.files).filter((n) => /^ppt\/charts\/chart\d+\.xml$/.test(n));
    const emb = Object.keys(z.files).filter((n) => /^ppt\/embeddings\//.test(n) && !z.files[n].dir);
    expect(charts.length).toBe(1);
    expect(emb.length).toBe(emb0.length - 1);
    const ct = await z.file("[Content_Types].xml")!.async("string");
    for (const n of charts0.filter((c) => !charts.includes(c))) expect(ct).not.toContain(`/${n}"`);
    // Biểu đồ còn lại vẫn mở được.
    const again = await loadPptx(await savePptx(deck, handle));
    expect(again.deck.slides[0].shapes.some((s) => s.kind === "chart")).toBe(true);
  });

  it("đổi chủ đề khi có nhiều master: mọi theme của master được cập nhật", async () => {
    const z = await zipOf(await fixture());
    const m1 = await z.file("ppt/slideMasters/slideMaster1.xml")!.async("string");
    const m1rels = await z.file("ppt/slideMasters/_rels/slideMaster1.xml.rels")!.async("string");
    const themeTarget = /Target="\.\.\/theme\/([^"]+)"/.exec(m1rels)![1];
    z.file("ppt/theme/theme99.xml", await z.file(`ppt/theme/${themeTarget}`)!.async("string"));
    z.file("ppt/slideMasters/slideMaster2.xml", m1);
    z.file("ppt/slideMasters/_rels/slideMaster2.xml.rels", m1rels.replace(`../theme/${themeTarget}`, "../theme/theme99.xml"));
    let ct = await z.file("[Content_Types].xml")!.async("string");
    ct = ct.replace("</Types>", '<Override PartName="/ppt/slideMasters/slideMaster2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/><Override PartName="/ppt/theme/theme99.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>');
    z.file("[Content_Types].xml", ct);
    const prels = await z.file("ppt/_rels/presentation.xml.rels")!.async("string");
    z.file("ppt/_rels/presentation.xml.rels", prels.replace("</Relationships>", '<Relationship Id="rId900" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster2.xml"/></Relationships>'));
    const pres = await z.file("ppt/presentation.xml")!.async("string");
    z.file("ppt/presentation.xml", pres.replace("</p:sldMasterIdLst>", '<p:sldMasterId id="2147483900" r:id="rId900"/></p:sldMasterIdLst>'));
    const src = new Uint8Array(await z.generateAsync({ type: "uint8array" }));
    const { deck, handle } = await loadPptx(src);
    const preset = THEME_PRESETS[2];
    deck.theme = { ...preset };
    const out = await zipOf(await savePptx(deck, handle));
    const accent1 = preset.colors.accent1.replace("#", "").toUpperCase();
    for (const t of [`ppt/theme/${themeTarget}`, "ppt/theme/theme99.xml"]) {
      const x = await out.file(t)!.async("string");
      expect(x).toMatch(new RegExp(`<a:accent1>\\s*<a:srgbClr val="${accent1}"`, "i"));
    }
  });

  it("#7 thu phóng 16:9 → 4:3: nhóm (không sửa được) đổi off/ext, giữ chOff/chExt", async () => {
    const grp = '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="50" name="Nhóm"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="9144000" y="914400"/><a:ext cx="2743200" cy="914400"/><a:chOff x="0" y="0"/><a:chExt cx="2743200" cy="914400"/></a:xfrm></p:grpSpPr><p:sp><p:nvSpPr><p:cNvPr id="51" name="Con"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2743200" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp></p:grpSp>';
    const z = await zipOf(await fixture());
    const sx = await z.file("ppt/slides/slide3.xml")!.async("string");
    z.file("ppt/slides/slide3.xml", sx.replace("</p:spTree>", grp + "</p:spTree>"));
    const { deck, handle } = await loadPptx(new Uint8Array(await z.generateAsync({ type: "uint8array" })));
    const g = deck.slides[2].shapes.find((s) => s.kind === "group")!;
    expect(g.editable).toBe(false);
    const fx = 9144000 / deck.size.cx;
    deck.slides = deck.slides.map((s) => ({ ...s, shapes: s.shapes.map((sh) => ({ ...sh, x: Math.round(sh.x * fx), y: Math.round(sh.y * 1), w: Math.round(sh.w * fx), h: sh.h })) }));
    deck.size = { cx: 9144000, cy: 6858000 };
    deck.sizeMode = "scale";
    const out = await zipOf(await savePptx(deck, handle));
    const x = await out.file("ppt/slides/slide3.xml")!.async("string");
    const grpX = /name="Nhóm"[\s\S]*?<p:grpSpPr><a:xfrm><a:off x="(\d+)" y="\d+"\/><a:ext cx="(\d+)"/.exec(x)!;
    expect(Number(grpX[1])).toBe(Math.round(9144000 * fx));
    expect(Number(grpX[2])).toBe(Math.round(2743200 * fx));
    expect(x).toContain('<a:chExt cx="2743200" cy="914400"/>');
    expect(Number(grpX[1]) + Number(grpX[2])).toBeLessThanOrEqual(9144000);
  });
});
