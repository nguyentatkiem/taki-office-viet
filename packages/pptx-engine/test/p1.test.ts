import { execFileSync } from "node:child_process";
import { mkdtempSync, readdirSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import JSZip from "jszip";
import PptxGenJS from "pptxgenjs";
import { describe, expect, it } from "vitest";
import { groupTransform, loadPptx, newDeck, readPart, sampleChart, savePptx, THEME_PRESETS, themedSlide } from "../src/index";
import { newId, type Shape } from "../src/model";

const PNG = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

function hasSoffice() {
  try {
    execFileSync("soffice", ["--version"], { stdio: "ignore" });
    return true;
  } catch {
    return false;
  }
}
const SOFFICE = hasSoffice();

/** PPTX → PDF bằng LibreOffice → văn bản (bộ đọc độc lập). */
function libreText(bytes: Uint8Array): string {
  const dir = mkdtempSync(path.join(os.tmpdir(), "pp1-"));
  const f = path.join(dir, "in.pptx");
  writeFileSync(f, bytes);
  execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${dir}/prof`, "--convert-to", "pdf", "--outdir", dir, f], { stdio: "ignore", timeout: 120000 });
  const pdf = readdirSync(dir).find((n) => n.endsWith(".pdf"));
  if (!pdf) throw new Error("LibreOffice không chuyển được tệp");
  return execFileSync("pdftotext", [path.join(dir, pdf), "-"]).toString();
}

async function fixture(): Promise<Uint8Array> {
  const Ctor = ((PptxGenJS as unknown as { default?: typeof PptxGenJS }).default ?? PptxGenJS) as typeof PptxGenJS;
  const p = new Ctor();
  p.layout = "LAYOUT_WIDE";
  const s1 = p.addSlide();
  s1.addText("Trang một", { x: 1, y: 1, w: 5, h: 1 });
  const s2 = p.addSlide();
  s2.addText("Trang hai", { x: 1, y: 1, w: 5, h: 1 });
  s2.addNotes("Ghi chú cũ");
  s2.addChart(p.ChartType.bar, [{ name: "Doanh số", labels: ["Hà Nội", "Đà Nẵng", "TP.HCM"], values: [10, 20, 30] }], { x: 1, y: 2, w: 6, h: 3 });
  const s3 = p.addSlide();
  s3.addTable(
    [
      [{ text: "Hạng mục" }, { text: "Giá trị" }],
      [{ text: "Doanh thu" }, { text: "1.250.000" }],
    ],
    { x: 1, y: 1, w: 6, colW: [3, 3] },
  );
  s3.addImage({ data: PNG, x: 8, y: 1, w: 1, h: 1 });
  const out = (await p.write({ outputType: "uint8array" })) as Uint8Array;
  return out instanceof Uint8Array ? out : new Uint8Array(out);
}
const part = async (b: Uint8Array, p: string) => (await JSZip.loadAsync(b)).file(p)?.async("string");

describe("PPT-05 theme", () => {
  it("đổi theme ghi màu/phông vào theme part và mở lại đúng", async () => {
    const { deck, handle } = await loadPptx(await fixture());
    const preset = THEME_PRESETS.find((t) => t.name === "Xanh TAKI")!;
    deck.theme = { ...preset, colors: { ...preset.colors } };
    const out = await savePptx(deck, handle);
    const re = await loadPptx(out);
    expect(re.deck.theme?.colors.accent1).toBe("1F5FD1");
    expect(re.deck.theme?.major).toBe("Segoe UI");
    expect(await part(out, handle.themePath!)).toContain('typeface="Segoe UI"');
    // slide không đổi giữ nguyên byte
    expect(await part(out, "ppt/slides/slide1.xml")).toBe(await part(handle.bytes, "ppt/slides/slide1.xml"));
  });

  it("màu theo theme đổi khi áp theme khác (hiển thị)", async () => {
    const { deck } = await loadPptx(await newDeck());
    const t = deck.slides[0].shapes[0];
    expect(t.defaultColorRef ?? t.paragraphs?.[0].runs[0].colorRef).toBeTruthy();
    const view = themedSlide({ ...deck.slides[0], shapes: [{ ...t, defaultColorRef: "accent1" }] }, { ...deck.theme!, colors: { ...deck.theme!.colors, accent1: "123456" } });
    expect(view.shapes[0].defaultColor).toBe("123456");
  });
});

describe("PPT-03/05 kích thước slide", () => {
  it("đổi 16:9 → 4:3 chế độ thu phóng co giãn layout và slide", async () => {
    const { deck, handle } = await loadPptx(await fixture());
    const fx = 9144000 / deck.size.cx;
    deck.size = { cx: 9144000, cy: 6858000 };
    deck.sizeMode = "scale";
    deck.slides = deck.slides.map((s) => ({ ...s, shapes: s.shapes.map((sh) => (sh.editable ? { ...sh, x: sh.x * fx, w: sh.w * fx } : sh)) }));
    const out = await savePptx(deck, handle);
    const re = await loadPptx(out);
    expect(re.deck.size).toEqual({ cx: 9144000, cy: 6858000 });
    expect(await part(out, "ppt/presentation.xml")).toContain('type="screen4x3"');
    const t = re.deck.slides[0].shapes.find((s) => s.kind === "text")!;
    expect(t.x + t.w).toBeLessThanOrEqual(9144000 + 1);
  });
});

describe("PPT-06 chuyển trang", () => {
  it("ghi p:transition chuẩn và đọc lại", async () => {
    const { deck, handle } = await loadPptx(await fixture());
    deck.slides[0].transition = { type: "push", dir: "l", duration: 1000 };
    deck.slides[1].transition = { type: "fade", duration: 500 };
    const out = await savePptx(deck, handle);
    const x1 = (await part(out, "ppt/slides/slide1.xml"))!;
    expect(x1).toMatch(/<p:transition spd="slow"><p:push dir="l"\/><\/p:transition>/);
    // đúng thứ tự: sau clrMapOvr
    expect(x1.indexOf("p:clrMapOvr")).toBeLessThan(x1.indexOf("p:transition"));
    const re = await loadPptx(out);
    expect(re.deck.slides[0].transition).toEqual({ type: "push", dir: "l", duration: 1000 });
    expect(re.deck.slides[1].transition?.type).toBe("fade");
    // slide 3 không đổi giữ nguyên byte
    expect(await part(out, "ppt/slides/slide3.xml")).toBe(await part(handle.bytes, "ppt/slides/slide3.xml"));
    // bỏ chuyển trang
    re.deck.slides[0].transition = undefined;
    const out2 = await savePptx(re.deck, re.handle);
    expect(await part(out2, "ppt/slides/slide1.xml")).not.toContain("p:transition");
  });
});

describe("PPT-05 ghi chú", () => {
  it("tạo ghi chú mới và sửa ghi chú có sẵn", async () => {
    const { deck, handle } = await loadPptx(await fixture());
    expect(deck.slides[1].notesText).toContain("Ghi chú cũ");
    deck.slides[0].notesText = "Mở đầu: chào hỏi\nNhấn mạnh doanh thu Đà Nẵng & <TP.HCM>";
    deck.slides[1].notesText = "Ghi chú mới cho trang hai";
    const out = await savePptx(deck, handle);
    const re = await loadPptx(out);
    expect(re.deck.slides[0].notesText).toBe("Mở đầu: chào hỏi\nNhấn mạnh doanh thu Đà Nẵng & <TP.HCM>");
    expect(re.deck.slides[1].notesText).toBe("Ghi chú mới cho trang hai");
    const ct = (await part(out, "[Content_Types].xml"))!;
    const z = await JSZip.loadAsync(out);
    for (const f of Object.keys(z.files).filter((n) => /^ppt\/notesSlides\/notesSlide\d+\.xml$/.test(n))) expect(ct).toContain(`/${f}`);
    if (SOFFICE) expect(libreText(out)).toContain("Trang một");
  });

  it("tạo notesMaster khi tệp chưa có", async () => {
    // Gói tối giản không có notesMaster: xóa khỏi deck pptxgenjs
    const z = await JSZip.loadAsync(await newDeck({ title: "Không ghi chú", subtitle: "x" }));
    for (const f of Object.keys(z.files)) if (/notesMaster|notesSlide/.test(f)) z.remove(f);
    let pres = await z.file("ppt/presentation.xml")!.async("string");
    pres = pres.replace(/<p:notesMasterIdLst>[\s\S]*?<\/p:notesMasterIdLst>/, "");
    z.file("ppt/presentation.xml", pres);
    let rels = await z.file("ppt/_rels/presentation.xml.rels")!.async("string");
    rels = rels.replace(/<Relationship[^>]*notesMaster[^>]*\/>/g, "");
    z.file("ppt/_rels/presentation.xml.rels", rels);
    for (const f of Object.keys(z.files).filter((n) => /slides\/_rels\/.*\.rels$/.test(n))) z.file(f, (await z.file(f)!.async("string")).replace(/<Relationship[^>]*notesSlide[^>]*\/>/g, ""));
    const src = new Uint8Array(await z.generateAsync({ type: "uint8array" }));
    const { deck, handle } = await loadPptx(src);
    deck.slides[0].notesText = "Ghi chú đầu tiên";
    const out = await savePptx(deck, handle);
    const re = await loadPptx(out);
    expect(re.deck.slides[0].notesText).toBe("Ghi chú đầu tiên");
    expect(await part(out, "ppt/presentation.xml")).toContain("p:notesMasterIdLst");
    if (SOFFICE) expect(libreText(out)).toContain("Không ghi chú");
  });
});

describe("PPT-06 biểu đồ", () => {
  it("đọc biểu đồ có sẵn ra model với giá trị chuỗi", async () => {
    const { deck } = await loadPptx(await fixture());
    const c = deck.slides[1].shapes.find((s) => s.kind === "chart")!;
    expect(c.chart?.categories).toEqual(["Hà Nội", "Đà Nẵng", "TP.HCM"]);
    expect(c.chart?.series[0].values).toEqual([10, 20, 30]);
    expect(c.chart?.series[0].name).toBe("Doanh số");
  });

  it("chèn biểu đồ mới: chart part + workbook nhúng, LibreOffice hiển thị", async () => {
    const { deck, handle } = await loadPptx(await fixture());
    const chart = { ...sampleChart("col"), title: "Doanh thu quý Việt Nam" };
    const shape: Shape = { id: newId("sh"), kind: "chart", name: "Biểu đồ", x: 914400, y: 914400, w: 6 * 914400, h: 4 * 914400, rot: 0, editable: true, chart };
    deck.slides[0].shapes.push(shape);
    const out = await savePptx(deck, handle);
    const z = await JSZip.loadAsync(out);
    const charts = Object.keys(z.files).filter((n) => /^ppt\/charts\/chart\d+\.xml$/.test(n));
    expect(charts.length).toBe(2);
    const embeds = Object.keys(z.files).filter((n) => /^ppt\/embeddings\/.*\.xlsx$/.test(n));
    expect(embeds.length).toBeGreaterThanOrEqual(2);
    const re = await loadPptx(out);
    const rc = re.deck.slides[0].shapes.find((s) => s.kind === "chart")!;
    expect(rc.chart?.title).toBe("Doanh thu quý Việt Nam");
    expect(rc.chart?.series[1].values).toEqual([140, 165, 190, 240]);
    if (SOFFICE) {
      const txt = libreText(out);
      expect(txt).toContain("Doanh thu quý Việt Nam");
      expect(txt).toContain("Quý 1");
    }
  }, 120000);

  it("sửa dữ liệu biểu đồ có sẵn dựng lại chart part", async () => {
    const { deck, handle } = await loadPptx(await fixture());
    const c = deck.slides[1].shapes.find((s) => s.kind === "chart")!;
    c.chart = { ...c.chart!, series: [{ ...c.chart!.series[0], values: [5, 6, 7] }], title: "Đã sửa" };
    const out = await savePptx(deck, handle);
    const re = await loadPptx(out);
    const rc = re.deck.slides[1].shapes.find((s) => s.kind === "chart")!;
    expect(rc.chart?.series[0].values).toEqual([5, 6, 7]);
    expect(rc.chart?.title).toBe("Đã sửa");
  });
});

describe("Bảng, nhóm, media", () => {
  it("đọc bảng a:tbl", async () => {
    const { deck } = await loadPptx(await fixture());
    const t = deck.slides[2].shapes.find((s) => s.kind === "table")!;
    expect(t.table?.rows.length).toBe(2);
    expect(t.table?.rows[1].cells[1].paras[0].runs.map((r) => r.text).join("")).toBe("1.250.000");
  });

  it("di chuyển bảng chỉ đổi p:xfrm", async () => {
    const { deck, handle } = await loadPptx(await fixture());
    const t = deck.slides[2].shapes.find((s) => s.kind === "table")!;
    t.x += 914400;
    const out = await savePptx(deck, handle);
    const re = await loadPptx(out);
    expect(re.deck.slides[2].shapes.find((s) => s.kind === "table")!.x).toBe(t.x);
  });

  it("toán học quy đổi toạ độ nhóm", () => {
    const f = groupTransform({ x: 1000, y: 2000, w: 400, h: 200 }, { x: 0, y: 0, w: 200, h: 100 });
    expect(f({ x: 100, y: 50, w: 100, h: 50 })).toEqual({ x: 1200, y: 2100, w: 200, h: 100 });
  });

  it("nhóm có con được đọc và vẽ được", async () => {
    const src = await fixture();
    const z = await JSZip.loadAsync(src);
    const xml = (await z.file("ppt/slides/slide1.xml")!.async("string")).replace(
      "</p:spTree>",
      `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="90" name="Nhóm 1"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="1000000" y="1000000"/><a:ext cx="2000000" cy="1000000"/><a:chOff x="0" y="0"/><a:chExt cx="1000000" cy="500000"/></a:xfrm></p:grpSpPr><p:sp><p:nvSpPr><p:cNvPr id="91" name="Con"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="500000" y="250000"/><a:ext cx="500000" cy="250000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></p:spPr></p:sp></p:grpSp></p:spTree>`,
    );
    z.file("ppt/slides/slide1.xml", xml);
    const { deck } = await loadPptx(new Uint8Array(await z.generateAsync({ type: "uint8array" })));
    const g = deck.slides[0].shapes.find((s) => s.kind === "group")!;
    expect(g.children?.[0]).toMatchObject({ x: 2000000, y: 1500000, w: 1000000, h: 500000, fill: "FF0000" });
  });

  it("video nhúng được nhận diện, đọc được bytes và giữ khi lưu", async () => {
    const Ctor = ((PptxGenJS as unknown as { default?: typeof PptxGenJS }).default ?? PptxGenJS) as typeof PptxGenJS;
    const p = new Ctor();
    p.layout = "LAYOUT_WIDE";
    const s = p.addSlide();
    s.addMedia({ type: "video", data: "video/mp4;base64,AAAAGGZ0eXBtcDQyAAAAAG1wNDJpc29t", cover: PNG, x: 1, y: 1, w: 4, h: 3 } as never);
    s.addText("Có video", { x: 6, y: 1, w: 4, h: 1 });
    const src = (await p.write({ outputType: "uint8array" })) as Uint8Array;
    const { deck, handle } = await loadPptx(src);
    const v = deck.slides[0].shapes.find((x) => x.media);
    expect(v?.media?.kind).toBe("video");
    expect(v?.media?.target).toMatch(/^ppt\/media\//);
    expect((await readPart(handle, v!.media!.target!))?.length).toBeGreaterThan(0);
    deck.slides[0].shapes.find((x) => x.kind === "text")!.x += 100000;
    const out = await savePptx(deck, handle);
    const re = await loadPptx(out);
    expect(re.deck.slides[0].shapes.find((x) => x.media)?.media?.target).toBe(v!.media!.target);
  });
});

describe("Nền slide", () => {
  it("màu nền và ảnh nền ghi p:bg", async () => {
    const { deck, handle } = await loadPptx(await fixture());
    deck.slides[0].background = "FFEEDD";
    deck.slides[0].backgroundRef = undefined;
    deck.slides[1].backgroundImage = { dataUri: PNG };
    const out = await savePptx(deck, handle);
    const re = await loadPptx(out);
    expect(re.deck.slides[0].background).toBe("FFEEDD");
    expect(re.deck.slides[1].backgroundImage?.dataUri).toMatch(/^data:image\/png/);
    expect(await part(out, "ppt/slides/slide3.xml")).toBe(await part(handle.bytes, "ppt/slides/slide3.xml"));
    if (SOFFICE) expect(libreText(out)).toContain("Trang hai");
  }, 120000);
});
