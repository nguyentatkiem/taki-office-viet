import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { PDFDict, PDFDocument, PDFName, PDFRawStream, StandardFonts, type PDFRef } from "pdf-lib";
import { describe, expect, it } from "vitest";
import { FORM_ID, applyPdfEdits, listPageObjects, pageContentBytes, wrapLines } from "../src";

/**
 * PDF · thêm chữ/ảnh MỚI vào trang (nội dung thật trong luồng nội dung, không phải chú thích), sửa trong
 * Form XObject, Type3 thay phông có xác nhận. Kiểm bằng pdf.js, poppler (pdftotext/pdfimages/pdffonts).
 */
const tmp = mkdtempSync(path.join(os.tmpdir(), "taki-pdfadd-"));
const fallbackFont = new Uint8Array(readFileSync(path.join(__dirname, "../assets/LiberationSans-Regular.ttf")));
const monoFont = new Uint8Array(readFileSync(path.join(__dirname, "../assets/JetBrainsMono-Regular.ttf")));
const png = new Uint8Array(readFileSync(path.join(__dirname, "fixtures/ocr-vi.png")));
const latin1 = (s: string) => Uint8Array.from(s, (c) => c.charCodeAt(0));
const fonts = { fallbackFont, monoFont };

function tool(cmd: string, args: string[], bytes: Uint8Array): string {
  const f = path.join(tmp, `t-${Math.random().toString(36).slice(2)}.pdf`);
  writeFileSync(f, bytes);
  return execFileSync(cmd, [...args, f, ...(cmd === "pdftotext" ? ["-"] : [])], { encoding: "utf8" });
}
const text = (b: Uint8Array, page?: number) => tool("pdftotext", page ? ["-f", String(page), "-l", String(page)] : [], b);
const imageCount = (b: Uint8Array) => tool("pdfimages", ["-list"], b).trim().split("\n").length - 2;

async function items(bytes: Uint8Array, page = 0) {
  const pdfjs = await import("pdfjs-dist/legacy/build/pdf.mjs");
  const doc = await pdfjs.getDocument({ data: bytes.slice(), isEvalSupported: false, disableFontFace: true, useSystemFonts: false }).promise;
  const tc = await (await doc.getPage(page + 1)).getTextContent();
  const out = tc.items
    .filter((it) => "str" in it && it.str.trim())
    .map((it) => {
      const t = (it as { transform: number[] }).transform;
      return { str: (it as { str: string }).str, x: t[4], y: t[5], w: (it as { width: number }).width };
    });
  await doc.destroy();
  return out;
}

async function sample(): Promise<Uint8Array> {
  const doc = await PDFDocument.create();
  const page = doc.addPage([595, 842]);
  const helv = await doc.embedFont(StandardFonts.Helvetica);
  page.drawText("Dong goc giu nguyen", { x: 72, y: 760, size: 14, font: helv });
  return doc.save({ useObjectStreams: false });
}

async function pageWith(content: string, build: (doc: PDFDocument) => Record<string, Record<string, PDFRef>>, pages = 1) {
  const doc = await PDFDocument.create();
  const res = build(doc);
  for (let i = 0; i < pages; i++) {
    const page = doc.addPage([400, 300]);
    const ctx = doc.context;
    const r = ctx.obj({});
    for (const [k, v] of Object.entries(res)) r.set(PDFName.of(k), ctx.obj(v));
    page.node.set(PDFName.of("Resources"), r);
    page.node.set(PDFName.of("Contents"), ctx.register(ctx.flateStream(latin1(content))));
  }
  return doc.save({ useObjectStreams: false });
}
const helvRef = (doc: PDFDocument) => doc.context.register(doc.context.obj({ Type: "Font", Subtype: "Type1", BaseFont: "Helvetica", Encoding: "WinAnsiEncoding" }));

describe("Thêm chữ mới", () => {
  it("chữ tiếng Việt thật trong luồng nội dung, phông nhúng subset có ToUnicode, đúng vị trí", async () => {
    const b = await sample();
    const o = await listPageObjects(b, 0);
    const box = { x0: 100, y0: 560, x1: 400, y1: 600 };
    const r = await applyPdfEdits(b, 0, [{ kind: "addText", box, text: "Cộng hòa xã hội chủ nghĩa Việt Nam", size: 16, color: [0.8, 0, 0] }], { contentHash: o.contentHash, ...fonts });
    const t = text(r.bytes);
    expect(t).toContain("Cộng hòa xã hội chủ nghĩa Việt Nam");
    expect(t).toContain("Dong goc giu nguyen");
    // Không phải chú thích: trang không có chú thích nào
    const d = await PDFDocument.load(r.bytes);
    expect(d.getPage(0).node.Annots()?.size() ?? 0).toBe(0);
    const pf = tool("pdffonts", [], r.bytes);
    // Nhúng (emb) + ToUnicode (uni); chỉ nhúng phần glyph dùng tới (tệp nhỏ hơn hẳn phông đầy đủ ~400 KB)
    expect(pf).toMatch(/LiberationSans\S*\s+CID TrueType\s+Identity-H\s+yes \w+\s+yes/);
    expect(r.bytes.length).toBeLessThan(fallbackFont.length / 4);
    const it0 = (await items(r.bytes)).find((i) => i.str.includes("Cộng"))!;
    expect(it0.x).toBeCloseTo(100, 0);
    expect(it0.y).toBeLessThan(600);
    expect(it0.y).toBeGreaterThan(600 - 20);
    // Mở lại: khung chữ thêm mới sửa được, không lẫn vào chữ gốc
    const o2 = await listPageObjects(r.bytes, 0);
    expect(o2.runs.map((x) => x.text)).toEqual(["Dong goc giu nguyen"]);
    expect(o2.added).toHaveLength(1);
    expect(o2.added[0]).toMatchObject({ kind: "text", text: "Cộng hòa xã hội chủ nghĩa Việt Nam", font: "sans", size: 16, color: [0.8, 0, 0], align: "left" });
  });

  it("ngắt dòng trong bề rộng khung, căn giữa/phải, nhiều dòng (\\n)", async () => {
    const b = await sample();
    const o = await listPageObjects(b, 0);
    const box = { x0: 100, y0: 500, x1: 250, y1: 600 };
    const txt = "Biên bản họp giao ban tuần này gồm nhiều nội dung quan trọng\nDòng hai";
    for (const align of ["left", "center", "right"] as const) {
      const r = await applyPdfEdits(b, 0, [{ kind: "addText", box, text: txt, size: 12, align }], { contentHash: o.contentHash, ...fonts });
      const its = (await items(r.bytes)).filter((i) => i.y < 700);
      expect(its.length).toBeGreaterThanOrEqual(4);
      for (const i of its) {
        expect(i.x).toBeGreaterThanOrEqual(99.5);
        expect(i.x + i.w).toBeLessThanOrEqual(250.5);
      }
      const ys = [...new Set(its.map((i) => Math.round(i.y)))];
      expect(ys.length).toBe(its.length);
      if (align === "right") for (const i of its) expect(i.x + i.w).toBeCloseTo(250, 0);
      if (align === "center") for (const i of its) expect(i.x + i.w / 2).toBeCloseTo(175, 0);
      expect(text(r.bytes).replace(/\s+/g, " ")).toContain("Dòng hai");
    }
    expect(wrapLines("aaaaaaaaaa", 3, (s) => s.length)).toEqual(["aaa", "aaa", "aaa", "a"]);
    expect(wrapLines("ab cd\n\nef", 5, (s) => s.length)).toEqual(["ab cd", "", "ef"]);
  });

  it("phông đơn cách (JetBrains Mono), sửa/di chuyển/xóa sau khi lưu", async () => {
    const b = await sample();
    const o = await listPageObjects(b, 0);
    const r = await applyPdfEdits(b, 0, [{ kind: "addText", box: { x0: 50, y0: 400, x1: 500, y1: 430 }, text: "Mã số: ĐƠN-01", font: "mono", size: 12 }], { contentHash: o.contentHash, ...fonts });
    expect(tool("pdffonts", [], r.bytes)).toMatch(/JetBrainsMono/);
    const o2 = await listPageObjects(r.bytes, 0);
    const a = o2.added[0];
    const r2 = await applyPdfEdits(r.bytes, 0, [{ kind: "editAdded", id: a.id, text: "Mã số: ĐƠN-02", box: { x0: 300, y0: 100, x1: 550, y1: 130 } }], { contentHash: o2.contentHash, ...fonts });
    const t2 = text(r2.bytes);
    expect(t2).toContain("ĐƠN-02");
    expect(t2).not.toContain("ĐƠN-01");
    const it2 = (await items(r2.bytes)).find((i) => i.str.includes("02"))!;
    expect(it2.x).toBeCloseTo(300, 0);
    // Phông của chữ cũ không còn khối nào dùng → bỏ khỏi tài nguyên (không tích tụ phông mồ côi)
    expect(tool("pdffonts", [], r2.bytes).match(/JetBrainsMono/g)).toHaveLength(1);
    const o3 = await listPageObjects(r2.bytes, 0);
    expect(o3.added).toHaveLength(1);
    expect(o3.added[0]).toMatchObject({ font: "mono", text: "Mã số: ĐƠN-02" });
    const r3 = await applyPdfEdits(r2.bytes, 0, [{ kind: "deleteAdded", id: o3.added[0].id }], { contentHash: o3.contentHash, ...fonts });
    expect(text(r3.bytes)).not.toContain("ĐƠN");
    expect(text(r3.bytes)).toContain("Dong goc giu nguyen");
    expect((await listPageObjects(r3.bytes, 0)).added).toHaveLength(0);
  });

  it("cô lập trạng thái: luồng gốc để lại cm/q chưa đóng/BT mở → chữ mới vẫn đúng chỗ; không bọc lại lần hai", async () => {
    const helv = (doc: PDFDocument) => ({ Font: { F1: helvRef(doc) } });
    const b = await pageWith("q 2 0 0 2 0 0 cm 0 0 1 rg BT /F1 10 Tf 10 10 Td (Goc) Tj", helv);
    const o = await listPageObjects(b, 0);
    const r = await applyPdfEdits(b, 0, [{ kind: "addText", box: { x0: 50, y0: 200, x1: 300, y1: 230 }, text: "Thêm mới", size: 12 }], { contentHash: o.contentHash, ...fonts });
    const it = (await items(r.bytes)).find((i) => i.str.includes("Thêm"))!;
    expect(it.x).toBeCloseTo(50, 0);
    expect(it.y).toBeGreaterThan(200);
    expect(it.y).toBeLessThan(230);
    const o2 = await listPageObjects(r.bytes, 0);
    const r2 = await applyPdfEdits(r.bytes, 0, [{ kind: "addText", box: { x0: 50, y0: 100, x1: 300, y1: 130 }, text: "Lần hai", size: 12 }], { contentHash: o2.contentHash, ...fonts });
    const c = new TextDecoder("latin1").decode(pageContentBytes((await PDFDocument.load(r2.bytes)).getPage(0)));
    expect(c.startsWith("q\nq\n")).toBe(false);
    expect((await listPageObjects(r2.bytes, 0)).added).toHaveLength(2);
    expect((await items(r2.bytes)).find((i) => i.str.includes("Lần"))!.x).toBeCloseTo(50, 0);
  });

  it("kiểm tra đầu vào: khung/cỡ/màu sai, chữ rỗng → từ chối", async () => {
    const b = await sample();
    const o = await listPageObjects(b, 0);
    const run = (e: Parameters<typeof applyPdfEdits>[2][0]) => applyPdfEdits(b, 0, [e], { contentHash: o.contentHash, ...fonts });
    await expect(run({ kind: "addText", box: { x0: 10, y0: 10, x1: 5, y1: 20 }, text: "x" })).rejects.toMatchObject({ detail: "pdf.addBox" });
    await expect(run({ kind: "addText", box: { x0: 10, y0: 10, x1: 50, y1: 20 }, text: "x", size: 1e9 })).rejects.toMatchObject({ detail: "pdf.addSize" });
    await expect(run({ kind: "addText", box: { x0: 10, y0: 10, x1: 50, y1: 20 }, text: "x", color: [2, 0, 0] })).rejects.toMatchObject({ detail: "pdf.addColor" });
    await expect(run({ kind: "addText", box: { x0: 10, y0: 10, x1: 50, y1: 20 }, text: "  " })).rejects.toMatchObject({ detail: "pdf.addText" });
    await expect(applyPdfEdits(b, 0, [{ kind: "addText", box: { x0: 10, y0: 10, x1: 50, y1: 20 }, text: "x", font: "mono" }], { contentHash: o.contentHash, fallbackFont })).rejects.toMatchObject({ detail: "pdf.addFont" });
  });

  it("tài liệu có chữ ký số → cảnh báo chữ ký mất hiệu lực", async () => {
    const doc = await PDFDocument.load(await sample());
    doc.catalog.set(PDFName.of("AcroForm"), doc.context.obj({ SigFlags: 3, Fields: [] }));
    const b = await doc.save();
    const o = await listPageObjects(b, 0);
    const r = await applyPdfEdits(b, 0, [{ kind: "addText", box: { x0: 10, y0: 10, x1: 200, y1: 40 }, text: "Ghi chú" }], { contentHash: o.contentHash, ...fonts });
    expect(r.warnings).toContain("signatureInvalidated");
  });
});

describe("Thêm ảnh mới", () => {
  it("chèn PNG giữ tỉ lệ trong khung, di chuyển/đổi kích thước, xóa (ảnh + tài nguyên)", async () => {
    const b = await sample();
    const before = imageCount(b);
    const o = await listPageObjects(b, 0);
    const r = await applyPdfEdits(b, 0, [{ kind: "addImage", box: { x0: 100, y0: 100, x1: 300, y1: 400 }, bytes: png }], { contentHash: o.contentHash, ...fonts });
    expect(imageCount(r.bytes)).toBe(before + 1);
    const o2 = await listPageObjects(r.bytes, 0);
    expect(o2.images).toHaveLength(0);
    expect(o2.added).toHaveLength(1);
    const a = o2.added[0];
    expect(a.kind).toBe("image");
    // Giữ tỉ lệ ảnh: khung đã tính lại nằm trong khung yêu cầu, căn giữa
    expect(a.box.x0).toBeGreaterThanOrEqual(99.9);
    expect(a.box.x1).toBeLessThanOrEqual(300.1);
    expect(a.box.y0).toBeGreaterThanOrEqual(99.9);
    expect(a.box.y1).toBeLessThanOrEqual(400.1);
    expect((a.box.x0 + a.box.x1) / 2).toBeCloseTo(200, 0);
    const r2 = await applyPdfEdits(r.bytes, 0, [{ kind: "editAdded", id: a.id, box: { x0: 10, y0: 10, x1: 110, y1: 60 } }], { contentHash: o2.contentHash, ...fonts });
    const o3 = await listPageObjects(r2.bytes, 0);
    expect(o3.added[0].box.x1 - o3.added[0].box.x0).toBeLessThanOrEqual(100.1);
    expect(imageCount(r2.bytes)).toBe(before + 1);
    const r3 = await applyPdfEdits(r2.bytes, 0, [{ kind: "deleteAdded", id: o3.added[0].id }], { contentHash: o3.contentHash, ...fonts });
    expect(imageCount(r3.bytes)).toBe(before);
    const xo = (await PDFDocument.load(r3.bytes)).getPage(0).node.Resources()?.lookup(PDFName.of("XObject"));
    expect(xo instanceof PDFDict ? xo.keys().length : 0).toBe(0);
  });

  it("tệp ảnh hỏng → lỗi rõ, không sửa", async () => {
    const b = await sample();
    const o = await listPageObjects(b, 0);
    await expect(applyPdfEdits(b, 0, [{ kind: "addImage", box: { x0: 0, y0: 0, x1: 50, y1: 50 }, bytes: new Uint8Array([0x89, 0x50, 0x4e, 0x47, 1, 2, 3]) }], { contentHash: o.contentHash, ...fonts })).rejects.toBeTruthy();
  });
});

describe("Form XObject", () => {
  async function formPdf() {
    return pageWith("q 1 0 0 1 100 100 cm /Fm0 Do Q", (doc) => {
      const ctx = doc.context;
      const F1 = helvRef(doc);
      const img = ctx.register(ctx.stream(new Uint8Array([255, 0, 0, 0, 255, 0, 0, 0, 255, 255, 255, 255]), { Type: "XObject", Subtype: "Image", Width: 2, Height: 2, ColorSpace: "DeviceRGB", BitsPerComponent: 8 }));
      const form = ctx.register(
        ctx.flateStream(latin1("BT /F1 12 Tf 0 50 Td (Trong nhom) Tj ET q 40 0 0 20 0 0 cm /Im1 Do Q"), { Type: "XObject", Subtype: "Form", BBox: [0, 0, 300, 100], Matrix: [1, 0, 0, 1, 50, 0], Resources: { Font: { F1 }, XObject: { Im1: img } } }),
      );
      return { XObject: { Fm0: form } };
    }, 2);
  }

  it("liệt kê chữ/ảnh trong nhóm với vị trí qua /Matrix × CTM", async () => {
    const o = await listPageObjects(await formPdf(), 0);
    expect(o.formXObjects).toBe(0);
    const run = o.runs.find((x) => x.text === "Trong nhom")!;
    expect(run.inForm).toBe(true);
    expect(run.id).toBeGreaterThanOrEqual(FORM_ID);
    expect(run.box.x0).toBeCloseTo(150, 0);
    expect(o.images[0].box).toMatchObject({ x0: 150, y0: 100, x1: 190, y1: 120 });
  });

  it("sửa chữ tiếng Việt + di chuyển ảnh trong nhóm: chỉ trang này đổi (chép-khi-ghi)", async () => {
    const b = await formPdf();
    const o = await listPageObjects(b, 0);
    const run = o.runs.find((x) => x.text === "Trong nhom")!;
    const r = await applyPdfEdits(
      b,
      0,
      [
        { kind: "text", id: run.id, text: "Đã sửa trong nhóm" },
        { kind: "moveImage", id: o.images[0].id, box: { x0: 200, y0: 200, x1: 280, y1: 240 } },
      ],
      { contentHash: o.contentHash, ...fonts },
    );
    expect(text(r.bytes, 1)).toContain("Đã sửa trong nhóm");
    expect(text(r.bytes, 2)).toContain("Trong nhom");
    expect(text(r.bytes, 2)).not.toContain("Đã sửa");
    const it = (await items(r.bytes, 0)).find((i) => i.str.includes("Đã sửa"))!;
    expect(it.x).toBeCloseTo(150, 0);
    const o2 = await listPageObjects(r.bytes, 0);
    expect(o2.images[0].box.x0).toBeCloseTo(200, 1);
    expect(o2.images[0].box.y1).toBeCloseTo(240, 1);
    const o3 = await listPageObjects(r.bytes, 1);
    expect(o3.images[0].box).toMatchObject({ x0: 150, y0: 100, x1: 190, y1: 120 });
  });

  it("xóa chữ trong nhóm", async () => {
    const b = await formPdf();
    const o = await listPageObjects(b, 0);
    const r = await applyPdfEdits(b, 0, [{ kind: "deleteText", id: o.runs[0].id }], { contentHash: o.contentHash, ...fonts });
    expect(text(r.bytes, 1)).not.toContain("Trong nhom");
    expect(text(r.bytes, 2)).toContain("Trong nhom");
  });
});

describe("Type3: thay phông khi người dùng đồng ý", () => {
  it("không sửa tại chỗ; forceSubstitute → chữ mới bằng phông thay thế, đúng cỡ", async () => {
    const b = await pageWith("BT /T3 10 Tf 100 100 Td (AA) Tj ET", (doc) => {
      const ctx = doc.context;
      const proc = ctx.register(ctx.flateStream(latin1("500 0 d0 0 0 500 500 re f")));
      const T3 = ctx.register(ctx.obj({ Type: "Font", Subtype: "Type3", FontBBox: [0, 0, 500, 500], FontMatrix: [0.002, 0, 0, 0.002, 0, 0], CharProcs: { A: proc }, Encoding: { Type: "Encoding", Differences: [65, PDFName.of("A")] }, FirstChar: 65, LastChar: 65, Widths: [500] }));
      return { Font: { T3 } };
    });
    const o = await listPageObjects(b, 0);
    expect(o.runs[0]).toMatchObject({ editable: false, substitutable: true });
    await expect(applyPdfEdits(b, 0, [{ kind: "text", id: o.runs[0].id, text: "Mới" }], { contentHash: o.contentHash, ...fonts })).rejects.toMatchObject({ detail: "pdf.type3" });
    const r = await applyPdfEdits(b, 0, [{ kind: "text", id: o.runs[0].id, text: "Chữ mới", forceSubstitute: true }], { contentHash: o.contentHash, ...fonts });
    expect(r.substituted).toBe(1);
    expect(text(r.bytes)).toContain("Chữ mới");
    const it = (await items(r.bytes)).find((i) => i.str.includes("Chữ"))!;
    expect(it.x).toBeCloseTo(100, 0);
    // FontMatrix 0,002 × 10 pt → em 1000 đơn vị = 20 pt; phông thay thế cùng cỡ hiển thị
    const o2 = await listPageObjects(r.bytes, 0);
    expect(o2.runs.find((x) => x.text === "Chữ mới")!.visualSize).toBeCloseTo(20, 0);
  });
});

describe("Thử ngẫu nhiên (fuzz) khối thêm mới", () => {
  it("dữ liệu TkAdd giả/độc trong tệp: bỏ qua, không ném, không treo", async () => {
    const hex = (s: string) => Array.from(new TextEncoder().encode(s), (x) => x.toString(16).padStart(2, "0")).join("");
    const bad = [
      "not json",
      '{"k":"text"}',
      '{"k":"text","t":"x","f":"evil","s":12,"c":[0,0,0],"a":"left","box":{"x0":0,"y0":0,"x1":10,"y1":10}}',
      '{"k":"text","t":"x","f":"sans","s":12,"c":[0,0,9],"a":"left","box":{"x0":0,"y0":0,"x1":10,"y1":10}}',
      '{"k":"img","n":"../../x","iw":1,"ih":1,"box":{"x0":0,"y0":0,"x1":10,"y1":10}}',
      '{"k":"img","n":"A","iw":-1,"ih":1,"box":{"x0":0,"y0":0,"x1":10,"y1":10}}',
      '{"k":"text","t":"x","f":"sans","s":12,"c":[0,0,0],"a":"left","box":{"x0":0,"y0":0,"x1":1e308,"y1":10}}',
      "[]",
      "null",
      '{"__proto__":{"k":"text"}}',
    ];
    const content = bad.map((d) => `q /TkAdd <</D <${hex(d)}>> BDC BT ET EMC Q`).join("\n") + "\nq /TkAdd <</D (x)>> BDC\n/TkAdd BDC EMC";
    const b = await pageWith(content, () => ({}));
    const o = await listPageObjects(b, 0);
    expect(o.added).toHaveLength(0);
  });

  it("đột biến ngẫu nhiên luồng trang có khối thêm mới: liệt kê không ném", async () => {
    const b = await sample();
    const o = await listPageObjects(b, 0);
    const r = await applyPdfEdits(b, 0, [{ kind: "addText", box: { x0: 10, y0: 10, x1: 200, y1: 40 }, text: "Thử nghiệm ngẫu nhiên" }, { kind: "addImage", box: { x0: 10, y0: 100, x1: 60, y1: 150 }, bytes: png }], { contentHash: o.contentHash, ...fonts });
    const doc = await PDFDocument.load(r.bytes);
    const src = pageContentBytes(doc.getPage(0));
    let seed = 7;
    const rnd = () => ((seed = (seed * 1103515245 + 12345) & 0x7fffffff) / 0x7fffffff);
    for (let k = 0; k < 60; k++) {
      const m = src.slice();
      for (let j = 0; j < 8; j++) m[Math.floor(rnd() * m.length)] = Math.floor(rnd() * 256);
      const d2 = await PDFDocument.load(r.bytes);
      const p = d2.getPage(0);
      p.node.set(PDFName.of("Contents"), d2.context.register(PDFRawStream.of(d2.context.obj({ Length: m.length }), m)));
      const b2 = await d2.save();
      const o2 = await listPageObjects(b2, 0);
      expect(Array.isArray(o2.added)).toBe(true);
    }
  });
});
