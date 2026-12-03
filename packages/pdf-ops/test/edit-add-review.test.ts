import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { PDFDict, PDFDocument, PDFName, type PDFRef } from "pdf-lib";
import { describe, expect, it } from "vitest";
import { applyPdfEdits, listPageObjects, pageContentBytes, wrapLines } from "../src";

/**
 * Rà soát độc lập lần 4 (thêm chữ/ảnh mới, Form XObject): mỗi lỗi đã xác nhận có một kiểm thử hồi quy.
 * Kiểm bằng pdf.js, poppler (pdftotext/pdfimages) và đọc lại cấu trúc PDF.
 */
const tmp = mkdtempSync(path.join(os.tmpdir(), "taki-pdfadd-r4-"));
const fallbackFont = new Uint8Array(readFileSync(path.join(__dirname, "../assets/LiberationSans-Regular.ttf")));
const monoFont = new Uint8Array(readFileSync(path.join(__dirname, "../assets/JetBrainsMono-Regular.ttf")));
const png = new Uint8Array(readFileSync(path.join(__dirname, "fixtures/ocr-vi.png")));
const latin1 = (s: string) => Uint8Array.from(s, (c) => c.charCodeAt(0));
const fonts = { fallbackFont, monoFont };
const hex = (s: string) => Buffer.from(s, "utf8").toString("hex");
const dv = new DataView(png.buffer, png.byteOffset);
const pngW = dv.getUint32(16);
const pngH = dv.getUint32(20);

function tool(cmd: string, args: string[], bytes: Uint8Array): string {
  const f = path.join(tmp, `t-${Math.random().toString(36).slice(2)}.pdf`);
  writeFileSync(f, bytes);
  return execFileSync(cmd, [...args, f, ...(cmd === "pdftotext" ? ["-"] : [])], { encoding: "utf8" });
}
const text = (b: Uint8Array) => tool("pdftotext", [], b);
const imageCount = (b: Uint8Array) => tool("pdfimages", ["-list"], b).trim().split("\n").length - 2;

async function items(bytes: Uint8Array) {
  const pdfjs = await import("pdfjs-dist/legacy/build/pdf.mjs");
  const doc = await pdfjs.getDocument({ data: bytes.slice(), isEvalSupported: false, disableFontFace: true, useSystemFonts: false }).promise;
  const tc = await (await doc.getPage(1)).getTextContent();
  const out = tc.items.filter((it) => "str" in it && it.str.trim()).map((it) => ({ str: (it as { str: string }).str, t: (it as { transform: number[] }).transform }));
  await doc.destroy();
  return out;
}

async function pageWith(content: string, build: (doc: PDFDocument) => Record<string, Record<string, PDFRef>>, extra?: (doc: PDFDocument) => void) {
  const doc = await PDFDocument.create();
  const res = build(doc);
  const page = doc.addPage([400, 300]);
  const ctx = doc.context;
  const r = ctx.obj({});
  for (const [k, v] of Object.entries(res)) r.set(PDFName.of(k), ctx.obj(v));
  page.node.set(PDFName.of("Resources"), r);
  page.node.set(PDFName.of("Contents"), ctx.register(ctx.flateStream(latin1(content))));
  extra?.(doc);
  return doc.save({ useObjectStreams: false });
}
const helvRef = (doc: PDFDocument) => doc.context.register(doc.context.obj({ Type: "Font", Subtype: "Type1", BaseFont: "Helvetica", Encoding: "WinAnsiEncoding" }));
const grayImg = (doc: PDFDocument) => doc.context.register(doc.context.flateStream(new Uint8Array(4 * 4 * 3).fill(128), { Type: "XObject", Subtype: "Image", Width: 4, Height: 4, ColorSpace: "DeviceRGB", BitsPerComponent: 8 }));
const resDict = async (b: Uint8Array, kind: string) => {
  const d = await PDFDocument.load(b);
  const x = d.getPage(0).node.Resources()!.lookup(PDFName.of(kind));
  return x instanceof PDFDict ? x.keys().map((k) => k.asString()) : [];
};
/** Thay luồng nội dung trang của một tệp. */
async function withContent(b: Uint8Array, f: (c: string) => string) {
  const d = await PDFDocument.load(b);
  const p = d.getPage(0);
  const c = new TextDecoder("latin1").decode(pageContentBytes(p));
  p.node.set(PDFName.of("Contents"), d.context.register(d.context.flateStream(latin1(f(c)))));
  return d.save({ useObjectStreams: false });
}

describe("Rà soát 4 · khối thêm mới giả trong tệp", () => {
  it("khối /TkAdd giả bọc NỘI DUNG GỐC: không bị nhận là khối thêm mới, nội dung gốc vẫn liệt kê/sửa được", async () => {
    const d = hex(JSON.stringify({ k: "text", t: "hi", f: "sans", s: 12, c: [0, 0, 0], a: "left", box: { x0: 10, y0: 10, x1: 30, y1: 20 } }));
    const b = await pageWith(`q /TkAdd <</D <${d}>>> BDC BT /F1 14 Tf 20 200 Td (Original contract text) Tj ET BT /F1 14 Tf 20 150 Td (Second line) Tj ET EMC Q`, (doc) => ({ Font: { F1: helvRef(doc) } }));
    const o = await listPageObjects(b, 0);
    expect(o.added).toHaveLength(0);
    expect(o.runs.map((r) => r.text)).toEqual(["Original contract text", "Second line"]);
  });

  it("khối đúng hình dạng nhưng phông không phải phông TAKI nhúng → không nhận", async () => {
    const d = hex(JSON.stringify({ k: "text", t: "Orig", a: "left", box: { x0: 10, y0: 190, x1: 300, y1: 220 } }));
    const b = await pageWith(`q /TkAdd <</D <${d}>>> BDC BT 0 Tc 0 Tw 100 Tz 0 Ts 0 Tr 0 0 0 rg /F1 14 Tf 1 0 0 1 20 200 Tm (Orig) Tj ET EMC Q`, (doc) => ({ Font: { F1: helvRef(doc) } }));
    const o = await listPageObjects(b, 0);
    expect(o.added).toHaveLength(0);
    expect(o.runs.map((r) => r.text)).toEqual(["Orig"]);
  });

  it("khối chữ thật: khung lấy từ toán tử khi JSON khai khung không chứa chữ; chữ JSON khác chữ vẽ → không nhận", async () => {
    const b0 = await pageWith(`BT /F1 12 Tf 20 20 Td (orig) Tj ET`, (doc) => ({ Font: { F1: helvRef(doc) } }));
    const o0 = await listPageObjects(b0, 0);
    const r = await applyPdfEdits(b0, 0, [{ kind: "addText", box: { x0: 100, y0: 100, x1: 300, y1: 140 }, text: "Thật" }], { contentHash: o0.contentHash, ...fonts });
    const fakeBox = await withContent(r.bytes, (c) => c.replace(/<([0-9a-f]+)>>> BDC/, (_, h: string) => `<${hex(JSON.stringify({ ...JSON.parse(Buffer.from(h, "hex").toString()), box: { x0: 0, y0: 0, x1: 5, y1: 5 } }))}>>> BDC`));
    const o1 = await listPageObjects(fakeBox, 0);
    expect(o1.added).toHaveLength(1);
    expect(o1.added[0].box.x0).toBeCloseTo(100, 0);
    const fakeText = await withContent(r.bytes, (c) => c.replace(/<([0-9a-f]+)>>> BDC/, (_, h: string) => `<${hex(JSON.stringify({ ...JSON.parse(Buffer.from(h, "hex").toString()), t: "Khác hẳn" }))}>>> BDC`));
    const o2 = await listPageObjects(fakeText, 0);
    expect(o2.added).toHaveLength(0);
    expect(o2.runs.map((x) => x.text)).toContain("Thật");
  });

  it("dọn tài nguyên: không xóa ảnh/phông mà nội dung gốc còn dùng (cùng tên TkAi1/TkF1)", async () => {
    const b0 = await pageWith(`q 200 0 0 100 50 150 cm /TkAi1 Do Q`, (doc) => ({ XObject: { TkAi1: grayImg(doc) } }));
    const o0 = await listPageObjects(b0, 0);
    // Khối giả đúng hình dạng trỏ vào ảnh gốc TkAi1
    const blk = `q /TkAdd <</D <${hex(JSON.stringify({ k: "img" }))}>>> BDC q 10 0 0 10 300 10 cm /TkAi1 Do Q EMC Q`;
    const b = await withContent(b0, (c) => c + "\n" + blk);
    const o = await listPageObjects(b, 0);
    expect(o.added).toHaveLength(1);
    expect(o.images).toHaveLength(1);
    void o0;
    const r = await applyPdfEdits(b, 0, [{ kind: "deleteAdded", id: o.added[0].id }], { contentHash: o.contentHash, ...fonts });
    expect(await resDict(r.bytes, "XObject")).toContain("/TkAi1");
    expect(imageCount(r.bytes)).toBe(1);
    // Phông: nội dung gốc dùng TkF1 (phông của khối thêm mới) ngoài khối
    const s0 = await pageWith(`BT /F1 12 Tf 20 20 Td (orig) Tj ET`, (doc) => ({ Font: { F1: helvRef(doc) } }));
    const so = await listPageObjects(s0, 0);
    const sr = await applyPdfEdits(s0, 0, [{ kind: "addText", box: { x0: 100, y0: 100, x1: 300, y1: 140 }, text: "Khối" }], { contentHash: so.contentHash, ...fonts });
    const shared = await withContent(sr.bytes, (c) => c + "\nBT /TkF1 12 Tf 10 250 Td <0001> Tj ET");
    const so2 = await listPageObjects(shared, 0);
    expect(so2.added).toHaveLength(1);
    const sr2 = await applyPdfEdits(shared, 0, [{ kind: "deleteAdded", id: so2.added[0].id }], { contentHash: so2.contentHash, ...fonts });
    expect(await resDict(sr2.bytes, "Font")).toContain("/TkF1");
    // Không ai dùng nữa → được gỡ
    const sr3 = await applyPdfEdits(sr.bytes, 0, [{ kind: "deleteAdded", id: (await listPageObjects(sr.bytes, 0)).added[0].id }], { contentHash: (await listPageObjects(sr.bytes, 0)).contentHash, ...fonts });
    expect(await resDict(sr3.bytes, "Font")).not.toContain("/TkF1");
  });

  it("kéo khung chữ đơn cách (chỉ đổi khung): giữ phông đơn cách khi có monoFont", async () => {
    const b = await pageWith(`BT /F1 14 Tf 20 200 Td (x) Tj ET`, (doc) => ({ Font: { F1: helvRef(doc) } }));
    let o = await listPageObjects(b, 0);
    const r = await applyPdfEdits(b, 0, [{ kind: "addText", box: { x0: 50, y0: 50, x1: 200, y1: 80 }, text: "mono", font: "mono" }], { contentHash: o.contentHash, ...fonts });
    o = await listPageObjects(r.bytes, 0);
    expect(o.added[0].font).toBe("mono");
    const r2 = await applyPdfEdits(r.bytes, 0, [{ kind: "editAdded", id: o.added[0].id, box: { x0: 60, y0: 60, x1: 210, y1: 90 } }], { contentHash: o.contentHash, ...fonts });
    const o2 = await listPageObjects(r2.bytes, 0);
    expect(o2.added[0]).toMatchObject({ font: "mono", text: "mono" });
    expect(o2.added[0].box.x0).toBeCloseTo(60, 0);
  });
});

describe("Rà soát 4 · Form XObject", () => {
  it("cùng một nhóm đặt 2 lần, sửa 2 đoạn khác nhau ở 2 lần đặt trong một lượt → cả hai được giữ; cùng đoạn → từ chối rõ", async () => {
    const b = await pageWith(`q 1 0 0 1 0 0 cm /Fm0 Do Q q 1 0 0 1 0 100 cm /Fm0 Do Q`, (doc) => {
      const f = doc.context.register(doc.context.flateStream(latin1("BT /F1 12 Tf 20 20 Td (Alpha) Tj ET BT /F1 12 Tf 20 50 Td (Beta) Tj ET"), { Type: "XObject", Subtype: "Form", BBox: [0, 0, 400, 300], Resources: { Font: { F1: helvRef(doc) } } }));
      return { XObject: { Fm0: f } };
    });
    const o = await listPageObjects(b, 0);
    const alpha = o.runs.filter((r) => r.text === "Alpha");
    const beta = o.runs.filter((r) => r.text === "Beta");
    expect(alpha).toHaveLength(2);
    const r = await applyPdfEdits(b, 0, [{ kind: "text", id: alpha[0].id, text: "AAAA" }, { kind: "text", id: beta[1].id, text: "BBBB" }], { contentHash: o.contentHash, ...fonts });
    const t = text(r.bytes);
    expect(t).toContain("AAAA");
    expect(t).toContain("BBBB");
    await expect(applyPdfEdits(b, 0, [{ kind: "text", id: alpha[0].id, text: "X" }, { kind: "text", id: alpha[1].id, text: "Y" }], { contentHash: o.contentHash, ...fonts })).rejects.toMatchObject({ detail: "pdf.formConflict" });
  });

  it("nhóm 1,2 MB đặt 24 lần: giải nén/phân tích một lần, ngân sách duyệt chung (không phình bộ nhớ)", async () => {
    const doc = await PDFDocument.create();
    const page = doc.addPage([400, 300]);
    const ctx = doc.context;
    const f = ctx.register(ctx.flateStream(latin1("0 0 m\n".repeat(200_000)), { Type: "XObject", Subtype: "Form", BBox: [0, 0, 1, 1] }));
    page.node.set(PDFName.of("Resources"), ctx.obj({ XObject: { Fm0: f } }));
    page.node.set(PDFName.of("Contents"), ctx.register(ctx.flateStream(latin1("/Fm0 Do\n".repeat(24)))));
    const b = await doc.save({ useObjectStreams: false });
    const m0 = process.memoryUsage().rss;
    let peak = m0;
    const iv = setInterval(() => (peak = Math.max(peak, process.memoryUsage().rss)), 5);
    const t0 = Date.now();
    const o = await listPageObjects(b, 0);
    clearInterval(iv);
    peak = Math.max(peak, process.memoryUsage().rss);
    // 24 × 200 nghìn toán tử > ngân sách 4 triệu: phần vượt được đếm là nhóm chưa sửa được.
    expect(o.formXObjects).toBeGreaterThan(0);
    expect(Date.now() - t0).toBeLessThan(15_000);
    expect(peak - m0).toBeLessThan(700e6);
  }, 60_000);
});

describe("Rà soát 4 · bố cục chữ thêm mới", () => {
  it("Q thừa / BDC chưa đóng trong luồng gốc: chữ mới vẫn đúng chỗ, đúng cỡ", async () => {
    for (const tail of ["Q 2 0 0 2 0 0 cm", "/OC /oc1 BDC 2 0 0 2 0 0 cm", "Q Q Q 3 0 0 3 0 0 cm"]) {
      const b = await pageWith(`BT /F1 12 Tf 20 20 Td (orig) Tj ET ${tail}`, (doc) => ({ Font: { F1: helvRef(doc) } }));
      const o = await listPageObjects(b, 0);
      const r = await applyPdfEdits(b, 0, [{ kind: "addText", box: { x0: 100, y0: 100, x1: 300, y1: 140 }, text: "PLACED", size: 12 }], { contentHash: o.contentHash, ...fonts });
      const it = (await items(r.bytes)).find((i) => i.str.includes("PLACED"))!;
      expect(it.t[4], tail).toBeCloseTo(100, 0);
      expect(it.t[0], tail).toBeCloseTo(12, 0);
      const c = new TextDecoder("latin1").decode(pageContentBytes((await PDFDocument.load(r.bytes)).getPage(0)));
      if (tail.includes("BDC")) expect(c.indexOf("EMC")).toBeLessThan(c.indexOf("/TkAdd"));
    }
  });

  it("ký tự phông không có (CJK, emoji, Ả Rập) → lỗi liệt kê ký tự thiếu; nửa cặp surrogate lẻ bị bỏ", async () => {
    const b = await pageWith(`BT /F1 12 Tf 20 20 Td (orig) Tj ET`, (doc) => ({ Font: { F1: helvRef(doc) } }));
    const o = await listPageObjects(b, 0);
    const add = (t: string) => applyPdfEdits(b, 0, [{ kind: "addText", box: { x0: 100, y0: 100, x1: 300, y1: 140 }, text: t }], { contentHash: o.contentHash, ...fonts });
    await expect(add("中文 漢字")).rejects.toMatchObject({ detail: expect.stringMatching(/^pdf\.addGlyphs:.*中/) });
    await expect(add("x😀y")).rejects.toMatchObject({ detail: "pdf.addGlyphs:😀" });
    await expect(add("مرحبا")).rejects.toMatchObject({ detail: expect.stringMatching(/^pdf\.addGlyphs:/) });
    const r = await add("a\uD800b Tiếng Việt");
    expect(text(r.bytes)).toContain("ab Tiếng Việt");
    expect((await listPageObjects(r.bytes, 0)).added[0].text).toBe("ab Tiếng Việt");
    // Phông thay thế khi sửa chữ có sẵn cũng không bỏ chữ im lặng
    await expect(applyPdfEdits(b, 0, [{ kind: "text", id: o.runs[0].id, text: "漢" }], { contentHash: o.contentHash, ...fonts })).rejects.toMatchObject({ detail: "pdf.addGlyphs:漢" });
  });

  it("ngắt dòng tuyến tính: 5000 ký tự trong khung rất rộng < 3 s; quá 2000 dòng → lỗi, không cắt im lặng", async () => {
    const b = await pageWith(`BT /F1 12 Tf 20 20 Td (orig) Tj ET`, (doc) => ({ Font: { F1: helvRef(doc) } }));
    const o = await listPageObjects(b, 0);
    for (const t of ["a ".repeat(2499) + "a", "x".repeat(5000)]) {
      const t0 = Date.now();
      await applyPdfEdits(b, 0, [{ kind: "addText", box: { x0: 0, y0: 0, x1: 999000, y1: 280 }, text: t, size: 2 }], { contentHash: o.contentHash, ...fonts });
      expect(Date.now() - t0).toBeLessThan(3000);
    }
    await expect(applyPdfEdits(b, 0, [{ kind: "addText", box: { x0: 0, y0: 0, x1: 300, y1: 280 }, text: "\n".repeat(2400) + "TAIL", size: 2 }], { contentHash: o.contentHash, ...fonts })).rejects.toMatchObject({ detail: "pdf.addTooManyLines" });
    expect(wrapLines("ab cd ef", 5, (s) => s.length)).toEqual(["ab cd", "ef"]);
  }, 30_000);
});

describe("Rà soát 4 · trang /Rotate", () => {
  for (const rot of [90, 180, 270]) {
    it(`/Rotate ${rot}: chữ và ảnh thêm mới đứng thẳng trên màn hình, khung nằm trong khung yêu cầu`, async () => {
      const b = await pageWith(`BT /F1 12 Tf 20 20 Td (orig) Tj ET`, (doc) => ({ Font: { F1: helvRef(doc) } }), (doc) => doc.getPage(0).node.set(PDFName.of("Rotate"), doc.context.obj(rot)));
      const o = await listPageObjects(b, 0);
      const box = { x0: 100, y0: 60, x1: 300, y1: 260 };
      const r = await applyPdfEdits(b, 0, [{ kind: "addText", box, text: "ROTATED", size: 12 }, { kind: "addImage", box, bytes: png }], { contentHash: o.contentHash, ...fonts });
      const it = (await items(r.bytes)).find((i) => i.str.includes("ROTATED"))!;
      // /Rotate xoay theo chiều kim đồng hồ khi hiển thị: hướng chữ trên màn hình = hướng trong trang − Rotate = 0.
      const dir = Math.round((Math.atan2(it.t[1], it.t[0]) * 180) / Math.PI);
      expect((((dir - rot) % 360) + 360) % 360).toBe(0);
      const o2 = await listPageObjects(r.bytes, 0);
      expect(o2.added).toHaveLength(2);
      for (const a of o2.added) {
        expect(a.box.x0).toBeGreaterThanOrEqual(box.x0 - 1);
        expect(a.box.x1).toBeLessThanOrEqual(box.x1 + 1);
        expect(a.box.y0).toBeGreaterThanOrEqual(box.y0 - 1);
        expect(a.box.y1).toBeLessThanOrEqual(box.y1 + 1);
      }
      const img = o2.added.find((a) => a.kind === "image")!;
      const ratio = (img.box.y1 - img.box.y0) / (img.box.x1 - img.box.x0);
      // Ảnh đứng thẳng trên màn hình: trang xoay 90/270 thì rộng/cao trong không gian trang đổi chỗ.
      expect(ratio).toBeCloseTo(rot === 180 ? pngH / pngW : pngW / pngH, 1);
      // Sửa lại sau khi mở: vẫn đúng hướng
      const t = o2.added.find((a) => a.kind === "text")!;
      const r2 = await applyPdfEdits(r.bytes, 0, [{ kind: "editAdded", id: t.id, text: "ĐÃ SỬA" }], { contentHash: o2.contentHash, ...fonts });
      const it2 = (await items(r2.bytes)).find((i) => i.str.includes("SỬA"))!;
      expect(Math.round((Math.atan2(it2.t[1], it2.t[0]) * 180) / Math.PI)).toBe(dir);
    });
  }
});

describe("Rà soát 4 · độ phức tạp đọc khối", () => {
  const d = Buffer.from(JSON.stringify({ k: "img" })).toString("hex");
  const pg = (content: string) => pageWith(content, (doc) => ({ Font: { F1: helvRef(doc) } }));
  it("20 nghìn BDC /TkAdd chưa đóng: tuyến tính", async () => {
    const b = await pg(`q /TkAdd <</D <${d}>>> BDC\n`.repeat(20000));
    const t = Date.now();
    expect((await listPageObjects(b, 0)).added).toHaveLength(0);
    expect(Date.now() - t).toBeLessThan(5000);
  }, 30_000);
  it("20 nghìn khối × chữ: tuyến tính", async () => {
    const b = await pg(`q /TkAdd <</D <${d}>>> BDC EMC Q BT /F1 1 Tf (a) Tj ET\n`.repeat(20000));
    const t = Date.now();
    expect((await listPageObjects(b, 0)).runs).toHaveLength(20000);
    expect(Date.now() - t).toBeLessThan(8000);
  }, 30_000);
});
