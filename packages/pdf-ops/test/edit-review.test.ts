import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import zlib from "node:zlib";
import fontkit from "@pdf-lib/fontkit";
import { PDFDict, PDFDocument, PDFName, PDFRawStream, type PDFRef } from "pdf-lib";
import { describe, expect, it } from "vitest";
import { applyPdfEdits, listPageObjects, parseContent } from "../src";

/**
 * PDF-04 · hồi quy cho các lỗi do rà soát độc lập tìm ra (đầu vào dựng lúc chạy, dữ liệu hư cấu).
 */
const tmp = mkdtempSync(path.join(os.tmpdir(), "taki-pdfedit-rv-"));
const fallbackFont = new Uint8Array(readFileSync(path.join(__dirname, "../assets/LiberationSans-Regular.ttf")));
const enc = (s: string) => new TextEncoder().encode(s);
const latin1 = (s: string) => Uint8Array.from(s, (c) => c.charCodeAt(0));

function pdftotext(b: Uint8Array): string {
  const f = path.join(tmp, `t-${Math.random().toString(36).slice(2)}.pdf`);
  writeFileSync(f, b);
  return execFileSync("pdftotext", [f, "-"], { encoding: "utf8" });
}

/** Trang với luồng nội dung và từ điển phông tùy ý. */
async function pageWith(content: Uint8Array | string, fonts: Record<string, (doc: PDFDocument) => PDFRef | number>, opts: { filter?: string; raw?: Uint8Array } = {}) {
  const doc = await PDFDocument.create();
  const page = doc.addPage([400, 300]);
  const ctx = doc.context;
  const fontDict = ctx.obj({});
  for (const [k, mk] of Object.entries(fonts)) {
    const v = mk(doc);
    fontDict.set(PDFName.of(k), typeof v === "number" ? ctx.obj(v) : v);
  }
  page.node.set(PDFName.of("Resources"), ctx.obj({ Font: fontDict }));
  const bytes = typeof content === "string" ? latin1(content) : content;
  const stream = opts.raw ? PDFRawStream.of(ctx.obj({ Filter: opts.filter ?? "FlateDecode", Length: opts.raw.length }), opts.raw) : ctx.flateStream(bytes);
  page.node.set(PDFName.of("Contents"), ctx.register(stream));
  return doc.save({ useObjectStreams: false });
}

const simpleFont = (base: string, extra: Record<string, unknown> = {}) => (doc: PDFDocument) => doc.context.register(doc.context.obj({ Type: "Font", Subtype: "Type1", BaseFont: base, ...extra }));

describe("Rà soát PDF-04 · luồng nội dung", () => {
  it("hàng trăm nghìn toán hạng thừa: tuyến tính (trước đây O(n·4096))", () => {
    const b = enc("1 ".repeat(400_000) + "Q");
    const t0 = Date.now();
    const ops = parseContent(b);
    expect(Date.now() - t0).toBeLessThan(1500);
    expect(ops.at(-1)?.op).toBe("Q");
  });

  it("200 nghìn ')' '{' '}' lạc chỗ: không tràn ngăn xếp, không ném", () => {
    const b = enc(")".repeat(100_000) + "{}".repeat(50_000) + " q Q");
    expect(parseContent(b).map((o) => o.op)).toEqual(["q", "Q"]);
  });

  it("ảnh nội tuyến có ' EI ' giả trong dữ liệu nhị phân: không cắt sớm", () => {
    const data = Uint8Array.from([0x01, 0x20, 0x45, 0x49, 0x20, 0xff, 0xfe, 0x00, 0x01]);
    const b = new Uint8Array([...enc("q BI /W 9 /H 1 /BPC 8 /CS /G ID "), ...data, ...enc(" EI Q")]);
    const ops = parseContent(b);
    expect(ops.map((o) => o.op)).toEqual(["q", "BI", "Q"]);
    expect(ops[1].inlineData).toEqual(data);
  });
});

describe("Rà soát PDF-04 · phông", () => {
  it("/W và bfrange chồng nhau hàng chục nghìn lần: đọc trang nhanh (trước đây treo hàng phút)", async () => {
    const b = await pageWith("BT /F1 12 Tf 10 10 Td <00410042> Tj ET", {
      F1: (doc) => {
        const ctx = doc.context;
        const W = Array.from({ length: 20_000 }, () => [0, 65535, 500]).flat();
        const cmap = "/CIDInit /ProcSet findresource begin 12 dict begin begincmap 1 begincodespacerange <0000> <FFFF> endcodespacerange\n" + "100 beginbfrange\n" + "<0000> <FFFF> <0041>\n".repeat(20_000) + "endbfrange endcmap end end";
        const tu = ctx.register(ctx.flateStream(enc(cmap)));
        const desc = ctx.obj({ Type: "Font", Subtype: "CIDFontType2", BaseFont: "Fake", CIDSystemInfo: { Registry: ctx.obj("Adobe") as never, Ordering: ctx.obj("Identity") as never, Supplement: 0 }, W });
        return ctx.register(ctx.obj({ Type: "Font", Subtype: "Type0", BaseFont: "Fake", Encoding: "Identity-H", DescendantFonts: [ctx.register(desc)], ToUnicode: tu }));
      },
    });
    const t0 = Date.now();
    const o = await listPageObjects(b, 0);
    expect(Date.now() - t0).toBeLessThan(3000);
    expect(o.runs).toHaveLength(1);
  });

  it("Identity-H với ToUnicode khai codespace 1 byte: mã vẫn 2 byte", async () => {
    const b = await pageWith("BT /F1 12 Tf 10 10 Td <00410042> Tj ET", {
      F1: (doc) => {
        const ctx = doc.context;
        const cmap = "begincmap 1 begincodespacerange <00> <FF> endcodespacerange 2 beginbfchar <0041> <0058> <0042> <0059> endbfchar endcmap";
        const desc = ctx.obj({ Type: "Font", Subtype: "CIDFontType2", BaseFont: "Fake", DW: 600 });
        return ctx.register(ctx.obj({ Type: "Font", Subtype: "Type0", BaseFont: "Fake", Encoding: "Identity-H", DescendantFonts: [ctx.register(desc)], ToUnicode: ctx.register(ctx.flateStream(enc(cmap))) }));
      },
    });
    const o = await listPageObjects(b, 0);
    expect(o.runs[0].text).toBe("XY");
  });

  it("Times-Roman không khai /Encoding: đọc và ghi theo StandardEncoding (’ là mã 0x27)", async () => {
    const b = await pageWith("BT /F1 18 Tf 40 200 Td (it'll) Tj ET", { F1: simpleFont("Times-Roman") });
    const o = await listPageObjects(b, 0);
    expect(o.runs[0].text).toBe("it’ll");
    const r = await applyPdfEdits(b, 0, [{ kind: "text", id: o.runs[0].id, text: "don’t" }], { contentHash: o.contentHash, fallbackFont });
    expect(r.inPlace).toBe(1);
    expect(pdftotext(r.bytes)).toContain("don’t");
    // Chữ có trong WinAnsi nhưng KHÔNG có trong StandardEncoding (é) → phông thay thế, không ghi mã sai.
    const r2 = await applyPdfEdits(b, 0, [{ kind: "text", id: o.runs[0].id, text: "café" }], { contentHash: o.contentHash, fallbackFont });
    expect(r2.substituted).toBe(1);
    expect(pdftotext(r2.bytes)).toContain("café");
  });

  it("phông Symbol / ZapfDingbats (bảng mã dựng sẵn): không sửa tại chỗ, dùng phông thay thế", async () => {
    const b = await pageWith("BT /F1 14 Tf 40 200 Td (abc) Tj ET", { F1: simpleFont("Symbol") });
    const o = await listPageObjects(b, 0);
    const r = await applyPdfEdits(b, 0, [{ kind: "text", id: o.runs[0].id, text: "abc" }], { contentHash: o.contentHash, fallbackFont });
    expect(r.inPlace).toBe(0);
    expect(r.substituted).toBe(1);
  });

  it("phông nhúng subset: chỉ sửa tại chỗ với glyph đã được vẽ trên trang (không tin /Widths)", async () => {
    const doc = await PDFDocument.create();
    doc.registerFontkit(fontkit);
    const page = doc.addPage([400, 300]);
    const f = await doc.embedFont(fallbackFont, { subset: true });
    page.drawText("Bao gia", { x: 40, y: 200, size: 18, font: f });
    const b = await doc.save({ useObjectStreams: false });
    const o = await listPageObjects(b, 0);
    const ok = await applyPdfEdits(b, 0, [{ kind: "text", id: o.runs[0].id, text: "Bia gao" }], { contentHash: o.contentHash, fallbackFont });
    expect(ok.inPlace).toBe(1);
    const sub = await applyPdfEdits(b, 0, [{ kind: "text", id: o.runs[0].id, text: "Bao gia moi" }], { contentHash: o.contentHash, fallbackFont });
    expect(sub.substituted).toBe(1);
    expect(pdftotext(sub.bytes)).toContain("Bao gia moi");
  });

  it("Type3: độ rộng theo FontMatrix; không cho sửa (báo rõ)", async () => {
    const b = await pageWith("BT /T3 10 Tf 100 100 Td (AA) Tj ET", {
      T3: (doc) => {
        const ctx = doc.context;
        const proc = ctx.register(ctx.flateStream(enc("50 0 d0 0 0 50 50 re f")));
        return ctx.register(ctx.obj({ Type: "Font", Subtype: "Type3", FontBBox: [0, 0, 50, 50], FontMatrix: [0.01, 0, 0, 0.01, 0, 0], CharProcs: { A: proc }, Encoding: { Type: "Encoding", Differences: [65, PDFName.of("A")] }, FirstChar: 65, LastChar: 65, Widths: [50] }));
      },
    });
    const o = await listPageObjects(b, 0);
    expect(o.runs[0].editable).toBe(false);
    // 2 glyph × 50 × 0,01 × 10 pt = 10 pt
    expect(o.runs[0].box.x1 - o.runs[0].box.x0).toBeCloseTo(10, 1);
    await expect(applyPdfEdits(b, 0, [{ kind: "deleteText", id: o.runs[0].id }], { contentHash: o.contentHash, fallbackFont })).rejects.toMatchObject({ detail: "pdf.type3" });
  });

  it("mục Font/XObject sai kiểu: bỏ qua, không ném", async () => {
    const b = await pageWith("BT /F1 12 Tf 10 10 Td (x) Tj ET /Im0 Do", { F1: () => 5 });
    const o = await listPageObjects(b, 0);
    expect(o.runs).toHaveLength(1);
    expect(o.images).toHaveLength(0);
  });
});

describe("Rà soát PDF-04 · luồng không đọc được / quá lớn / tài nguyên dùng chung", () => {
  it("bộ lọc không giải mã được → từ chối sửa (không bỏ qua im lặng)", async () => {
    const b = await pageWith("", { F1: simpleFont("Helvetica") }, { filter: "Foo", raw: enc("BT /F1 12 Tf (x) Tj ET") });
    await expect(listPageObjects(b, 0)).rejects.toMatchObject({ detail: "pdf.contentFilter" });
  });

  it("bom Flate trong luồng nội dung (> 64 MB) → từ chối nhanh", async () => {
    const z = new Uint8Array(zlib.deflateSync(Buffer.alloc(70 * 1024 * 1024, 0x20)));
    const b = await pageWith("", {}, { raw: z });
    const t0 = Date.now();
    await expect(listPageObjects(b, 0)).rejects.toMatchObject({ detail: "pdf.contentTooLarge" });
    expect(Date.now() - t0).toBeLessThan(5000);
  });

  for (const how of ["sharedRef", "inherited"] as const) {
    it(`phông thay thế không làm đổi tài nguyên của trang khác (${how})`, async () => {
      const doc = await PDFDocument.create();
      const ctx = doc.context;
      const helv = ctx.register(ctx.obj({ Type: "Font", Subtype: "Type1", BaseFont: "Helvetica", Encoding: "WinAnsiEncoding" }));
      const res = ctx.obj({ Font: ctx.obj({ F1: helv }) });
      const p1 = doc.addPage([400, 300]);
      const p2 = doc.addPage([400, 300]);
      if (how === "sharedRef") {
        const ref = ctx.register(res);
        p1.node.set(PDFName.of("Resources"), ref);
        p2.node.set(PDFName.of("Resources"), ref);
      } else {
        p1.node.delete(PDFName.of("Resources"));
        p2.node.delete(PDFName.of("Resources"));
        doc.catalog.Pages().set(PDFName.of("Resources"), res);
      }
      for (const p of [p1, p2]) p.node.set(PDFName.of("Contents"), ctx.register(ctx.flateStream(latin1("BT /F1 14 Tf 40 200 Td (Bao gia) Tj ET"))));
      const b = await doc.save({ useObjectStreams: false });
      const o = await listPageObjects(b, 0);
      const r = await applyPdfEdits(b, 0, [{ kind: "text", id: o.runs[0].id, text: "Bảng giá" }], { contentHash: o.contentHash, fallbackFont });
      expect(r.substituted).toBe(1);
      const out = await PDFDocument.load(r.bytes);
      const fontKeys = (i: number) => {
        const pg = out.getPage(i).node;
        const R = pg.lookup(PDFName.of("Resources"));
        const resDict = R instanceof PDFDict ? R : (out.catalog.Pages().lookup(PDFName.of("Resources")) as PDFDict);
        return (resDict.lookup(PDFName.of("Font")) as PDFDict).keys().map((k) => k.asString());
      };
      expect(fontKeys(0).some((k) => k.startsWith("/TkSub"))).toBe(true);
      expect(fontKeys(1)).toEqual(["/F1"]);
      const pagesRes = out.catalog.Pages().lookup(PDFName.of("Resources"));
      if (pagesRes instanceof PDFDict) expect((pagesRes.lookup(PDFName.of("Font")) as PDFDict).keys().map((k) => k.asString())).toEqual(["/F1"]);
      const txt = pdftotext(r.bytes).split("\f");
      expect(txt[0]).toContain("Bảng giá");
      expect(txt[1]).toContain("Bao gia");
    });
  }
});
