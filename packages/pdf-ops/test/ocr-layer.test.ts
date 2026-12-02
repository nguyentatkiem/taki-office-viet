import { execFileSync } from "node:child_process";
import { existsSync, mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { PDFDocument, PDFName, PDFString, degrees } from "pdf-lib";
import { describe, expect, it } from "vitest";
import { MAX_WORDS_PER_PAGE, addOcrTextLayer, hasSignature, applyAffine, invertAffine, normalizeOcr, ocrLayerPreflight, ocrLayerWords, viewportTransform, type Affine, type OcrLayerWord } from "../src/index";

const root = path.resolve(__dirname, "../../..");
const FONT = new Uint8Array(readFileSync(path.join(__dirname, "../assets/JetBrainsMono-Regular.ttf")));

interface Item {
  str: string;
  x: number;
  y: number;
}

async function pdfjsDoc(bytes: Uint8Array) {
  const pdfjs = await import("pdfjs-dist/legacy/build/pdf.mjs");
  return pdfjs.getDocument({ data: bytes.slice(), isEvalSupported: false, disableFontFace: true, useSystemFonts: false }).promise;
}

/** Chữ của trang theo pdf.js: chuỗi + gốc (không gian người dùng). */
async function items(bytes: Uint8Array, page = 0): Promise<Item[]> {
  const doc = await pdfjsDoc(bytes);
  const tc = await (await doc.getPage(page + 1)).getTextContent();
  const out = tc.items.filter((it) => "str" in it && it.str.trim()).map((it) => {
    const t = (it as { transform: number[] }).transform;
    return { str: (it as { str: string }).str, x: t[4], y: t[5] };
  });
  await doc.destroy();
  return out;
}

const pdftotext = (() => {
  try {
    execFileSync("pdftotext", ["-v"], { stdio: "ignore" });
    return true;
  } catch {
    return false;
  }
})();
function externalText(bytes: Uint8Array): string {
  const dir = mkdtempSync(path.join(os.tmpdir(), "taki-ocrlayer-"));
  const f = path.join(dir, "a.pdf");
  writeFileSync(f, bytes);
  return execFileSync("pdftotext", ["-enc", "UTF-8", f, "-"]).toString("utf8");
}

/** Trang "scan" trống có CropBox/Rotate tùy chọn; nội dung gốc cố tình để lại một `cm` chưa đóng. */
async function scanPdf(opts: { rotate?: number; crop?: [number, number, number, number]; dirtyCtm?: boolean } = {}) {
  const doc = await PDFDocument.create();
  const page = doc.addPage([600, 800]);
  if (opts.crop) page.setCropBox(opts.crop[0], opts.crop[1], opts.crop[2] - opts.crop[0], opts.crop[3] - opts.crop[1]);
  if (opts.rotate) page.setRotation(degrees(opts.rotate));
  if (opts.dirtyCtm) {
    const s = doc.context.register(doc.context.flateStream("2 0 0 2 100 100 cm 0 0 1 rg 0 0 10 10 re f"));
    page.node.set(PDFName.of("Contents"), s);
  }
  return { bytes: await doc.save(), page };
}

/** Từ đặt tại hộp PDF mong muốn → hộp pixel qua ma trận pdf.js (như khi ảnh được dựng rồi OCR). */
function wordAt(text: string, pdfRect: { x: number; y: number; w: number; h: number }, toImage: Affine): OcrLayerWord {
  const pts = [
    applyAffine(toImage, pdfRect.x, pdfRect.y),
    applyAffine(toImage, pdfRect.x + pdfRect.w, pdfRect.y + pdfRect.h),
  ];
  const xs = pts.map((p) => p[0]);
  const ys = pts.map((p) => p[1]);
  return { text, bbox: { x0: Math.min(...xs), y0: Math.min(...ys), x1: Math.max(...xs), y1: Math.max(...ys) } };
}

const WORDS = ["CỘNG", "HÒA", "XÃ", "HỘI", "CHỦ", "NGHĨA", "VIỆT", "NAM"];

describe("PDF tìm kiếm được sau OCR — lớp chữ vô hình", () => {
  it("ma trận viewport khớp pdf.js cho mọi góc xoay và CropBox lệch gốc", async () => {
    for (const rot of [0, 90, 180, 270]) {
      const { bytes } = await scanPdf({ rotate: rot, crop: [30, 40, 530, 760] });
      const doc = await pdfjsDoc(bytes);
      const vp = (await doc.getPage(1)).getViewport({ scale: 200 / 72 });
      const mine = viewportTransform([30, 40, 530, 760], rot, 200 / 72);
      mine.forEach((v, i) => expect(v).toBeCloseTo(vp.transform[i], 6));
      await doc.destroy();
    }
  });

  for (const rot of [0, 90, 180, 270]) {
    it(`chữ tiếng Việt đúng thứ tự, nằm trong hộp từ — xoay ${rot}°, CropBox lệch`, async () => {
      const crop: [number, number, number, number] = [30, 40, 530, 760];
      const { bytes } = await scanPdf({ rotate: rot, crop, dirtyCtm: true });
      const scale = 200 / 72;
      const toImage = viewportTransform(crop, rot, scale);
      // Đặt các từ theo hướng hiển thị: một dòng, từ trái sang phải trong ảnh.
      const rects = WORDS.map((_, i) => {
        // hộp theo pixel ảnh rồi đổi ngược ra PDF để có hộp PDF mong đợi
        const px0 = 60 + i * 110, py0 = 120;
        const inv = invertAffine(toImage);
        const a = applyAffine(inv, px0, py0);
        const b = applyAffine(inv, px0 + 90, py0 + 40);
        return { x: Math.min(a[0], b[0]), y: Math.min(a[1], b[1]), w: Math.abs(b[0] - a[0]), h: Math.abs(b[1] - a[1]) };
      });
      const words = WORDS.map((t, i) => wordAt(t, rects[i], toImage));
      const r = await addOcrTextLayer(bytes, [{ page: 0, words, imageToPdf: invertAffine(toImage) }], FONT);
      expect(r.pagesWritten).toBe(1);
      expect(r.wordsWritten).toBe(WORDS.length);
      expect(r.droppedChars).toEqual([]);
      const got = await items(r.bytes);
      expect(got.map((g) => g.str)).toEqual(WORDS);
      got.forEach((g, i) => {
        const R = rects[i];
        expect(g.x).toBeGreaterThanOrEqual(R.x - 1);
        expect(g.x).toBeLessThanOrEqual(R.x + R.w + 1);
        expect(g.y).toBeGreaterThanOrEqual(R.y - 1);
        expect(g.y).toBeLessThanOrEqual(R.y + R.h + 1);
      });
      if (pdftotext) expect(externalText(r.bytes).replace(/\s+/g, " ")).toContain("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM");
    });
  }

  it("chữ vô hình (Tr 3), nội dung gốc được bọc q…Q, không chạy lại lên trang đã có lớp OCR", async () => {
    const { bytes } = await scanPdf({ dirtyCtm: true });
    const toImage = viewportTransform([0, 0, 600, 800], 0, 2);
    const words = [wordAt("Độc", { x: 50, y: 700, w: 40, h: 14 }, toImage), wordAt("lập", { x: 95, y: 700, w: 35, h: 14 }, toImage)];
    const r = await addOcrTextLayer(bytes, [{ page: 0, words, imageToPdf: invertAffine(toImage) }], FONT);
    const doc = await PDFDocument.load(r.bytes);
    const contents = doc.getPage(0).node.Contents();
    const streams: string[] = [];
    const { PDFArray, decodePDFRawStream } = await import("pdf-lib");
    const arr = contents instanceof PDFArray ? contents.asArray().map((x) => doc.context.lookup(x)) : [contents];
    for (const s of arr) streams.push(Buffer.from(decodePDFRawStream(s as Parameters<typeof decodePDFRawStream>[0]).decode()).toString("latin1"));
    expect(streams[0].trim()).toBe("q");
    expect(streams.join("\n")).toMatch(/3 Tr/);
    expect(streams.join("\n")).toMatch(/Q\s*$/m);
    // Chạy lần hai: không nhân đôi
    const again = await addOcrTextLayer(r.bytes, [{ page: 0, words, imageToPdf: invertAffine(toImage) }], FONT);
    expect(again.pagesWritten).toBe(0);
    expect((await items(again.bytes)).map((x) => x.str).join(" ").replace(/\s+/g, " ")).toBe("Độc lập");
  });

  it("giữ chú thích/liên kết, báo chữ ký số bị vô hiệu, ký tự ngoài phông bị bỏ và báo lại", async () => {
    const doc = await PDFDocument.create();
    const page = doc.addPage([600, 800]);
    const link = doc.context.register(doc.context.obj({ Type: "Annot", Subtype: "Link", Rect: [10, 10, 100, 30], A: { S: "URI", URI: PDFString.of("https://vidu.example") } }));
    page.node.addAnnot(link);
    const sig = doc.context.register(doc.context.obj({ FT: "Sig", T: PDFString.of("ChuKy"), Type: "Annot", Subtype: "Widget", Rect: [300, 100, 500, 150], P: page.ref, V: doc.context.obj({ Type: "Sig" }) }));
    doc.getForm().acroForm.addField(sig);
    page.node.addAnnot(sig);
    const bytes = await doc.save();
    expect(await ocrLayerPreflight(bytes)).toEqual({ encrypted: false, signed: true });
    const toImage = viewportTransform([0, 0, 600, 800], 0, 2);
    const r = await addOcrTextLayer(bytes, [{ page: 0, words: [wordAt("Hà🙂Nội", { x: 50, y: 700, w: 60, h: 14 }, toImage)], imageToPdf: invertAffine(toImage) }], FONT);
    expect(r.warnings).toContain("signatureInvalidated");
    expect(r.droppedChars).toEqual(["🙂"]);
    expect((await items(r.bytes)).map((x) => x.str)).toEqual(["HàNội"]);
    const out = await PDFDocument.load(r.bytes);
    expect(out.getPage(0).node.Annots()?.size()).toBe(2);
  });

  it("phông được nhúng dạng subset (tệp nhỏ)", async () => {
    const { bytes } = await scanPdf();
    const toImage = viewportTransform([0, 0, 600, 800], 0, 2);
    const r = await addOcrTextLayer(bytes, [{ page: 0, words: WORDS.map((w, i) => wordAt(w, { x: 40 + i * 60, y: 700, w: 55, h: 14 }, toImage)), imageToPdf: invertAffine(toImage) }], FONT);
    expect(r.bytes.byteLength - bytes.byteLength).toBeLessThan(60_000);
  });

  it("OCR thật (tesseract, offline) trên trang scan → PDF tìm/sao chép được bằng trình đọc khác", async () => {
    const png = readFileSync(path.join(__dirname, "fixtures/ocr-vi.png"));
    const { createWorker } = await import("tesseract.js");
    const worker = await createWorker("vie", 1, {
      langPath: path.join(root, "node_modules/@tesseract.js-data/vie/4.0.0_best_int"),
      cachePath: path.join(root, "node_modules/.cache/taki-ocr-test"),
      gzip: true,
    });
    let ocr;
    try {
      const { data } = await worker.recognize(png, {}, { blocks: true, text: true });
      ocr = normalizeOcr(0, data as never);
    } finally {
      await worker.terminate();
    }
    // Trang scan: ảnh phủ kín trang A4.
    const doc = await PDFDocument.create();
    const img = await doc.embedPng(png);
    const W = 595, H = (595 * img.height) / img.width;
    doc.addPage([W, H]).drawImage(img, { x: 0, y: 0, width: W, height: H });
    const scanned = await doc.save();
    expect(await items(scanned)).toEqual([]);
    const s = W / img.width;
    const imageToPdf: Affine = [s, 0, 0, -s, 0, H];
    const words = ocr.words.filter((w) => w.bbox).map((w) => ({ text: w.text, bbox: w.bbox! }));
    const r = await addOcrTextLayer(scanned, [{ page: 0, words, imageToPdf }], FONT);
    const text = (await items(r.bytes)).map((x) => x.str).join(" ");
    expect(text).toContain("Việt");
    expect(text).toMatch(/Độc/);
    if (pdftotext) {
      const ext = externalText(r.bytes);
      expect(ext).toMatch(/Việt Nam/);
      expect(ext).toMatch(/Độc lập/);
    }
    expect(existsSync(path.join(__dirname, "fixtures/ocr-vi.png"))).toBe(true);
  }, 120000);

  it("ghép chữ đã sửa bằng LCS: thay 1:1 đúng hộp, phần thêm/bớt từ giữ chữ nhận dạng (không dời sang hộp khác)", () => {
    const bx = (i: number) => ({ x0: i * 10, y0: 0, x1: i * 10 + 8, y1: 10 });
    const mk = (ts: string[]) => normalizeOcr(0, { text: ts.join(" "), words: ts.map((t, i) => ({ text: t, bbox: bx(i) })) });
    const r = mk(["Hà", "Nôi", "ngay", "mai"]);
    const txt = (x: { words: { text: string }[] }) => x.words.map((w) => w.text);
    expect(txt(ocrLayerWords(r, undefined))).toEqual(["Hà", "Nôi", "ngay", "mai"]);
    // Sửa chữ sai, cùng số từ: thay đúng chỗ.
    const a = ocrLayerWords(r, "Hà Nội ngày mai");
    expect(txt(a)).toEqual(["Hà", "Nội", "ngày", "mai"]);
    expect(a).toMatchObject({ editIgnored: false, replaced: 2, kept: 0 });
    // Cùng số từ nhưng xóa một từ và thêm một từ ở chỗ khác: trước đây bị dời chữ sang hộp sai.
    const b = ocrLayerWords(mk(["một", "hai", "ba", "bốn"]), "hai ba bốn năm");
    expect(txt(b)).toEqual(["một", "hai", "ba", "bốn"]);
    expect(b.words.map((w) => w.bbox.x0)).toEqual([0, 10, 20, 30]);
    expect(b.editIgnored).toBe(true);
    // Sửa 1:1 vẫn áp; từ thêm ở cuối không có hộp → bỏ và báo.
    const c = ocrLayerWords(r, "Hà Nội ngày mai nữa");
    expect(c.editIgnored).toBe(true);
    expect(txt(c)).toEqual(["Hà", "Nội", "ngày", "mai"]);
    // Thêm từ giữa đoạn đã sửa: đoạn đó giữ chữ nhận dạng.
    const d = ocrLayerWords(r, "Hà Nội thủ đô ngày mai");
    expect(txt(d)).toEqual(["Hà", "Nôi", "ngay", "mai"]);
    expect(d).toMatchObject({ editIgnored: true, kept: 2 });
    // Sửa ở hai đoạn tách biệt bởi mốc trùng.
    expect(txt(ocrLayerWords(mk(["Cong", "ty", "TNHH", "Vi", "Du"]), "Công ty TNHH Ví Dụ"))).toEqual(["Công", "ty", "TNHH", "Ví", "Dụ"]);
  });

  it("tắt phối chữ: sao chép đúng ://, ..., ==, !=, <=, >=, ->, www (phông có ligature)", async () => {
    const { bytes } = await scanPdf();
    const toImage = viewportTransform([0, 0, 600, 800], 0, 2);
    const ws = ["http://vidu.example", "www.vidu.vn", "...", "a==b", "x!=y", "1<=2", "3>=2", "a->b", "ﬁle"];
    const words = ws.map((w, i) => wordAt(w, { x: 40, y: 760 - i * 20, w: 150, h: 12 }, toImage));
    const r = await addOcrTextLayer(bytes, [{ page: 0, words, imageToPdf: invertAffine(toImage) }], FONT);
    const got = (await items(r.bytes)).map((x) => x.str);
    expect(got).toEqual([...ws.slice(0, -1), "file"]);
    expect(r.droppedChars).toEqual([]);
    if (pdftotext) {
      const ext = externalText(r.bytes).split(/\s+/).filter(Boolean);
      expect(ext).toEqual([...ws.slice(0, -1), "file"]);
    }
    // Tên phông subset chuẩn "ABCDEF+…"
    const raw = Buffer.from(r.bytes).toString("latin1");
    expect(raw).toMatch(/\/BaseFont \/[A-Z]{6}\+JetBrainsMono-Regular/);
  });

  it("trang rất nhiều từ: không tràn ngăn xếp; quá giới hạn thì cắt và báo trang bị cắt", async () => {
    const { bytes } = await scanPdf();
    const toImage = viewportTransform([0, 0, 600, 800], 0, 2);
    const many = (n: number) => Array.from({ length: n }, (_, i) => ({ text: `t${i}`, bbox: { x0: (i % 100) * 11, y0: Math.floor(i / 100) * 6, x1: (i % 100) * 11 + 9, y1: Math.floor(i / 100) * 6 + 5 } }));
    const r1 = await addOcrTextLayer(bytes, [{ page: 0, words: many(15000), imageToPdf: invertAffine(toImage) }], FONT);
    expect(r1.wordsWritten).toBe(15000);
    expect(r1.truncatedPages).toEqual([]);
    const r2 = await addOcrTextLayer(bytes, [{ page: 0, words: many(MAX_WORDS_PER_PAGE + 50), imageToPdf: invertAffine(toImage) }], FONT);
    expect(r2.wordsWritten).toBe(MAX_WORDS_PER_PAGE);
    expect(r2.truncatedPages).toEqual([0]);
  }, 120000);

  it("nhận diện chữ ký: /Kids vòng lặp không treo; /Perms, SigFlags tính là đã ký; trường /Sig trống không tính", async () => {
    const mk = async (f: (doc: PDFDocument) => void) => {
      const doc = await PDFDocument.create();
      doc.addPage([200, 200]);
      f(doc);
      return PDFDocument.load(await doc.save());
    };
    // Vòng lặp /Kids
    const cyc = await mk((doc) => {
      const ref = doc.context.nextRef();
      doc.context.assign(ref, doc.context.obj({ T: PDFString.of("A"), Kids: [ref] }));
      doc.catalog.set(PDFName.of("AcroForm"), doc.context.obj({ Fields: [ref] }));
    });
    expect(hasSignature(cyc)).toBe(false);
    const emptySig = await mk((doc) => {
      const ref = doc.context.register(doc.context.obj({ FT: "Sig", T: PDFString.of("ChuaKy") }));
      doc.catalog.set(PDFName.of("AcroForm"), doc.context.obj({ Fields: [ref] }));
    });
    expect(hasSignature(emptySig)).toBe(false);
    const inherited = await mk((doc) => {
      const kid = doc.context.register(doc.context.obj({ T: PDFString.of("k"), V: doc.context.obj({ Type: "Sig" }) }));
      const parent = doc.context.register(doc.context.obj({ FT: "Sig", T: PDFString.of("p"), Kids: [kid] }));
      doc.catalog.set(PDFName.of("AcroForm"), doc.context.obj({ Fields: [parent] }));
    });
    expect(hasSignature(inherited)).toBe(true);
    const flags = await mk((doc) => doc.catalog.set(PDFName.of("AcroForm"), doc.context.obj({ Fields: [], SigFlags: 3 })));
    expect(hasSignature(flags)).toBe(true);
    const perms = await mk((doc) => doc.catalog.set(PDFName.of("Perms"), doc.context.obj({ DocMDP: doc.context.obj({ Type: "Sig" }) })));
    expect(hasSignature(perms)).toBe(true);
  });
});
