import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import zlib from "node:zlib";
import { describe, expect, it } from "vitest";
import { PDFDocument } from "pdf-lib";
import {
  addOcrTextLayer,
  applyAffine,
  bboxToOriginal,
  composeAffine,
  imageInfo,
  imagesToPdf,
  ImageBatch,
  invertAffine,
  requiresDecode,
  MAX_BATCH_PIXELS,
  normalizeOcr,
  orientationMatrix,
  orientationScore,
  pageSizeFor,
  pickOrientation,
  rotatedToOriginal,
  sniffImage,
  uprightLooksGood,
  viewportTransform,
  MAX_IMAGE_PIXELS,
  type Orientation,
} from "../src/index";

// @napi-rs/canvas có sẵn qua pdfjs-dist (phụ thuộc tùy chọn) — chỉ dùng trong test để dựng/xoay ảnh.
// eslint-disable-next-line @typescript-eslint/no-require-imports
const { createCanvas, loadImage } = require("@napi-rs/canvas") as typeof import("@napi-rs/canvas");

const root = path.resolve(__dirname, "../../..");
const tmp = mkdtempSync(path.join(os.tmpdir(), "taki-img-"));
const font = readFileSync(path.join(__dirname, "../assets/JetBrainsMono-Regular.ttf"));

/** Ảnh hai nửa màu: nửa trên đỏ, nửa dưới xanh; ô đen nhỏ ở góc trên-trái để phân biệt lật gương. */
function twoTone(w: number, h: number) {
  const c = createCanvas(w, h);
  const g = c.getContext("2d");
  g.fillStyle = "#ff0000";
  g.fillRect(0, 0, w, h / 2);
  g.fillStyle = "#0000ff";
  g.fillRect(0, h / 2, w, h / 2);
  g.fillStyle = "#000000";
  g.fillRect(0, 0, w / 5, h / 5);
  return c;
}

/** Chèn đoạn APP1 EXIF (hướng + độ phân giải 300 dpi) ngay sau SOI của JPEG. */
function withExif(jpeg: Uint8Array, orientation: number, dpi = 300): Uint8Array {
  const entries: [number, number, number, number][] = [
    [0x0112, 3, 1, orientation],
    [0x011a, 5, 1, 0], // offset điền sau
    [0x011b, 5, 1, 0],
    [0x0128, 3, 1, 2],
  ];
  const ifdStart = 8;
  const ifdLen = 2 + entries.length * 12 + 4;
  const ratStart = ifdStart + ifdLen;
  const tiff = Buffer.alloc(ratStart + 16);
  tiff.write("MM", 0, "ascii");
  tiff.writeUInt16BE(42, 2);
  tiff.writeUInt32BE(ifdStart, 4);
  tiff.writeUInt16BE(entries.length, ifdStart);
  entries.forEach(([tag, type, count, val], i) => {
    const o = ifdStart + 2 + i * 12;
    tiff.writeUInt16BE(tag, o);
    tiff.writeUInt16BE(type, o + 2);
    tiff.writeUInt32BE(count, o + 4);
    if (type === 3) tiff.writeUInt16BE(val, o + 8);
    else tiff.writeUInt32BE(tag === 0x011a ? ratStart : ratStart + 8, o + 8);
  });
  tiff.writeUInt32BE(dpi, ratStart);
  tiff.writeUInt32BE(1, ratStart + 4);
  tiff.writeUInt32BE(dpi, ratStart + 8);
  tiff.writeUInt32BE(1, ratStart + 12);
  const payload = Buffer.concat([Buffer.from("Exif\0\0", "binary"), tiff]);
  const seg = Buffer.alloc(4);
  seg.writeUInt16BE(0xffe1, 0);
  seg.writeUInt16BE(payload.length + 2, 2);
  return new Uint8Array(Buffer.concat([Buffer.from(jpeg.subarray(0, 2)), seg, payload, Buffer.from(jpeg.subarray(2))]));
}

/** Dựng trang PDF bằng poppler (trình đọc độc lập) rồi đọc màu điểm ảnh. */
async function renderPage(pdf: Uint8Array, dpi = 36) {
  const f = path.join(tmp, `r-${Math.random().toString(36).slice(2)}.pdf`);
  writeFileSync(f, pdf);
  execFileSync("pdftoppm", ["-png", "-r", String(dpi), "-f", "1", "-l", "1", f, f]);
  const png = readFileSync(`${f}-1.png`);
  const img = await loadImage(png);
  const c = createCanvas(img.width, img.height);
  const g = c.getContext("2d");
  g.drawImage(img, 0, 0);
  const at = (fx: number, fy: number) => {
    const d = g.getImageData(Math.floor(fx * (img.width - 1)), Math.floor(fy * (img.height - 1)), 1, 1).data;
    return d[0] > 200 && d[2] < 80 ? "red" : d[2] > 200 && d[0] < 80 ? "blue" : d[0] < 60 && d[1] < 60 && d[2] < 60 ? "black" : `rgb(${d[0]},${d[1]},${d[2]})`;
  };
  return { w: img.width, h: img.height, at };
}

// ---- Dựng tệp ảnh tối thiểu cho các ca biên (theo repro của bên rà soát) ----
const chunk = (type: string, data: Buffer) => {
  const l = Buffer.alloc(4);
  l.writeUInt32BE(data.length);
  const td = Buffer.concat([Buffer.from(type), data]);
  const c = Buffer.alloc(4);
  c.writeUInt32BE(zlib.crc32(td) >>> 0);
  return Buffer.concat([l, td, c]);
};
const PNG_SIG = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
const ihdr = (w: number, h: number) => {
  const d = Buffer.alloc(13);
  d.writeUInt32BE(w);
  d.writeUInt32BE(h, 4);
  d[8] = 8;
  d[9] = 6;
  return chunk("IHDR", d);
};
const fctl = (seq: number, w: number, h: number) => {
  const d = Buffer.alloc(26);
  d.writeUInt32BE(seq);
  d.writeUInt32BE(w, 4);
  d.writeUInt32BE(h, 8);
  d.writeUInt16BE(1, 20);
  d.writeUInt16BE(10, 22);
  return chunk("fcTL", d);
};
function apng(w: number, h: number, frames: number, frameW = w, frameH = h): Uint8Array {
  const parts = [PNG_SIG, ihdr(w, h)];
  const ac = Buffer.alloc(8);
  ac.writeUInt32BE(frames + 1);
  parts.push(chunk("acTL", ac));
  let seq = 0;
  parts.push(fctl(seq++, w, h), chunk("IDAT", zlib.deflateSync(Buffer.alloc((w * 4 + 1) * h))));
  for (let i = 0; i < frames; i++) {
    const s = Buffer.alloc(4);
    s.writeUInt32BE(seq + 1);
    parts.push(fctl(seq, frameW, frameH), chunk("fdAT", Buffer.concat([s, zlib.deflateSync(Buffer.alloc((frameW * 4 + 1) * frameH))])));
    seq += 2;
  }
  parts.push(chunk("IEND", Buffer.alloc(0)));
  return new Uint8Array(Buffer.concat(parts));
}
const sof = (mk: number, h: number, w: number, precision = 8) => Buffer.from([0xff, mk, 0, 11, precision, h >> 8, h & 255, w >> 8, w & 255, 1, 1, 0x11, 0]);
const jpegWith = (...sofs: Buffer[]) => new Uint8Array(Buffer.concat([Buffer.from([0xff, 0xd8]), ...sofs, Buffer.from([0xff, 0xda, 0, 8, 1, 1, 0, 0, 0x3f, 0, 0xff, 0xd9])]));
function gif(screenW: number, screenH: number, frameW: number, frameH: number): Uint8Array {
  const lsd = Buffer.alloc(7);
  lsd.writeUInt16LE(screenW);
  lsd.writeUInt16LE(screenH, 2);
  lsd[4] = 0x80;
  const id = Buffer.alloc(10);
  id[0] = 0x2c;
  id.writeUInt16LE(frameW, 5);
  id.writeUInt16LE(frameH, 7);
  return new Uint8Array(Buffer.concat([Buffer.from("GIF89a"), lsd, Buffer.from([0, 0, 0, 255, 255, 255]), id, Buffer.from([2, 2, 0x44, 0x01, 0, 0x3b])]));
}

describe("ảnh → PDF: ca biên từ rà soát", () => {
  it("APNG: nhận ra ảnh động → phải giải mã khung đầu bằng trình duyệt, không đặt thẳng (pdf-lib giải mã mọi khung)", async () => {
    const a = apng(40, 30, 3);
    const info = imageInfo(a);
    expect(info.animated).toBe(true);
    expect(requiresDecode(info)).toBe(true);
    const t = Date.now();
    await expect(new ImageBatch().add({ bytes: a })).rejects.toMatchObject({ code: "FORMAT_UNSUPPORTED", detail: "image.animated" });
    expect(Date.now() - t).toBeLessThan(500);
    // Khung hình lớn hơn khung ảnh khai báo → tệp hỏng.
    expect(() => imageInfo(apng(40, 30, 1, 5000, 5000))).toThrow(expect.objectContaining({ code: "INVALID_FILE" }));
    // PNG thường: không phải ảnh động, đặt thẳng được.
    const png = new Uint8Array(await createCanvas(10, 10).encode("png"));
    expect(requiresDecode(imageInfo(png))).toBe(false);
  });

  it("JPEG: chỉ một SOF; nhiều SOF bị từ chối; SOF số học/lossless/12-bit phải giải mã bằng trình duyệt", () => {
    const base = imageInfo(jpegWith(sof(0xc0, 100, 200)));
    expect(base).toMatchObject({ width: 200, height: 100 });
    expect(requiresDecode(base)).toBe(false);
    expect(requiresDecode(imageInfo(jpegWith(sof(0xc2, 10, 10))))).toBe(false); // progressive 8-bit
    expect(() => imageInfo(jpegWith(sof(0xc0, 30000, 30000), sof(0xc0, 100, 100)))).toThrow(expect.objectContaining({ code: "INVALID_FILE" }));
    for (const mk of [0xc3, 0xc9, 0xca, 0xcb]) expect(requiresDecode(imageInfo(jpegWith(sof(mk, 10, 10)))), mk.toString(16)).toBe(true);
    expect(requiresDecode(imageInfo(jpegWith(sof(0xc1, 10, 10, 12))))).toBe(true);
  });

  it("GIF lấy kích thước lớn nhất giữa màn hình logic và các khung; BMP đầu OS/2 12 byte", () => {
    expect(imageInfo(gif(1, 1, 30000, 30000))).toMatchObject({ width: 30000, height: 30000 });
    expect(() => assertImageSizeOf(gif(1, 1, 30000, 30000))).toThrow(expect.objectContaining({ detail: "image.tooLarge" }));
    expect(imageInfo(gif(64, 32, 10, 10))).toMatchObject({ width: 64, height: 32 });
    const os2 = Buffer.alloc(26);
    os2.write("BM", 0, "ascii");
    os2.writeUInt32LE(12, 14);
    os2.writeUInt16LE(640, 18);
    os2.writeUInt16LE(480, 20);
    expect(imageInfo(new Uint8Array(os2))).toMatchObject({ kind: "bmp", width: 640, height: 480 });
  });

  it("ảnh điện thoại 72/96 dpi lớn → khổ A4 (không phải trang hàng mét); trang luôn ≤ 14.400 pt", () => {
    const phone = pageSizeFor({ kind: "jpeg", width: 4032, height: 3024, dpiX: 72, dpiY: 72, orientation: 1 });
    // Vừa khổ A4 ngang (4:3 → chạm cạnh ngắn 595 pt).
    expect(phone.width).toBeLessThanOrEqual(841.9);
    expect(phone.height).toBeCloseTo(595.28, 1);
    const ninetysix = pageSizeFor({ kind: "png", width: 3000, height: 4000, dpiX: 96, dpiY: 96, orientation: 1 });
    expect(ninetysix.height).toBeLessThanOrEqual(841.9);
    // Ảnh nhỏ 72 dpi (ảnh chụp màn hình…) giữ khổ thật.
    expect(pageSizeFor({ kind: "png", width: 720, height: 360, dpiX: 72, dpiY: 72, orientation: 1 }).width).toBeCloseTo(720);
    const huge = pageSizeFor({ kind: "png", width: 9000, height: 400, dpiX: 30, dpiY: 30, orientation: 1 });
    expect(Math.max(huge.width, huge.height)).toBeLessThanOrEqual(14400);
  });

  it("ngân sách điểm ảnh cho cả lần mở", () => {
    const b = new ImageBatch();
    b.reserve(10000, 10000);
    expect(() => {
      for (let i = 0; i < 10; i++) b.reserve(10000, 10000);
    }).toThrow(expect.objectContaining({ detail: "image.batchTooLarge" }));
    expect(MAX_BATCH_PIXELS).toBeGreaterThan(1e8);
  });
});

function assertImageSizeOf(b: Uint8Array) {
  const info = imageInfo(b);
  if (info.width * info.height > MAX_IMAGE_PIXELS) throw Object.assign(new Error("tooLarge"), { detail: "image.tooLarge" });
}

describe("ảnh → PDF", () => {
  it("nhận diện ảnh theo byte đầu, đọc kích thước và DPI (PNG pHYs, JPEG JFIF/EXIF, WebP)", async () => {
    const c = twoTone(300, 200);
    const png = new Uint8Array(await c.encode("png"));
    const jpg = new Uint8Array(await c.encode("jpeg"));
    const webp = new Uint8Array(await c.encode("webp"));
    expect(sniffImage(png)).toBe("png");
    expect(sniffImage(jpg)).toBe("jpeg");
    expect(sniffImage(webp)).toBe("webp");
    expect(sniffImage(new Uint8Array([0x49, 0x49, 42, 0]))).toBe("tiff");
    expect(sniffImage(new TextEncoder().encode("%PDF-1.7"))).toBeNull();
    expect(imageInfo(png)).toMatchObject({ kind: "png", width: 300, height: 200, orientation: 1 });
    expect(imageInfo(jpg)).toMatchObject({ kind: "jpeg", width: 300, height: 200 });
    expect(imageInfo(webp)).toMatchObject({ kind: "webp", width: 300, height: 200 });
    const ex = imageInfo(withExif(jpg, 6, 300));
    expect(ex).toMatchObject({ orientation: 6, dpiX: 300, dpiY: 300 });
    // PNG có pHYs 200 dpi (7874 điểm/mét)
    const phys = Buffer.alloc(21);
    phys.writeUInt32BE(9, 0);
    phys.write("pHYs", 4, "ascii");
    phys.writeUInt32BE(7874, 8);
    phys.writeUInt32BE(7874, 12);
    phys[16] = 1;
    const withPhys = Buffer.concat([Buffer.from(png.subarray(0, 33)), phys, Buffer.from(png.subarray(33))]);
    expect(Math.round(imageInfo(new Uint8Array(withPhys)).dpiX!)).toBe(200);
  });

  it("kích thước trang theo DPI; không DPI → 96 dpi, thu vào A4; EXIF 5–8 đổi chiều", () => {
    expect(pageSizeFor({ kind: "png", width: 2480, height: 3508, dpiX: 300, dpiY: 300, orientation: 1 })).toEqual({ width: expect.closeTo(595.2, 0) as unknown as number, height: expect.closeTo(841.9, 0) as unknown as number });
    const s = pageSizeFor({ kind: "png", width: 960, height: 480, orientation: 1 });
    expect(s.width).toBeCloseTo(720);
    expect(s.height).toBeCloseTo(360);
    const big = pageSizeFor({ kind: "jpeg", width: 6000, height: 4000, orientation: 1 });
    expect(big.width).toBeCloseTo(841.89, 1); // ngang → A4 ngang
    expect(big.height).toBeLessThanOrEqual(595.3);
    const rot = pageSizeFor({ kind: "jpeg", width: 3000, height: 1500, dpiX: 300, dpiY: 300, orientation: 6 });
    expect(rot.width).toBeCloseTo(360);
    expect(rot.height).toBeCloseTo(720);
  });

  it("chặn ảnh quá nhiều điểm ảnh TRƯỚC khi giải mã (bom giải nén)", async () => {
    // PNG tí hon khai báo 20.000 × 20.000 trong IHDR.
    const png = new Uint8Array(await twoTone(4, 4).encode("png"));
    const evil = Buffer.from(png);
    evil.writeUInt32BE(20000, 16);
    evil.writeUInt32BE(20000, 20);
    expect(20000 * 20000).toBeGreaterThan(MAX_IMAGE_PIXELS);
    await expect(imagesToPdf([{ bytes: new Uint8Array(evil) }])).rejects.toMatchObject({ code: "FORMAT_UNSUPPORTED", detail: "image.tooLarge" });
    await expect(imagesToPdf([{ bytes: new Uint8Array([1, 2, 3]) }])).rejects.toMatchObject({ code: "FORMAT_UNSUPPORTED" });
  });

  it("ma trận hướng EXIF: điểm ảnh góc trên-trái nằm đúng chỗ trên trang (cả 8 hướng)", () => {
    // Góc trên-trái ảnh lưu = (u=0, v=1) trong ô đơn vị; vị trí hiển thị mong đợi theo đặc tả EXIF.
    const want: Record<number, [number, number]> = { 1: [0, 1], 2: [1, 1], 3: [1, 0], 4: [0, 0], 5: [0, 1], 6: [1, 1], 7: [1, 0], 8: [0, 0] };
    for (let o = 1; o <= 8; o++) {
      const m = orientationMatrix(o, 1, 1);
      const [x, y] = applyAffine(m, 0, 1);
      expect([Math.round(x), Math.round(y)], `hướng ${o}`).toEqual(want[o]);
    }
  });

  it("PNG/JPEG → PDF nhiều trang, poppler hiển thị đúng hướng (JPEG EXIF 6 = xoay 90° theo chiều kim đồng hồ)", async () => {
    const c = twoTone(400, 200);
    const png = new Uint8Array(await c.encode("png"));
    const jpg6 = withExif(new Uint8Array(await c.encode("jpeg", 95)), 6, 100);
    const { bytes, pages } = await imagesToPdf([{ bytes: png }, { bytes: jpg6 }], { title: "Ảnh scan" });
    const doc = await PDFDocument.load(bytes);
    expect(doc.getPageCount()).toBe(2);
    expect(doc.getTitle()).toBe("Ảnh scan");
    expect(pages[1].width).toBeCloseTo(144); // 200 px / 100 dpi × 72 (đổi chiều)
    expect(pages[1].height).toBeCloseTo(288);
    // Trang 1: đỏ trên, xanh dưới, ô đen góc trên-trái.
    const p1 = await renderPage(bytes);
    expect(p1.at(0.5, 0.25)).toBe("red");
    expect(p1.at(0.5, 0.75)).toBe("blue");
    expect(p1.at(0.05, 0.05)).toBe("black");
    // Trang 2 (EXIF 6): nửa trên ảnh lưu → nửa PHẢI khi hiển thị; góc trên-trái lưu → góc trên-phải.
    const two = await PDFDocument.create();
    const [pg] = await two.copyPages(doc, [1]);
    two.addPage(pg);
    const p2 = await renderPage(await two.save());
    expect(p2.h).toBeGreaterThan(p2.w);
    expect(p2.at(0.75, 0.5)).toBe("red");
    expect(p2.at(0.25, 0.5)).toBe("blue");
    expect(p2.at(0.95, 0.05)).toBe("black");
  });
});

describe("tự nhận hướng trang cho OCR", () => {
  it("toán ma trận xoay: ảnh đã xoay → ảnh gốc, ghép với viewport", () => {
    const W = 100, H = 50;
    // Xoay 90° CW: điểm (0,0) của ảnh xoay (kích thước 50×100) = góc dưới-trái ảnh gốc (0,H).
    expect(applyAffine(rotatedToOriginal(90, W, H), 0, 0)).toEqual([0, H]);
    expect(applyAffine(rotatedToOriginal(180, W, H), 0, 0)).toEqual([W, H]);
    expect(applyAffine(rotatedToOriginal(270, W, H), 0, 0)).toEqual([W, 0]);
    const m = composeAffine([2, 0, 0, 2, 10, 20], rotatedToOriginal(90, W, H));
    expect(applyAffine(m, 0, 0)).toEqual([10, 20 + 2 * H]);
    expect(bboxToOriginal({ x0: 0, y0: 0, x1: 10, y1: 5 }, 90, W, H)).toEqual({ x0: 0, y0: H - 10, x1: 5, y1: H });
  });

  it("chọn hướng: chỉ xoay khi rõ ràng tốt hơn", () => {
    expect(pickOrientation({ 0: 10, 90: 400, 180: 5, 270: 8 })).toBe(90);
    expect(pickOrientation({ 0: 300, 90: 350 })).toBe(0); // chưa đủ 1,5 lần
    expect(pickOrientation({ 0: 0, 90: 12 })).toBe(0); // quá ít chữ
    expect(pickOrientation({ 0: 0, 270: 60 })).toBe(270);
    expect(pickOrientation({ 0: 4, 90: 30 })).toBe(0); // 0° gần như trống → cần ≥ 40 điểm mới xoay
    expect(orientationScore({ words: [{ text: "12.500", confidence: 90 }, { text: "2024", confidence: 95 }] })).toBeGreaterThan(8);
    expect(orientationScore({ words: [{ text: "Việt", confidence: 90 }, { text: "a", confidence: 99 }, { text: "Nam", confidence: 40 }] })).toBeCloseTo(3.6);
    expect(uprightLooksGood({ words: [], meanConfidence: 90 })).toBe(false);
  });

  it("tesseract thật: trang scan xoay 90/180/270 được nhận đúng hướng và chữ đúng; lớp chữ khớp trang như hiển thị", async () => {
    const { createWorker } = await import("tesseract.js");
    const worker = await createWorker("vie", 1, {
      langPath: path.join(root, "node_modules/@tesseract.js-data/vie/4.0.0_best_int"),
      cachePath: path.join(root, "node_modules/.cache/taki-ocr-test"),
      gzip: true,
    });
    const src = await loadImage(readFileSync(path.join(__dirname, "fixtures/ocr-vi.png")));
    /** Xoay ảnh theo chiều kim đồng hồ `deg` (như renderer làm với canvas). */
    const rotate = (img: { width: number; height: number }, deg: Orientation, scale = 1) => {
      const w = img.width * scale, h = img.height * scale;
      const swap = deg === 90 || deg === 270;
      const c = createCanvas(Math.round(swap ? h : w), Math.round(swap ? w : h));
      const g = c.getContext("2d");
      g.fillStyle = "#fff";
      g.fillRect(0, 0, c.width, c.height);
      g.translate(c.width / 2, c.height / 2);
      g.rotate((deg * Math.PI) / 180);
      g.drawImage(img as never, -w / 2, -h / 2, w, h);
      return c;
    };
    try {
      for (const stored of [90, 180, 270] as const) {
        // "Bản scan nằm ngang/ngược": ảnh trang đã bị xoay `stored`; hướng đúng để dựng lại = 360 − stored.
        const page = rotate(src, stored);
        const want = ((360 - stored) % 360) as Orientation;
        // Như ứng dụng: điểm 0° lấy từ lần nhận dạng đầy đủ, các hướng khác từ ảnh thu nhỏ.
        const full0 = await worker.recognize(await page.encode("png"), {}, { blocks: true, text: true });
        const scores: Partial<Record<Orientation, number>> = { 0: orientationScore(normalizeOcr(0, full0.data as never)) };
        for (const d of [90, 180, 270] as const) {
          const small = rotate(await loadImage(await page.encode("png")), d, 0.6);
          const { data } = await worker.recognize(await small.encode("png"), {}, { blocks: true, text: true });
          scores[d] = orientationScore(normalizeOcr(0, data as never));
        }
        expect(pickOrientation(scores), `ảnh xoay ${stored}° → ${JSON.stringify(scores)}`).toBe(want);
        if (stored !== 90) continue;
        // Nhận dạng đầy đủ ở hướng đã chọn, ghép lớp chữ lên trang PDF chứa ảnh nằm ngang → pdftotext đọc đúng.
        const upright = rotate(await loadImage(await page.encode("png")), want);
        const { data } = await worker.recognize(await upright.encode("png"), {}, { blocks: true, text: true });
        const r = normalizeOcr(0, data as never);
        expect(r.text).toMatch(/Việt Nam/);
        const pdf = (await imagesToPdf([{ bytes: new Uint8Array(await page.encode("png")), info: { dpiX: 150, dpiY: 150 } }])).bytes;
        const pg = (await PDFDocument.load(pdf)).getPage(0);
        const { width: pw, height: ph } = pg.getSize();
        const vp = viewportTransform([0, 0, pw, ph], 0, page.width / pw);
        const imageToPdf = composeAffine(invertAffine(vp), rotatedToOriginal(want, page.width, page.height));
        const out = await addOcrTextLayer(pdf, [{ page: 0, words: r.words.filter((w) => w.bbox) as never, imageToPdf, rotateBy: want }], font);
        const f = path.join(tmp, "sideways.pdf");
        writeFileSync(f, out.bytes);
        const txt = execFileSync("pdftotext", [f, "-"]).toString();
        expect(txt).toMatch(/Việt Nam/);
        expect((await PDFDocument.load(out.bytes)).getPage(0).getRotation().angle).toBe(want);
        // Vị trí: poppler báo hộp từ theo trang ĐÃ xoay hiển thị — phải trùng hộp từ trên ảnh đứng thẳng (đổi px → pt).
        const html = execFileSync("pdftotext", ["-bbox", f, "-"]).toString();
        const ptPerPx = pw / page.width;
        const probe = r.words.find((w) => w.text === "Việt" && w.bbox)!;
        const m = new RegExp(`xMin="([\\d.]+)" yMin="([\\d.]+)" xMax="([\\d.]+)" yMax="([\\d.]+)">Việt<`).exec(html);
        expect(m, html.slice(0, 400)).not.toBeNull();
        const [xMin, yMin] = [Number(m![1]), Number(m![2])];
        expect(Math.abs(xMin - probe.bbox!.x0 * ptPerPx)).toBeLessThan(4);
        expect(Math.abs(yMin - probe.bbox!.y0 * ptPerPx)).toBeLessThan(6);
      }
      // Bảng số đứng thẳng (6 cột × 44 dòng): không được xoay nhầm.
      const tbl = createCanvas(1240, 1754);
      const g = tbl.getContext("2d");
      g.fillStyle = "#fff";
      g.fillRect(0, 0, tbl.width, tbl.height);
      g.fillStyle = "#000";
      g.font = "26px sans-serif";
      for (let r = 0; r < 44; r++) for (let c = 0; c < 6; c++) g.fillText(String(((r * 7919 + c * 104729) % 9000000) + 1000).replace(/\B(?=(\d{3})+(?!\d))/g, "."), 60 + c * 190, 80 + r * 37);
      const t0 = await worker.recognize(await tbl.encode("png"), {}, { blocks: true, text: true });
      const tScores: Partial<Record<Orientation, number>> = { 0: orientationScore(normalizeOcr(0, t0.data as never)) };
      for (const d of [90, 180, 270] as const) {
        const small = rotate(await loadImage(await tbl.encode("png")), d, 0.6);
        const { data } = await worker.recognize(await small.encode("png"), {}, { blocks: true, text: true });
        tScores[d] = orientationScore(normalizeOcr(0, data as never));
      }
      expect(pickOrientation(tScores), `bảng số ${JSON.stringify(tScores)}`).toBe(0);
    } finally {
      await worker.terminate();
    }
  }, 300000);
});
