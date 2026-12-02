import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { describe, expect, it } from "vitest";
import { PDFDocument } from "pdf-lib";
import {
  addOcrTextLayer,
  applyAffine,
  bboxThrough,
  composeAffine,
  estimateSkew,
  imagesToPdf,
  invertAffine,
  isScanOnlyPage,
  normalizeOcr,
  rotatedSize,
  shouldDeskew,
  skewToOriginal,
  viewportTransform,
} from "../src/index";

// eslint-disable-next-line @typescript-eslint/no-require-imports
const { createCanvas, loadImage } = require("@napi-rs/canvas") as typeof import("@napi-rs/canvas");
type Canvas = import("@napi-rs/canvas").Canvas;

const root = path.resolve(__dirname, "../../..");
const tmp = mkdtempSync(path.join(os.tmpdir(), "taki-deskew-"));
const font = readFileSync(path.join(__dirname, "../assets/JetBrainsMono-Regular.ttf"));

/** Xoay ảnh `deg` độ chiều kim đồng hồ quanh tâm, mở rộng khung (như renderer `rotateArbitrary`). */
function rotate(img: { width: number; height: number }, deg: number): Canvas {
  const { w, h } = rotatedSize(deg, img.width, img.height);
  const c = createCanvas(w, h);
  const g = c.getContext("2d");
  g.fillStyle = "#fff";
  g.fillRect(0, 0, w, h);
  g.translate(w / 2, h / 2);
  g.rotate((deg * Math.PI) / 180);
  g.drawImage(img as never, -img.width / 2, -img.height / 2);
  return c;
}

function grayOf(c: Canvas): Uint8Array {
  const d = c.getContext("2d").getImageData(0, 0, c.width, c.height).data;
  const out = new Uint8Array(c.width * c.height);
  for (let i = 0; i < out.length; i++) out[i] = (d[4 * i] * 299 + d[4 * i + 1] * 587 + d[4 * i + 2] * 114) / 1000;
  return out;
}

/** "Trang chữ" tổng hợp: các dòng gồm khối chữ ngắn (như từ). */
function textPage(): Canvas {
  const c = createCanvas(900, 1200);
  const g = c.getContext("2d");
  g.fillStyle = "#fff";
  g.fillRect(0, 0, 900, 1200);
  g.fillStyle = "#000";
  for (let y = 120; y < 1100; y += 40) for (let x = 80; x < 820; x += 70) g.fillRect(x, y, 55 - ((x + y) % 23), 14);
  return c;
}

describe("Chỉnh nghiêng · ước lượng góc", () => {
  for (const tilt of [3, -7, 11.5, 0]) {
    it(`trang nghiêng ${tilt}° → góc chỉnh ≈ ${-tilt}°`, () => {
      const page = rotate(textPage(), tilt);
      const e = estimateSkew(grayOf(page), page.width, page.height);
      expect(Math.abs(e.angle + tilt)).toBeLessThan(0.3);
      expect(shouldDeskew(e)).toBe(tilt !== 0);
    });
  }

  it("trang ảnh chụp/hình lớn (không phải chữ) nghiêng 5°: không xoay", () => {
    const c = createCanvas(900, 1200);
    const g = c.getContext("2d");
    g.fillStyle = "#fff";
    g.fillRect(0, 0, 900, 1200);
    const grd = g.createLinearGradient(0, 0, 900, 1200);
    grd.addColorStop(0, "#111");
    grd.addColorStop(1, "#777");
    g.fillStyle = grd;
    g.fillRect(100, 150, 700, 500);
    g.beginPath();
    g.ellipse(450, 900, 300, 180, 0, 0, Math.PI * 2);
    g.fill();
    const page = rotate(c, 5);
    const e = estimateSkew(grayOf(page), page.width, page.height);
    expect(e.textLike, JSON.stringify(e)).toBe(false);
    expect(shouldDeskew(e)).toBe(false);
  });

  it("Otsu: điểm đúng bằng ngưỡng được tính là tối (ảnh 2 mức)", () => {
    // Ảnh hai mức 0/255: ngưỡng Otsu = 0 → các điểm 0 phải được đếm.
    const page = rotate(textPage(), 4);
    const gray = grayOf(page).map((v) => (v < 128 ? 0 : 255));
    const e = estimateSkew(gray, page.width, page.height);
    expect(e.samples).toBeGreaterThan(300);
    expect(Math.abs(e.angle + 4)).toBeLessThan(0.3);
  });

  it("trang trắng / toàn đen / quá ít điểm: không xoay", () => {
    const blank = new Uint8Array(400 * 400).fill(255);
    expect(shouldDeskew(estimateSkew(blank, 400, 400))).toBe(false);
    expect(shouldDeskew(estimateSkew(new Uint8Array(400 * 400), 400, 400))).toBe(false);
    expect(estimateSkew(new Uint8Array(10), 2, 5).angle).toBe(0);
  });

  it("ma trận ảnh-đã-chỉnh → ảnh gốc: xoay qua lại trả đúng điểm", () => {
    const W = 800, H = 600, a = -7;
    const { w: W2, h: H2 } = rotatedSize(a, W, H);
    const m = skewToOriginal(a, W, H, W2, H2);
    // Tâm khớp tâm
    const [cx, cy] = applyAffine(m, W2 / 2, H2 / 2);
    expect(cx).toBeCloseTo(W / 2, 6);
    expect(cy).toBeCloseTo(H / 2, 6);
    // Điểm (W,H/2) của ảnh gốc, xoay a° quanh tâm: điểm tương ứng trên ảnh xoay
    const r = (a * Math.PI) / 180;
    const px = (W / 2) * Math.cos(r) + W2 / 2, py = (W / 2) * Math.sin(r) + H2 / 2;
    const [ox, oy] = applyAffine(m, px, py);
    expect(ox).toBeCloseTo(W, 6);
    expect(oy).toBeCloseTo(H / 2, 6);
    const b = bboxThrough(m, { x0: W2 / 2 - 1, y0: H2 / 2 - 1, x1: W2 / 2 + 1, y1: H2 / 2 + 1 });
    expect(b.x0).toBeLessThan(W / 2);
    expect(b.x1).toBeGreaterThan(W / 2);
  });
});

describe("Chỉnh nghiêng · tesseract thật trên bản scan tiếng Việt nghiêng", () => {
  it("nghiêng 3° và −7°: nhận đúng chữ sau khi chỉnh; lớp chữ đúng vị trí trên trang nghiêng; bản sao làm thẳng thay ảnh trang", async () => {
    const { createWorker } = await import("tesseract.js");
    const worker = await createWorker("vie", 1, {
      langPath: path.join(root, "node_modules/@tesseract.js-data/vie/4.0.0_best_int"),
      cachePath: path.join(root, "node_modules/.cache/taki-ocr-test"),
      gzip: true,
    });
    const src = await loadImage(readFileSync(path.join(__dirname, "fixtures/ocr-vi.png")));
    try {
      for (const tilt of [3, -7]) {
        const scan = rotate(src, tilt);
        const e = estimateSkew(grayOf(scan), scan.width, scan.height);
        expect(shouldDeskew(e), JSON.stringify(e)).toBe(true);
        expect(Math.abs(e.angle + tilt)).toBeLessThan(0.5);
        const fixed = rotate(scan, e.angle);
        const { data } = await worker.recognize(await fixed.encode("png"), {}, { blocks: true, text: true });
        const r = normalizeOcr(0, data as never);
        expect(r.text).toMatch(/Cộng hòa Xã hội Chủ nghĩa Việt Nam/);
        expect(r.text).toMatch(/Độc lập/);

        // Ảnh nghiêng → PDF; lớp chữ đặt theo ảnh đã chỉnh → ảnh nghiêng → PDF.
        const pdf = (await imagesToPdf([{ bytes: new Uint8Array(await scan.encode("png")), info: { dpiX: 150, dpiY: 150 } }])).bytes;
        const pg = (await PDFDocument.load(pdf)).getPage(0);
        const { width: pw, height: ph } = pg.getSize();
        const vp = viewportTransform([0, 0, pw, ph], 0, scan.width / pw);
        const toOrig = skewToOriginal(e.angle, scan.width, scan.height, fixed.width, fixed.height);
        const imageToPdf = composeAffine(invertAffine(vp), toOrig);
        const out = await addOcrTextLayer(pdf, [{ page: 0, words: r.words.filter((w) => w.bbox) as never, imageToPdf }], font);
        const f = path.join(tmp, `skew${tilt}.pdf`);
        writeFileSync(f, out.bytes);
        // Thứ tự luồng = thứ tự đọc OCR (pdf.js/Acrobat tìm theo thứ tự này); chế độ bố cục của poppler có thể tách dòng nghiêng.
        expect(execFileSync("pdftotext", ["-raw", f, "-"]).toString().replace(/\s+/g, " ")).toMatch(/Cộng hòa Xã hội Chủ nghĩa Việt Nam/);
        // Vị trí: tâm hộp từ "Độc" trên PDF ≈ tâm hộp của chính từ đó trên ẢNH NGHIÊNG (đổi px → pt).
        const probe = r.words.find((w) => w.text.startsWith("Độc") && w.bbox)!;
        const onScan = bboxThrough(toOrig, probe.bbox!);
        const html = execFileSync("pdftotext", ["-bbox", f, "-"]).toString();
        const m = /xMin="([\d.]+)" yMin="([\d.]+)" xMax="([\d.]+)" yMax="([\d.]+)">Độc/.exec(html);
        expect(m, html.slice(0, 600)).not.toBeNull();
        const k = pw / scan.width;
        const cx = (Number(m![1]) + Number(m![3])) / 2;
        const cy = (Number(m![2]) + Number(m![4])) / 2;
        expect(Math.abs(cx - ((onScan.x0 + onScan.x1) / 2) * k)).toBeLessThan(6);
        expect(Math.abs(cy - ((onScan.y0 + onScan.y1) / 2) * k)).toBeLessThan(6);

        // Bản sao làm thẳng: trang ảnh thuần → thay bằng ảnh đã chỉnh (cùng khung trang, cắt về kích thước gốc).
        const straight = createCanvas(scan.width, scan.height);
        const g = straight.getContext("2d");
        g.fillStyle = "#fff";
        g.fillRect(0, 0, scan.width, scan.height);
        g.drawImage(fixed as never, (scan.width - fixed.width) / 2, (scan.height - fixed.height) / 2);
        const shift: [number, number, number, number, number, number] = [1, 0, 0, 1, -(fixed.width - scan.width) / 2, -(fixed.height - scan.height) / 2];
        expect(isScanOnlyPage((await PDFDocument.load(pdf)).getPage(0))).toBe(true);
        const out2 = await addOcrTextLayer(
          pdf,
          [{ page: 0, words: r.words.filter((w) => w.bbox) as never, imageToPdf: composeAffine(invertAffine(vp), shift), replaceImage: { bytes: new Uint8Array(await straight.encode("jpeg", 90)), pixelToPdf: invertAffine(vp) } }],
          font,
        );
        expect(out2.straightenedPages).toEqual([0]);
        const f2 = path.join(tmp, `straight${tilt}.pdf`);
        writeFileSync(f2, out2.bytes);
        expect(execFileSync("pdftotext", [f2, "-"]).toString()).toMatch(/Việt Nam/);
        expect(execFileSync("pdfimages", ["-list", f2]).toString()).toMatch(/jpeg/);
        // Trên bản làm thẳng, dòng chữ nằm ngang: các từ cùng dòng có yMin gần như bằng nhau.
        const html2 = execFileSync("pdftotext", ["-bbox", f2, "-"]).toString();
        const ys = [...html2.matchAll(/yMin="([\d.]+)"[^>]*>(Cộng|hòa|Xã|hội)</g)].map((x) => Number(x[1]));
        expect(ys.length).toBeGreaterThanOrEqual(3);
        expect(Math.max(...ys) - Math.min(...ys)).toBeLessThan(3);
      }
    } finally {
      await worker.terminate();
    }
  }, 180_000);

  it("trang không phải ảnh thuần (có chữ) → không thay ảnh, báo bỏ qua", async () => {
    const doc = await PDFDocument.create();
    const p = doc.addPage([200, 200]);
    p.drawText("chu", { x: 10, y: 10 });
    const b = await doc.save();
    expect(isScanOnlyPage((await PDFDocument.load(b)).getPage(0))).toBe(false);
    const png = new Uint8Array(await createCanvas(10, 10).encode("png"));
    const out = await addOcrTextLayer(b, [{ page: 0, words: [{ text: "x", bbox: { x0: 1, y0: 1, x1: 5, y1: 5 } }], imageToPdf: [1, 0, 0, -1, 0, 200], replaceImage: { bytes: png, pixelToPdf: [1, 0, 0, -1, 0, 200] } }], font);
    expect(out.straightenSkipped).toEqual([0]);
    expect(out.straightenedPages).toEqual([]);
  });
});
