/**
 * Hồi quy rà soát lượt 2 (bộ đọc ảnh không tin cậy): APNG giấu acTL sau IDAT, hai IHDR, SOF JPEG giấu bằng byte đệm /
 * marker đứng một mình, dòng zlib làm UPNG lặp vô hạn, ngân sách giải mã, PNG đặt nguyên dòng nén (không giải mã).
 * Mọi tệp đầu vào được sinh trong test (dữ liệu hư cấu, rất nhỏ).
 */
import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import zlib from "node:zlib";
import { describe, expect, it } from "vitest";
import { PDFDocument } from "pdf-lib";
import { ImageBatch, imageInfo, placeImage, pngRawSize, pngStructure, requiresDecode, verifyPngData, verifyPngDataPako } from "../src";

const chunk = (type: string, data: Uint8Array) => {
  const len = Buffer.alloc(4);
  len.writeUInt32BE(data.length);
  const td = Buffer.concat([Buffer.from(type, "latin1"), Buffer.from(data)]);
  const crc = Buffer.alloc(4);
  crc.writeUInt32BE(zlib.crc32(td) >>> 0);
  return Buffer.concat([len, td, crc]);
};
const ihdr = (w: number, h: number, colorType = 2, depth = 8) => {
  const d = Buffer.alloc(13);
  d.writeUInt32BE(w, 0);
  d.writeUInt32BE(h, 4);
  d[8] = depth;
  d[9] = colorType;
  return chunk("IHDR", d);
};
const SIG = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
/** PNG RGB 8-bit w×h tô một màu (mỗi hàng: byte bộ lọc 0 + pixel). */
function rgbPng(w: number, h: number, rgb: [number, number, number], extra: (Buffer | undefined)[] = []) {
  const row = Buffer.concat([Buffer.from([0]), Buffer.from(Array.from({ length: w }, () => rgb).flat())]);
  const raw = Buffer.concat(Array.from({ length: h }, () => row));
  return new Uint8Array(Buffer.concat([SIG, ihdr(w, h), chunk("IDAT", zlib.deflateSync(raw)), ...extra.filter((x): x is Buffer => !!x), chunk("IEND", new Uint8Array())]));
}
const sof = (h: number, w: number) => Buffer.from([0xff, 0xc0, 0, 11, 8, h >> 8, h & 255, w >> 8, w & 255, 1, 1, 0x11, 0]);
const dqt = Buffer.concat([Buffer.from([0xff, 0xdb, 0, 67, 0]), Buffer.alloc(64, 1)]);

describe("PNG: cấu trúc chặt như bộ giải mã của pdf-lib", () => {
  it("acTL nằm SAU IDAT vẫn bị nhận là ảnh động → không đặt thẳng (pdf-lib sẽ giải mã mọi khung hình)", async () => {
    const actl = Buffer.alloc(8);
    actl.writeUInt32BE(4, 0);
    const b = rgbPng(16, 16, [10, 20, 30], [chunk("acTL", actl)]);
    const info = imageInfo(b);
    expect(info.animated).toBe(true);
    expect(requiresDecode(info)).toBe(true);
    const batch = new ImageBatch();
    await expect(batch.add({ bytes: b })).rejects.toMatchObject({ code: "FORMAT_UNSUPPORTED", detail: "image.animated" });
  });

  it("hai IHDR (bộ giải mã lấy cái sau, lớn hơn giới hạn) → từ chối", () => {
    const b = rgbPng(16, 16, [1, 2, 3], [ihdr(20000, 20000)]);
    expect(() => imageInfo(b)).toThrow(/INVALID_FILE/);
  });

  it("dòng zlib khiến UPNG lặp vô hạn bị zlib của Node từ chối trong vài mili giây", async () => {
    // Tệp 239 byte do fuzz tìm ra (UPNG treo > 130 s).
    const b = Uint8Array.from(
      Buffer.from(
        "iVBORw0KGgoAAAANSUhEUgAAAEAAAAAwCAYAAAChS3wfAAAABHNCSVQICAgIfAhkiAAAAAFzUkdCAK7OHOkAAAAHSURBVGiB7dmxDcMwDADBKPASmUM7eSjN5D0yRjJBgDTGFfqvCeLxYMdxzfl5bMxTC2gKoAU0BdACmgJoAU0BtIDm+Hdwvc97TX5wvtat+7e/gAJoAU0BtICmAFpAUwAtoCmAFtAUQAtoCqAFNAXQApoCaAHN6Du8OQXQApoCaAFNAbSApgBaQFMALaApgBbQFEALaAqgBTRfGnoHw/fPLS8AAAAASUVORK5CYII=",
        "base64",
      ),
    );
    const t = Date.now();
    await expect(verifyPngData(b)).rejects.toMatchObject({ code: "INVALID_FILE" });
    await expect(new ImageBatch().add({ bytes: b })).rejects.toMatchObject({ code: "INVALID_FILE" });
    expect(Date.now() - t).toBeLessThan(2000);
  });

  it("dữ liệu nén thừa so với kích thước ảnh (bom giải nén trong IDAT) → từ chối khi vượt, không giải hết", async () => {
    const raw = Buffer.alloc(50 * 1024 * 1024); // 50 MB số 0 cho ảnh 16×16
    const b = new Uint8Array(Buffer.concat([SIG, ihdr(16, 16), chunk("IDAT", zlib.deflateSync(raw)), chunk("IEND", new Uint8Array())]));
    await expect(verifyPngData(b)).rejects.toMatchObject({ code: "INVALID_FILE" });
  });

  it("nhánh pako (renderer/Web Worker không có zlib của Node): ảnh tốt qua, bom/dòng hỏng bị chặn nhanh", () => {
    const exp = (b: Uint8Array) => {
      const st = pngStructure(b);
      return [st, pngRawSize(st)] as const;
    };
    const good = rgbPng(40, 30, [200, 40, 10]);
    expect(() => verifyPngDataPako(good, ...exp(good))).not.toThrow();
    const bomb = new Uint8Array(Buffer.concat([SIG, ihdr(16, 16), chunk("IDAT", zlib.deflateSync(Buffer.alloc(200 * 1024 * 1024))), chunk("IEND", new Uint8Array())]));
    const t = Date.now();
    expect(() => verifyPngDataPako(bomb, ...exp(bomb))).toThrow(/INVALID_FILE/);
    expect(Date.now() - t).toBeLessThan(1500);
    const broken = good.slice();
    const st = pngStructure(broken);
    broken.fill(0xff, st.idat[0][0] + 4, st.idat[0][1]);
    expect(() => verifyPngDataPako(broken, ...exp(broken))).toThrow(/INVALID_FILE/);
  });

  it("PNG RGB không alpha được đặt nguyên dòng nén (Predictor 15) — không giải mã, pdftoppm hiển thị đúng màu", async () => {
    const b = rgbPng(40, 30, [200, 40, 10]);
    const batch = new ImageBatch();
    const size = await batch.add({ bytes: b });
    expect(size.width).toBeGreaterThan(0);
    const pdf = await batch.finish();
    const text = Buffer.from(pdf).toString("latin1");
    expect(text).toMatch(/\/Predictor 15/);
    expect(text).not.toMatch(/\/SMask/);
    const dir = mkdtempSync(path.join(os.tmpdir(), "taki-img2-"));
    writeFileSync(path.join(dir, "a.pdf"), pdf);
    try {
      execFileSync("pdftoppm", ["-r", "20", "-singlefile", path.join(dir, "a.pdf"), path.join(dir, "p")]);
    } catch {
      return; // poppler không có trên máy này
    }
    // PPM (P6): đọc điểm ảnh giữa trang.
    const ppm = readFileSync(path.join(dir, "p.ppm"));
    const head = ppm.toString("latin1", 0, 40).split(/\s+/);
    const [w, h] = [Number(head[1]), Number(head[2])];
    const off = ppm.length - w * h * 3 + (Math.floor(h / 2) * w + Math.floor(w / 2)) * 3;
    [200, 40, 10].forEach((v, i) => expect(Math.abs(ppm[off + i] - v)).toBeLessThanOrEqual(2));
  });

  it("ảnh bảng màu (PLTE) và xám cũng đặt nguyên; ảnh có alpha vẫn đi qua pdf-lib và tính ngân sách giải mã", async () => {
    const pal = Buffer.from([255, 0, 0, 0, 0, 255]);
    const rowP = Buffer.from([0, 0, 1, 0, 1]);
    const png3 = new Uint8Array(Buffer.concat([SIG, ihdr(4, 2, 3, 8), chunk("PLTE", pal), chunk("IDAT", zlib.deflateSync(Buffer.concat([rowP, rowP]))), chunk("IEND", new Uint8Array())]));
    const rowA = Buffer.from([0, 1, 2, 3, 255, 4, 5, 6, 128]);
    const png6 = new Uint8Array(Buffer.concat([SIG, ihdr(2, 1, 6, 8), chunk("IDAT", zlib.deflateSync(rowA)), chunk("IEND", new Uint8Array())]));
    const batch = new ImageBatch();
    await batch.add({ bytes: png3 });
    await batch.add({ bytes: png6 });
    const text = Buffer.from(await batch.finish()).toString("latin1");
    expect(text).toMatch(/\/Indexed/);
    expect(text).toMatch(/\/SMask/); // ảnh alpha qua pdf-lib
  });
});

describe("JPEG: đọc chặt như pdf-lib — không thể giấu kích thước khác", () => {
  it("byte đệm 0xFF trước APP0 (pdf-lib đọc lệch vào SOF giấu 30000×30000) → từ chối", () => {
    const APPLEN = 0xf000;
    const app = Buffer.alloc(2 + APPLEN);
    app[0] = 0xff;
    app[1] = 0xe0;
    app.writeUInt16BE(APPLEN, 2);
    const start = Buffer.from([0xff, 0xd8, 0xff]);
    const hiddenAt = 4 + ((0xe0 << 8) | (APPLEN >> 8));
    sof(30000, 30000).copy(app, hiddenAt - start.length);
    const j = new Uint8Array(Buffer.concat([start, app, dqt, sof(16, 16), Buffer.from([0xff, 0xda, 0, 8, 1, 1, 0, 0, 0x3f, 0, 0xff, 0xd9])]));
    expect(() => imageInfo(j)).toThrow(/INVALID_FILE/);
  });

  it("marker đứng một mình (RST0) trước SOF → từ chối", () => {
    const j = new Uint8Array(Buffer.concat([Buffer.from([0xff, 0xd8, 0xff, 0xd0]), dqt, sof(16, 16), Buffer.from([0xff, 0xda, 0, 8, 1, 1, 0, 0, 0x3f, 0, 0xff, 0xd9])]));
    expect(() => imageInfo(j)).toThrow(/INVALID_FILE/);
  });

  it("JPEG hợp lệ (đoạn liền nhau) vẫn đọc đúng kích thước", () => {
    const j = new Uint8Array(Buffer.concat([Buffer.from([0xff, 0xd8]), dqt, sof(48, 64), Buffer.from([0xff, 0xda, 0, 8, 1, 1, 0, 0, 0x3f, 0, 0xff, 0xd9])]));
    expect(imageInfo(j)).toMatchObject({ kind: "jpeg", width: 64, height: 48 });
  });

  it("hai SOF → từ chối", () => {
    const j = new Uint8Array(Buffer.concat([Buffer.from([0xff, 0xd8]), dqt, sof(16, 16), sof(30000, 30000), Buffer.from([0xff, 0xda, 0, 8, 1, 1, 0, 0, 0x3f, 0, 0xff, 0xd9])]));
    expect(() => imageInfo(j)).toThrow(/INVALID_FILE/);
  });
});

describe("chữ ký ảnh (placeImage) dùng cùng lớp kiểm", () => {
  it("từ chối APNG giấu acTL, ảnh có mime sai; chấp nhận PNG thường", async () => {
    const doc = await PDFDocument.create();
    doc.addPage([200, 200]);
    const pdf = await doc.save();
    const ok = rgbPng(8, 8, [0, 0, 0]);
    await expect(placeImage(pdf, 0, { x: 10, y: 10, width: 40, height: 20 }, ok, "image/png")).resolves.toMatchObject({ warnings: [] });
    const actl = Buffer.alloc(8);
    actl.writeUInt32BE(2, 0);
    await expect(placeImage(pdf, 0, { x: 10, y: 10, width: 40, height: 20 }, rgbPng(8, 8, [0, 0, 0], [chunk("acTL", actl)]), "image/png")).rejects.toMatchObject({ code: "FORMAT_UNSUPPORTED" });
    await expect(placeImage(pdf, 0, { x: 10, y: 10, width: 40, height: 20 }, ok, "image/jpeg")).rejects.toMatchObject({ code: "INVALID_FILE" });
  });
});
