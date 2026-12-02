import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { describe, expect, it } from "vitest";
import { TakiError } from "@taki/core";
import zlib from "node:zlib";
import { ImageBatch, imageInfo, imagesToPdf, inflateCapped, requiresDecode, sniffImage, tiffPages } from "../src/index";

/** TIFF → PDF (PDF-05): tệp mẫu tạo lúc chạy bằng Pillow (libtiff) từ ảnh scan tiếng Việt hư cấu. */
const tmp = mkdtempSync(path.join(os.tmpdir(), "taki-tiff-"));
const scan = path.join(__dirname, "fixtures/ocr-vi.png");

let havePil = true;
try {
  execFileSync("python3", ["-c", "import PIL.Image, PIL.features; assert PIL.features.check('libtiff')"], { stdio: "ignore" });
} catch {
  havePil = false;
}

/** Sinh TIFF bằng Pillow: `spec` là danh sách trang (mode, nén, dpi). */
function makeTiff(name: string, pages: { mode: string; compression: string; dpi?: number }[]): Uint8Array {
  const out = path.join(tmp, name);
  const py = `
import json, sys
from PIL import Image
src = Image.open(${JSON.stringify(scan)}).convert("RGB")
spec = json.loads(sys.argv[1])
ims = []
for p in spec:
    im = src.convert(p["mode"]) if p["mode"] not in ("I;16",) else src.convert("L").convert("I;16")
    ims.append((im, p))
first, p0 = ims[0]
kw = dict(compression=p0["compression"], dpi=(p0.get("dpi", 300), p0.get("dpi", 300)))
if len(ims) > 1:
    kw["save_all"] = True
    kw["append_images"] = [i for i, _ in ims[1:]]
first.save(${JSON.stringify(out)}, format="TIFF", **kw)
`;
  execFileSync("python3", ["-c", py, JSON.stringify(pages)]);
  return new Uint8Array(readFileSync(out));
}

function pdfimages(b: Uint8Array): string[] {
  const f = path.join(tmp, `p-${Math.random().toString(36).slice(2)}.pdf`);
  writeFileSync(f, b);
  return execFileSync("pdfimages", ["-list", f]).toString().trim().split("\n").slice(2);
}

describe.skipIf(!havePil)("TIFF → PDF", () => {
  const cases: [string, string, string][] = [
    ["fax G4 1-bit", "1", "group4"],
    ["fax G3 1-bit", "1", "group3"],
    ["xám LZW", "L", "tiff_lzw"],
    ["RGB Deflate", "RGB", "tiff_adobe_deflate"],
    ["bảng màu PackBits", "P", "packbits"],
    ["RGB không nén", "RGB", "raw"],
    ["CMYK LZW", "CMYK", "tiff_lzw"],
    ["xám 16 bit", "I;16", "raw"],
  ];
  for (const [label, mode, compression] of cases) {
    it(`${label}: đọc cấu trúc, đặt vào PDF đúng kích thước theo DPI`, async () => {
      const b = makeTiff(`${mode.replace(/\W/g, "")}-${compression}.tif`, [{ mode, compression, dpi: 150 }]);
      expect(sniffImage(b)).toBe("tiff");
      const info = imageInfo(b);
      expect(info).toMatchObject({ kind: "tiff", pages: 1 });
      expect(requiresDecode(info)).toBe(false);
      const { bytes, pages } = await imagesToPdf([{ bytes: b }]);
      expect(pages).toHaveLength(1);
      // 150 dpi → kích thước trang = điểm ảnh × 72/150
      expect(pages[0].width).toBeCloseTo((info.width * 72) / 150, 1);
      const list = pdfimages(bytes);
      expect(list).toHaveLength(1);
      if (mode === "1") expect(list[0]).toMatch(/gray\s+1\s+1\s/);
      else if (mode === "RGB" || mode === "CMYK" || mode === "P") expect(list[0]).toMatch(/rgb|gray/);
      else expect(list[0]).toMatch(/gray\s+1\s+(1|8)\s/);
    });
  }

  it("TIFF nhiều trang (1 bit + xám + RGB, LZW) → PDF nhiều trang", async () => {
    const b = makeTiff("multi.tif", [
      { mode: "1", compression: "tiff_lzw" },
      { mode: "L", compression: "tiff_lzw" },
      { mode: "RGB", compression: "tiff_lzw" },
    ]);
    expect(tiffPages(b)).toHaveLength(3);
    expect(imageInfo(b).pages).toBe(3);
    const { pages, bytes } = await imagesToPdf([{ bytes: b }]);
    expect(pages).toHaveLength(3);
    expect(pdfimages(bytes)).toHaveLength(3);
    const batch = new ImageBatch();
    expect(await batch.addTiff(b)).toHaveLength(3);
  });
});

/** TIFF nhỏ tự dựng (little-endian, không nén, 8 bit xám) để thử cấu trúc độc hại. */
function rawTiff(w: number, h: number, opts: { nextIfd?: number; stripCount?: number; stripOffset?: number; entries?: [number, number, number, number][] } = {}): Uint8Array {
  const data = new Uint8Array(w * h).fill(200);
  const entries: [number, number, number, number][] = opts.entries ?? [
    [256, 4, 1, w],
    [257, 4, 1, h],
    [258, 3, 1, 8],
    [259, 3, 1, 1],
    [262, 3, 1, 1],
    [273, 4, 1, opts.stripOffset ?? 0], // điền sau
    [277, 3, 1, 1],
    [278, 4, 1, h],
    [279, 4, 1, opts.stripCount ?? w * h],
  ];
  const ifdOff = 8;
  const ifdSize = 2 + entries.length * 12 + 4;
  const dataOff = ifdOff + ifdSize;
  const buf = new Uint8Array(dataOff + data.length);
  const dv = new DataView(buf.buffer);
  buf.set([0x49, 0x49, 42, 0]);
  dv.setUint32(4, ifdOff, true);
  dv.setUint16(ifdOff, entries.length, true);
  entries.forEach(([tag, type, count, value], i) => {
    const e = ifdOff + 2 + i * 12;
    dv.setUint16(e, tag, true);
    dv.setUint16(e + 2, type, true);
    dv.setUint32(e + 4, count, true);
    const v = tag === 273 && opts.stripOffset === undefined ? dataOff : value;
    if (type === 3 && count === 1) dv.setUint16(e + 8, v, true);
    else dv.setUint32(e + 8, v, true);
  });
  dv.setUint32(ifdOff + 2 + entries.length * 12, opts.nextIfd ?? 0, true);
  buf.set(data, dataOff);
  return buf;
}

const code = (f: () => unknown) => {
  try {
    f();
    return "ok";
  } catch (e) {
    expect(e).toBeInstanceOf(TakiError);
    return (e as TakiError).detail ?? (e as TakiError).code;
  }
};

describe("TIFF độc hại", () => {
  it("tệp hợp lệ tự dựng đọc được và đặt vào PDF", async () => {
    const b = rawTiff(40, 30);
    expect(tiffPages(b)[0]).toMatchObject({ width: 40, height: 30 });
    expect((await imagesToPdf([{ bytes: b }])).pages).toHaveLength(1);
  });
  it("IFD trỏ vòng về chính nó → từ chối (không lặp vô hạn)", () => {
    expect(code(() => tiffPages(rawTiff(4, 4, { nextIfd: 8 })))).toBe("image.tiffLoop");
  });
  it("kích thước khai báo khổng lồ → vượt giới hạn điểm ảnh trước khi giải mã", () => {
    const b = rawTiff(4, 4, { entries: [[256, 4, 1, 60000], [257, 4, 1, 60000], [258, 3, 1, 8], [259, 3, 1, 1], [262, 3, 1, 1], [273, 4, 1, 0], [277, 3, 1, 1], [279, 4, 1, 16]] });
    expect(code(() => imageInfo(b))).toBe("image.tooLarge");
  });
  it("dải dữ liệu nằm ngoài tệp / số đếm khổng lồ → hỏng", () => {
    expect(code(() => tiffPages(rawTiff(4, 4, { stripOffset: 1_000_000 })))).toBe("image.tiff");
    const big = rawTiff(4, 4, { entries: [[256, 4, 1, 4], [257, 4, 1, 4], [273, 4, 0x7fffffff, 8], [279, 4, 1, 16]] });
    expect(code(() => tiffPages(big))).toBe("image.tiff");
  });
  it("BigTIFF: nhận ra là TIFF, báo kiểu chưa hỗ trợ", () => {
    const big = new Uint8Array([0x49, 0x49, 43, 0, 8, 0, 0, 0, 16, 0, 0, 0, 0, 0, 0, 0]);
    expect(sniffImage(big)).toBe("tiff");
    expect(() => imageInfo(big)).toThrow(/FORMAT_UNSUPPORTED: image.tiff$/);
  });
  it("nén không hỗ trợ / bit lạ → báo rõ", () => {
    const old = rawTiff(4, 4, { entries: [[256, 4, 1, 4], [257, 4, 1, 4], [258, 3, 1, 8], [259, 3, 1, 6], [273, 4, 1, 0], [279, 4, 1, 16]] });
    expect(code(() => tiffPages(old))).toBe("image.tiffCompression");
    const odd = rawTiff(4, 4, { entries: [[256, 4, 1, 4], [257, 4, 1, 4], [258, 3, 1, 32], [259, 3, 1, 1], [273, 4, 1, 0], [279, 4, 1, 16]] });
    expect(code(() => tiffPages(odd))).toBe("image.tiffBits");
  });
  it("đột biến ngẫu nhiên 3000 lần: chỉ TakiError, không treo", async () => {
    const base = rawTiff(24, 16);
    let seed = 42;
    const rnd = () => ((seed = (seed * 1103515245 + 12345) & 0x7fffffff) / 0x7fffffff);
    const t0 = Date.now();
    for (let k = 0; k < 3000; k++) {
      const b = base.slice();
      const n = 1 + Math.floor(rnd() * 6);
      for (let j = 0; j < n; j++) b[Math.floor(rnd() * b.length)] = Math.floor(rnd() * 256);
      try {
        const pages = tiffPages(b);
        if (pages[0].width * pages[0].height < 1_000_000) await imagesToPdf([{ bytes: b }]);
      } catch (e) {
        expect(e).toBeInstanceOf(TakiError);
      }
    }
    expect(Date.now() - t0).toBeLessThan(60_000);
  });
});

/** So điểm ảnh: ảnh trong PDF (pdfimages -png) với ảnh TIFF gốc đọc bằng Pillow — giải nén riêng phải khớp từng điểm. */
function samePixels(tif: string, pdf: Uint8Array): number {
  const f = path.join(tmp, `px-${Math.random().toString(36).slice(2)}`);
  writeFileSync(`${f}.pdf`, pdf);
  execFileSync("pdfimages", ["-png", `${f}.pdf`, f]);
  const py = `
import sys
from PIL import Image, ImageChops
a = Image.open(sys.argv[1]).convert("RGB"); b = Image.open(sys.argv[2]).convert("RGB")
assert a.size == b.size, (a.size, b.size)
print(max(x[1] for x in ImageChops.difference(a, b).getextrema()))
`;
  return Number(execFileSync("python3", ["-c", py, tif, `${f}-000.png`]).toString().trim());
}

describe.skipIf(!havePil)("TIFF · giải nén riêng khớp từng điểm ảnh", () => {
  for (const [mode, compression] of [["L", "tiff_lzw"], ["RGB", "tiff_lzw"], ["L", "packbits"], ["RGB", "tiff_adobe_deflate"], ["1", "group4"], ["L", "raw"]] as const) {
    it(`${mode} ${compression}`, async () => {
      const b = makeTiff(`px-${mode}-${compression}.tif`, [{ mode, compression }]);
      const f = path.join(tmp, `px-${mode}-${compression}.tif`);
      expect(samePixels(f, (await imagesToPdf([{ bytes: b }])).bytes)).toBe(0);
    });
  }
  it("TIFF chia ô (tile 64×64, LZW + predictor) qua ImageMagick", async () => {
    const f = path.join(tmp, "tiled.tif");
    try {
      execFileSync("convert", [scan, "-define", "tiff:tile-geometry=64x64", "-define", "tiff:predictor=2", "-compress", "LZW", f]);
    } catch {
      return; // không có ImageMagick
    }
    const b = new Uint8Array(readFileSync(f));
    expect(tiffPages(b)[0].tiled).toBe(true);
    expect(samePixels(f, (await imagesToPdf([{ bytes: b }])).bytes)).toBeLessThanOrEqual(1);
  });
});

/** Tệp TIFF tự dựng từ danh sách mục IFD (tag, kiểu, số đếm, giá trị/vị trí) + vùng dữ liệu. */
function craft(entries: [number, number, number, number][], data: Uint8Array, dataOff: number): Uint8Array {
  const ifdLen = 2 + entries.length * 12 + 4;
  const buf = new Uint8Array(Math.max(8 + ifdLen, dataOff + data.length));
  const dv = new DataView(buf.buffer);
  buf.set([0x49, 0x49, 42, 0]);
  dv.setUint32(4, 8, true);
  dv.setUint16(8, entries.length, true);
  entries.forEach(([tag, type, count, value], i) => {
    const e = 10 + i * 12;
    dv.setUint16(e, tag, true);
    dv.setUint16(e + 2, type, true);
    dv.setUint32(e + 4, count, true);
    if (type === 3 && count === 1) dv.setUint16(e + 8, value, true);
    else dv.setUint32(e + 8, value, true);
  });
  buf.set(data, dataOff);
  return buf;
}

describe("TIFF · rà soát độc lập (đầu vào dựng lại)", () => {
  it("1000 tag trùng, mỗi tag 118 nghìn phần tử chung một vùng dữ liệu → từ chối ngay (trước đây treo Main ~28 s)", () => {
    const entries: [number, number, number, number][] = [[256, 4, 1, 100], [257, 4, 1, 100], [273, 4, 1, 144080], [279, 4, 1, 10]];
    for (let i = 0; i < 996; i++) entries.push([296, 1, 118064, 12100]);
    const b = craft(entries, new Uint8Array(132_000), 12100);
    const t0 = Date.now();
    expect(code(() => imageInfo(b))).toBe("image.tiff");
    expect(Date.now() - t0).toBeLessThan(200);
  });
  it("mảng dải/ô lớn chỉ tốn ngân sách giá trị, không dựng mảng cho tag thường", () => {
    // Tag thường (296) với số đếm 1 triệu: chỉ đọc giá trị đầu.
    const b = craft([[256, 4, 1, 4], [257, 4, 1, 4], [258, 3, 1, 8], [273, 4, 1, 200], [279, 4, 1, 16], [296, 3, 1_000_000, 300]], new Uint8Array(2_000_100), 200);
    const t0 = Date.now();
    expect(tiffPages(b)).toHaveLength(1);
    expect(Date.now() - t0).toBeLessThan(200);
  });
  it("bom Deflate: ảnh 1×1, dải nén 300 KB → từ chối (độ dài nén vượt kích thước kỳ vọng)", () => {
    const z = zlib.deflateSync(Buffer.alloc(300 * 1024 * 1024));
    const b = craft([[256, 4, 1, 1], [257, 4, 1, 1], [258, 3, 1, 8], [259, 3, 1, 8], [262, 3, 1, 1], [273, 4, 1, 122], [277, 3, 1, 1], [278, 4, 1, 1], [279, 4, 1, z.length]], z, 122);
    expect(code(() => tiffPages(b))).toBe("image.tiff");
  });
  it("khuếch đại: 1000 dải trỏ cùng một khối nén → từ chối (vùng chồng nhau)", () => {
    const z = zlib.deflateSync(Buffer.alloc(10));
    const offs = new Uint8Array(4000);
    const cnts = new Uint8Array(4000);
    const dvo = new DataView(offs.buffer), dvc = new DataView(cnts.buffer);
    for (let i = 0; i < 1000; i++) {
      dvo.setUint32(i * 4, 9000, true);
      dvc.setUint32(i * 4, z.length, true);
    }
    const data = new Uint8Array(9000 + z.length);
    data.set(offs, 200);
    data.set(cnts, 4400);
    data.set(z, 9000 - 0);
    const b = craft([[256, 4, 1, 10], [257, 4, 1, 1000], [258, 3, 1, 8], [259, 3, 1, 8], [262, 3, 1, 1], [273, 4, 1000, 200], [277, 3, 1, 1], [278, 4, 1, 1], [279, 4, 1000, 4400]], data.subarray(200), 200);
    expect(code(() => tiffPages(b))).toBe("image.tiff");
  });
  it("ô rộng 0 / ô không bội 16 / số ô thiếu → từ chối (trước đây lặp vô hạn trong utif2)", () => {
    const base: [number, number, number, number][] = [[256, 4, 1, 10], [257, 4, 1, 10], [258, 3, 1, 8], [259, 3, 1, 1], [262, 3, 1, 1], [277, 3, 1, 1]];
    for (const [tw, th] of [[0, 16], [16, 0], [20, 16], [8192, 16]]) {
      const b = craft([...base, [322, 4, 1, tw], [323, 4, 1, th], [324, 4, 1, 300], [325, 4, 1, 1]], new Uint8Array(400), 300);
      expect(code(() => tiffPages(b))).toBe("image.tiff");
    }
  });
  it("Deflate hợp lệ về độ dài nhưng giải ra rất lớn: bộ giải nén dừng ở kích thước kỳ vọng", () => {
    const z = zlib.deflateSync(Buffer.alloc(64 * 1024 * 1024));
    const t0 = Date.now();
    const out = inflateCapped(new Uint8Array(z), 1000);
    expect(out.length).toBe(1000);
    expect(Date.now() - t0).toBeLessThan(500);
  });
});
