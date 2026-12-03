import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { describe, expect, it } from "vitest";
import { TakiError } from "@taki/core";
import zlib from "node:zlib";
import { ImageBatch, decodeTiffJpeg, imageInfo, imagesToPdf, inflateCapped, requiresDecode, sniffImage, tiffPages } from "../src/index";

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

describe.skipIf(!havePil)("TIFF · JPEG (nén 7) và PlanarConfiguration 2", () => {
  const im = (args: string[], f: string) => {
    try {
      execFileSync("convert", [scan, ...args, f]);
      return new Uint8Array(readFileSync(f));
    } catch {
      return null; // không có ImageMagick
    }
  };
  /** So với ảnh tham chiếu do ImageMagick đổi sang PNG 8 bit (Pillow không đọc đúng RGB/xám 16 bit). */
  const sameIM = (f: string, pdf: Uint8Array) => {
    execFileSync("convert", [f, "-depth", "8", `${f}.ref.png`]);
    return samePixels(`${f}.ref.png`, pdf);
  };
  it("JPEG kiểu mới (Pillow/libtiff, YCbCr, JPEGTables) → điểm ảnh gần đúng bản gốc", async () => {
    for (const mode of ["RGB", "L"]) {
      const b = makeTiff(`jpeg-${mode}.tif`, [{ mode, compression: "jpeg" }]);
      const pg = tiffPages(b)[0];
      expect(pg.compression).toBe(7);
      const pdf = (await imagesToPdf([{ bytes: b }])).bytes;
      // Bộ giải mã JPEG khác nhau làm tròn khác nhau một chút (pdf.js vs libjpeg)
      expect(samePixels(path.join(tmp, `jpeg-${mode}.tif`), pdf)).toBeLessThanOrEqual(24);
    }
  });
  it("JPEG chia ô 64×64 (ImageMagick)", async () => {
    const f = path.join(tmp, "jpeg-tiled.tif");
    const b = im(["-define", "tiff:tile-geometry=64x64", "-compress", "JPEG", "-quality", "92"], f);
    if (!b) return;
    expect(tiffPages(b)[0]).toMatchObject({ compression: 7, tiled: true });
    expect(samePixels(f, (await imagesToPdf([{ bytes: b }])).bytes)).toBeLessThanOrEqual(24);
  });
  it("PlanarConfiguration 2: RGB LZW + predictor, RGB 16 bit big-endian, chia ô", async () => {
    const cases: [string, string[]][] = [
      ["planar-lzw.tif", ["-type", "TrueColor", "-interlace", "plane", "-define", "tiff:predictor=2", "-compress", "LZW"]],
      ["planar-16.tif", ["-type", "TrueColor", "-interlace", "plane", "-depth", "16", "-endian", "MSB", "-compress", "Zip"]],
      ["planar-tiled.tif", ["-type", "TrueColor", "-interlace", "plane", "-define", "tiff:tile-geometry=64x64", "-compress", "None"]],
    ];
    for (const [name, args] of cases) {
      const f = path.join(tmp, name);
      const b = im(args, f);
      if (!b) return;
      expect(tiffPages(b)[0].planar).toBe(true);
      expect(sameIM(f, (await imagesToPdf([{ bytes: b }])).bytes), name).toBeLessThanOrEqual(1);
    }
  });
  it("đối chiếu với ImageMagick (rà soát 4): planar 16 bit + predictor LSB/MSB, ô lẻ, JPEG dải/ô lẻ, xám, không lấy mẫu con, CMYK", async () => {
    const crop = ["-crop", "301x97+0+0", "+repage"];
    const cases: [string, string[], number][] = [
      ["r4-p16pred-lsb.tif", [...crop, "-type", "TrueColor", "-interlace", "plane", "-depth", "16", "-endian", "LSB", "-define", "tiff:predictor=2", "-compress", "LZW"], 1],
      ["r4-p16pred-msb.tif", [...crop, "-type", "TrueColor", "-interlace", "plane", "-depth", "16", "-endian", "MSB", "-define", "tiff:predictor=2", "-compress", "Zip"], 1],
      ["r4-ptile-odd.tif", [...crop, "-type", "TrueColor", "-interlace", "plane", "-depth", "16", "-define", "tiff:tile-geometry=64x48", "-compress", "None"], 1],
      ["r4-jpeg-rps.tif", [...crop, "-type", "TrueColor", "-define", "tiff:rows-per-strip=16", "-compress", "JPEG"], 2],
      ["r4-jpeg-tile-odd.tif", [...crop, "-type", "TrueColor", "-define", "tiff:tile-geometry=32x32", "-compress", "JPEG"], 2],
      ["r4-jpeg-gray-odd.tif", [...crop, "-type", "Grayscale", "-define", "tiff:rows-per-strip=8", "-compress", "JPEG"], 2],
      ["r4-jpeg-rgb-nosub.tif", [...crop, "-type", "TrueColor", "-sampling-factor", "1x1", "-compress", "JPEG"], 2],
      ["r4-cmyk-planar.tif", [...crop, "-colorspace", "CMYK", "-interlace", "plane", "-compress", "LZW"], 1],
    ];
    for (const [name, args, tol] of cases) {
      const f = path.join(tmp, name);
      const b = im(args, f);
      if (!b) return;
      expect(sameIM(f, (await imagesToPdf([{ bytes: b }])).bytes), name).toBeLessThanOrEqual(tol);
    }
  });
  it("JPEG lũy tiến quá nhiều lượt quét trong TIFF → từ chối trước khi giải mã", () => {
    const f = path.join(tmp, "r4-prog.jpg");
    try {
      execFileSync("convert", [scan, "-crop", "64x64+0+0", "+repage", "-type", "TrueColor", "-interlace", "JPEG", f]);
    } catch {
      return;
    }
    const jpg = new Uint8Array(readFileSync(f));
    expect(decodeTiffJpeg(jpg, { off: 0, len: jpg.length }, undefined, 64, 64, 64, 3).length).toBeGreaterThanOrEqual(64 * 64 * 3);
    const pad = new Uint8Array(100 * 4);
    for (let k = 0; k < 100; k++) pad.set([0xff, 0xda, 0, 2], k * 4);
    const bomb = new Uint8Array(jpg.length + pad.length);
    bomb.set(jpg.subarray(0, jpg.length - 2));
    bomb.set(pad, jpg.length - 2);
    bomb.set(jpg.subarray(jpg.length - 2), jpg.length - 2 + pad.length);
    expect(() => decodeTiffJpeg(bomb, { off: 0, len: bomb.length }, undefined, 64, 64, 64, 3)).toThrow(/image.tiffJpeg/);
  });
  it("16 bit big-endian LZW (thứ tự byte giữ đúng sau khi giải nén riêng)", async () => {
    const f = path.join(tmp, "be16.tif");
    const b = im(["-type", "TrueColor", "-depth", "16", "-endian", "MSB", "-compress", "LZW"], f);
    if (!b) return;
    expect(sameIM(f, (await imagesToPdf([{ bytes: b }])).bytes)).toBeLessThanOrEqual(1);
  });
  it("JPEG trong TIFF khai SOF khổng lồ / hỏng → từ chối trước khi giải mã; đột biến: chỉ TakiError", async () => {
    const b = makeTiff("jpeg-bomb.tif", [{ mode: "RGB", compression: "jpeg" }]);
    const pg = tiffPages(b)[0];
    const c = pg.chunks[0];
    // Tìm SOF0 trong dải đầu và sửa kích thước thành 60000×60000.
    const bomb = b.slice();
    for (let i = c.off; i < c.off + c.len - 9; i++)
      if (bomb[i] === 0xff && bomb[i + 1] === 0xc0) {
        bomb[i + 5] = 0xea;
        bomb[i + 6] = 0x60;
        bomb[i + 7] = 0xea;
        bomb[i + 8] = 0x60;
        break;
      }
    const t = Date.now();
    await expect(imagesToPdf([{ bytes: bomb }])).rejects.toMatchObject({ detail: "image.tiffJpeg" });
    expect(Date.now() - t).toBeLessThan(2000);
    let seed = 9;
    const rnd = () => ((seed = (seed * 1103515245 + 12345) & 0x7fffffff) / 0x7fffffff);
    for (let k = 0; k < 150; k++) {
      const m = b.slice();
      for (let j = 0; j < 6; j++) m[c.off + Math.floor(rnd() * c.len)] = Math.floor(rnd() * 256);
      try {
        await imagesToPdf([{ bytes: m }]);
      } catch (e) {
        expect(e).toBeInstanceOf(TakiError);
      }
    }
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
