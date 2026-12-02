import { mkdtempSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import zlib from "node:zlib";
import { describe, expect, it } from "vitest";
import { PDFDocument } from "pdf-lib";
import { imageInfo } from "@taki/pdf-ops";
import { ImageJob } from "../src/main/image-job";
import { readImageHead } from "../src/main/image-head";

// eslint-disable-next-line @typescript-eslint/no-require-imports
const { createCanvas } = require("@napi-rs/canvas") as typeof import("@napi-rs/canvas");

const dir = mkdtempSync(path.join(os.tmpdir(), "taki-imgjob-"));
const chunk = (type: string, data: Buffer) => {
  const l = Buffer.alloc(4);
  l.writeUInt32BE(data.length);
  const td = Buffer.concat([Buffer.from(type), data]);
  const c = Buffer.alloc(4);
  c.writeUInt32BE(zlib.crc32(td) >>> 0);
  return Buffer.concat([l, td, c]);
};

describe("worker ảnh → PDF (ImageJob)", () => {
  it("đặt PNG/JPEG từng tệp một; ảnh động/WebP trả về để giải mã bằng trình duyệt; TIFF hỏng bị từ chối, TIFF 2 trang thành 2 trang PDF; kết thúc ra PDF", async () => {
    const c = createCanvas(60, 40);
    c.getContext("2d").fillRect(0, 0, 30, 20);
    const png = path.join(dir, "a.png");
    const jpg = path.join(dir, "b.jpg");
    const webp = path.join(dir, "c.webp");
    const tif = path.join(dir, "d.tif");
    const apng = path.join(dir, "e.png");
    writeFileSync(png, await c.encode("png"));
    writeFileSync(jpg, await c.encode("jpeg"));
    writeFileSync(webp, await c.encode("webp"));
    writeFileSync(tif, Buffer.from([0x49, 0x49, 42, 0, 8, 0, 0, 0]));
    // TIFF hai trang 8×6 xám không nén (tự dựng, little-endian).
    const tif2 = path.join(dir, "f.tif");
    {
      const ifd = (w: number, h: number, dataOff: number, next: number) => {
        const tags: [number, number, number][] = [[256, 4, w], [257, 4, h], [258, 3, 8], [259, 3, 1], [262, 3, 1], [273, 4, dataOff], [277, 3, 1], [278, 4, h], [279, 4, w * h]];
        const b = Buffer.alloc(2 + tags.length * 12 + 4);
        b.writeUInt16LE(tags.length, 0);
        tags.forEach(([t, ty, v], i) => {
          b.writeUInt16LE(t, 2 + i * 12);
          b.writeUInt16LE(ty, 4 + i * 12);
          b.writeUInt32LE(1, 6 + i * 12);
          if (ty === 3) b.writeUInt16LE(v, 10 + i * 12);
          else b.writeUInt32LE(v, 10 + i * 12);
        });
        b.writeUInt32LE(next, 2 + tags.length * 12);
        return b;
      };
      const ifdLen = 2 + 9 * 12 + 4;
      const d1 = 8 + ifdLen, i2 = d1 + 48, d2 = i2 + ifdLen;
      writeFileSync(tif2, Buffer.concat([Buffer.from([0x49, 0x49, 42, 0, 8, 0, 0, 0]), ifd(8, 6, d1, i2), Buffer.alloc(48, 90), ifd(8, 6, d2, 0), Buffer.alloc(48, 200)]));
    }
    const ih = Buffer.alloc(13);
    ih.writeUInt32BE(20);
    ih.writeUInt32BE(20, 4);
    ih[8] = 8;
    ih[9] = 6;
    const ac = Buffer.alloc(8);
    ac.writeUInt32BE(2);
    writeFileSync(apng, Buffer.concat([Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), chunk("IHDR", ih), chunk("acTL", ac), chunk("IDAT", zlib.deflateSync(Buffer.alloc(81 * 20))), chunk("IEND", Buffer.alloc(0))]));

    const job = new ImageJob();
    expect(await job.handle({ op: "begin", title: "Ảnh" })).toMatchObject({ ok: true });
    expect(await job.handle({ op: "add", path: png })).toMatchObject({ ok: true, kind: "added" });
    expect(await job.handle({ op: "add", path: jpg })).toMatchObject({ ok: true, kind: "added" });
    const w = await job.handle({ op: "add", path: webp });
    expect(w).toMatchObject({ ok: true, kind: "needsDecode", mime: "image/webp" });
    const a = await job.handle({ op: "add", path: apng });
    expect(a).toMatchObject({ ok: true, kind: "needsDecode", mime: "image/png", info: { animated: true } });
    expect(await job.handle({ op: "add", path: tif })).toMatchObject({ ok: false, code: "INVALID_FILE" });
    expect(await job.handle({ op: "add", path: tif2 })).toMatchObject({ ok: true, kind: "added", pages: 2 });
    // Ảnh đã giải mã (giả lập trình duyệt trả PNG) giữ DPI gốc truyền vào.
    expect(await job.handle({ op: "addDecoded", png: new Uint8Array(await c.encode("png")), dpiX: 144, dpiY: 144 })).toMatchObject({ ok: true, kind: "added", width: 30, height: 20 });
    const done = await job.handle({ op: "finish" });
    expect(done.ok && done.kind === "done").toBe(true);
    if (done.ok && done.kind === "done") expect((await PDFDocument.load(done.bytes)).getPageCount()).toBe(5);
  });

  it("phân loại JPEG có đoạn siêu dữ liệu lớn (5 × 64 KB XMP) trước SOF: vẫn đọc đúng kích thước và hướng EXIF", async () => {
    const c = createCanvas(40, 30);
    c.getContext("2d").fillRect(0, 0, 40, 30);
    const jp = Buffer.from(await c.encode("jpeg"));
    const xmp = Buffer.alloc(65537);
    xmp.writeUInt16BE(0xffe1);
    xmp.writeUInt16BE(65535, 2);
    xmp.write("http://ns.adobe.com/xmp/extension/\0", 4, "binary");
    // EXIF hướng 6 đặt SAU các đoạn XMP lớn.
    const tiff = Buffer.alloc(8 + 2 + 12 + 4);
    tiff.write("MM", 0, "ascii");
    tiff.writeUInt16BE(42, 2);
    tiff.writeUInt32BE(8, 4);
    tiff.writeUInt16BE(1, 8);
    tiff.writeUInt16BE(0x0112, 10);
    tiff.writeUInt16BE(3, 12);
    tiff.writeUInt32BE(1, 14);
    tiff.writeUInt16BE(6, 18);
    const payload = Buffer.concat([Buffer.from("Exif\0\0", "binary"), tiff]);
    const exif = Buffer.concat([Buffer.from([0xff, 0xe1, (payload.length + 2) >> 8, (payload.length + 2) & 255]), payload]);
    const f = path.join(dir, "meta.jpg");
    const all = Buffer.concat([jp.subarray(0, 2), xmp, xmp, xmp, xmp, xmp, exif, jp.subarray(2)]);
    writeFileSync(f, all);
    const head = await readImageHead(f, all.length);
    expect(head.length).toBeLessThan(64 * 1024);
    expect(imageInfo(head)).toMatchObject({ kind: "jpeg", width: 40, height: 30, orientation: 6 });
  });
});
