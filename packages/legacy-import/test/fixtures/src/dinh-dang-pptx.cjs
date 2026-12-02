const PptxGenJS = require("pptxgenjs");
const zlib = require("zlib");
// PNG 40x20 đỏ/xanh
function png(w, h) {
  const raw = Buffer.alloc((w * 3 + 1) * h);
  for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) { const o = y * (w * 3 + 1) + 1 + x * 3; raw[o] = x < w / 2 ? 220 : 30; raw[o + 1] = 60; raw[o + 2] = x < w / 2 ? 40 : 200; }
  const chunk = (t, d) => { const l = Buffer.alloc(4); l.writeUInt32BE(d.length); const td = Buffer.concat([Buffer.from(t), d]); const c = Buffer.alloc(4); c.writeUInt32BE(require("zlib").crc32 ? zlib.crc32(td) : crc(td)); return Buffer.concat([l, td, c]); };
  const ihdr = Buffer.alloc(13); ihdr.writeUInt32BE(w, 0); ihdr.writeUInt32BE(h, 4); ihdr[8] = 8; ihdr[9] = 2;
  return Buffer.concat([Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]), chunk("IHDR", ihdr), chunk("IDAT", zlib.deflateSync(raw)), chunk("IEND", Buffer.alloc(0))]);
}
function crc(b) { let c, t = []; for (let n = 0; n < 256; n++) { c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } c = 0xffffffff; for (const x of b) c = t[(c ^ x) & 0xff] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; }
(async () => {
  const p = new PptxGenJS(); p.layout = "LAYOUT_16x9";
  const s1 = p.addSlide(); s1.background = { color: "FFF4D6" };
  s1.addText("Kế hoạch quý Một", { x: 0.5, y: 0.3, w: 9, h: 1, fontSize: 40, bold: true, color: "C00000", fontFace: "Arial", align: "center" });
  s1.addText([{ text: "Mục tiêu ", options: { bold: true } }, { text: "tăng trưởng 15%", options: { italic: true, color: "1F5FD1", breakLine: true } }, { text: "Mở hai chi nhánh hư cấu", options: { bullet: true, breakLine: true } }, { text: "Đào tạo nhân viên", options: { bullet: true, underline: { style: "sng" } } }], { x: 0.6, y: 1.5, w: 5, h: 2.5, fontSize: 20, fontFace: "Times New Roman" });
  s1.addShape(p.ShapeType.rect, { x: 6, y: 1.5, w: 3, h: 1.2, fill: { color: "2E7D32" } });
  s1.addShape(p.ShapeType.ellipse, { x: 6.5, y: 3, w: 2, h: 1.5, fill: { color: "6A1B9A" }, line: { color: "000000" } });
  s1.addImage({ data: "image/png;base64," + png(40, 20).toString("base64"), x: 0.6, y: 4.2, w: 2, h: 1 });
  const s2 = p.addSlide();
  s2.addText("Trang hai", { x: 1, y: 1, w: 4, h: 1, fontSize: 32, color: "FFFFFF", fill: { color: "333399" } });
  s2.addText("Chữ nhỏ căn phải", { x: 5, y: 4, w: 4, h: 0.6, fontSize: 12, align: "right" });
  await p.writeFile({ fileName: process.argv[2] });
})();
