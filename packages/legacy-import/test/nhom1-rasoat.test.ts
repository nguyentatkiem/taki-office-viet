/**
 * Hồi quy đợt rà soát nhóm 1 (DOC/PPT tích hợp): quan hệ ảnh trong chú thích, chú thích hỏng, đầu trang kế thừa,
 * ngân sách giải nén / hình học, bảng Ipat, danh sách đánh số riêng, kiểu chú thích cuối, lề, nhóm lật/xoay.
 * Tệp mẫu hư cấu: fixtures/nhom1-rasoat.doc (src/nhom1-rasoat.fodt), fixtures/nhom1-chu-thich-hong.doc.gz (xem README).
 */
import { readFileSync } from "node:fs";
import path from "node:path";
import { deflateSync, gunzipSync } from "node:zlib";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { Cfb } from "../src/cfb";
import { readDoc } from "../src/doc";
import { blipImage, shadePct } from "../src/docfmt";
import { convertLegacy } from "../src/index";
import type { TextDoc } from "../src/model";
import { writeDocx } from "../src/ooxml";
import { readPpt } from "../src/ppt";
import { writeCfb } from "./build";

const fx = (n: string) => {
  const b = new Uint8Array(readFileSync(path.join(__dirname, "fixtures", n)));
  return n.endsWith(".gz") ? new Uint8Array(gunzipSync(b)) : b;
};

/** Mọi r:embed / r:id / r:link trong mọi phần XML phải có quan hệ tương ứng trong tệp .rels của phần đó. */
async function danglingRels(bytes: Uint8Array): Promise<string[]> {
  const z = await JSZip.loadAsync(bytes);
  const bad: string[] = [];
  for (const name of Object.keys(z.files)) {
    if (!name.endsWith(".xml") || z.files[name].dir) continue;
    const xml = await z.file(name)!.async("string");
    const ids = [...xml.matchAll(/\br:(?:embed|id|link)="([^"]*)"/g)].map((m) => m[1]);
    if (!ids.length) continue;
    const dir = path.posix.dirname(name);
    const relsName = `${dir === "." ? "" : dir + "/"}_rels/${path.posix.basename(name)}.rels`;
    const rels = z.file(relsName) ? await z.file(relsName)!.async("string") : "";
    const have = new Set([...rels.matchAll(/\bId="([^"]*)"/g)].map((m) => m[1]));
    for (const id of ids) if (!have.has(id)) bad.push(`${name}: ${id}`);
  }
  return bad;
}

const PNG = new Uint8Array(Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFBQIAX8jx0gAAAABJRU5ErkJggg==", "base64"));
const EMF = (() => {
  const b = Buffer.alloc(108);
  b.writeUInt32LE(1, 0);
  b.writeUInt32LE(108, 4);
  b.writeUInt32LE(0x464d4520, 40);
  return new Uint8Array(b);
})();

describe("DOCX: quan hệ, chú thích, kiểu", () => {
  it("ảnh trong chú thích/đầu trang: mọi r:embed đều có quan hệ (tệp mẫu + dựng tay)", async () => {
    const out = await convertLegacy(fx("nhom1-rasoat.doc"), "nhom1-rasoat.doc");
    expect(await danglingRels(out.bytes)).toEqual([]);
    const z = await JSZip.loadAsync(out.bytes);
    expect(await z.file("word/footnotes.xml")!.async("string")).toMatch(/Chú thích có ảnh/);
    expect(await z.file("word/endnotes.xml")!.async("string")).toMatch(/Chú thích cuối có ảnh/);
    expect(await danglingRels((await convertLegacy(fx("nhom1.doc"), "nhom1.doc")).bytes)).toEqual([]);
    const img = (ext: "png" | "emf") => ({ image: ext === "png" ? PNG : EMF, ext, widthPx: 10, heightPx: 10 });
    const doc: TextDoc = {
      blocks: [],
      sections: [{ blocks: [{ type: "p", runs: [{ text: "a" }, { noteRef: 1 }, { noteRef: 1, endnote: true }, img("emf")] }], headers: { default: [{ type: "p", runs: [img("png"), img("emf")] }] } }],
      footnotes: new Map([[1, [{ type: "p", runs: [{ text: "fn" }, img("png"), img("emf")] }]]]),
      endnotes: new Map([[1, [{ type: "p", runs: [{ text: "en" }, img("emf")] }]]]),
    };
    expect(await danglingRels(await writeDocx(doc))).toEqual([]);
  });

  it("kiểu dùng trong document/footnotes/endnotes đều có trong styles.xml (không còn EndnoteReference thiếu)", async () => {
    const out = await convertLegacy(fx("nhom1-rasoat.doc"), "nhom1-rasoat.doc");
    const z = await JSZip.loadAsync(out.bytes);
    const styles = await z.file("word/styles.xml")!.async("string");
    const ids = new Set([...styles.matchAll(/w:styleId="([^"]*)"/g)].map((m) => m[1]));
    for (const part of ["word/document.xml", "word/footnotes.xml", "word/endnotes.xml"]) {
      const xml = await z.file(part)!.async("string");
      for (const m of xml.matchAll(/<w:(?:rStyle|pStyle) w:val="([^"]*)"/g)) expect(ids, `${part}: ${m[1]}`).toContain(m[1]);
    }
    expect(await z.file("word/endnotes.xml")!.async("string")).toMatch(/<w:endnoteRef\/>/);
  });

  it("chú thích hỏng: không để dấu tham chiếu treo, chú thích khác vẫn giữ", async () => {
    // Mạch chú thích cuối trang có 10.050 ký tự mở trường lồng nhau (quá sâu → lỗi khi đọc); chú thích cuối tài liệu còn tốt.
    const b = fx("nhom1-chu-thich-hong.doc.gz");
    const r = readDoc(b);
    expect(r.footnotes.size + r.endnotes.size).toBe(1);
    const refs = r.blocks.flatMap((x) => (x.type === "p" ? x.runs.filter((y) => "noteRef" in y) : []));
    expect(refs).toHaveLength(1);
    const out = await convertLegacy(b, "hong.doc");
    expect(out.notes.join(" ")).toMatch(/chú thích/);
    const z = await JSZip.loadAsync(out.bytes);
    const doc = await z.file("word/document.xml")!.async("string");
    const fnIds = [...doc.matchAll(/<w:footnoteReference w:id="(\d+)"/g)].map((m) => m[1]);
    const fn = z.file("word/footnotes.xml") ? await z.file("word/footnotes.xml")!.async("string") : "";
    for (const id of fnIds) expect(fn).toMatch(new RegExp(`<w:footnote w:id="${id}"`));
    // Bộ ghi: dấu tham chiếu tới chú thích không có nội dung bị bỏ.
    const w = await JSZip.loadAsync(await writeDocx({ blocks: [{ type: "p", runs: [{ text: "x" }, { noteRef: 5 }, { noteRef: 2, endnote: true }] }], footnotes: new Map(), endnotes: new Map() }));
    expect(await w.file("word/document.xml")!.async("string")).not.toMatch(/footnoteReference|endnoteReference/);
  });

  it("danh sách: mỗi danh sách gốc đánh số lại, kiểu số theo mức (thập phân, a, i)", async () => {
    const r = readDoc(fx("nhom1-rasoat.doc"));
    const lists = r.blocks.flatMap((x) => (x.type === "p" && x.list?.ordered ? [x.list] : []));
    expect(new Set(lists.map((l) => l.id)).size).toBe(2);
    const out = await convertLegacy(fx("nhom1-rasoat.doc"), "nhom1-rasoat.doc");
    const z = await JSZip.loadAsync(out.bytes);
    const doc = await z.file("word/document.xml")!.async("string");
    const numOf = (text: string) => new RegExp(`<w:numId w:val="(\\d+)"/>[\\s\\S]*?${text}`).exec(doc.slice(0, doc.indexOf(text) + text.length).split("<w:p>").pop()!)?.[1];
    expect(numOf("Số A1")).toBeTruthy();
    expect(numOf("Số B1")).toBeTruthy();
    expect(numOf("Số A1")).not.toBe(numOf("Số B1"));
    const numbering = await z.file("word/numbering.xml")!.async("string");
    expect(numbering).toMatch(/<w:lvl w:ilvl="1"[^>]*>[\s\S]*?<w:numFmt w:val="lowerLetter"\/>/);
    expect(numbering).toMatch(/<w:lvl w:ilvl="1"[^>]*>[\s\S]*?<w:numFmt w:val="lowerRoman"\/>/);
  });
});

/** Vị trí cặp fc/lcb thứ i trong FibRgFcLcb của luồng WordDocument. */
function fcLcbOff(wd: Uint8Array, i: number): number {
  const dv = new DataView(wd.buffer, wd.byteOffset, wd.byteLength);
  let off = 32;
  off += 2 + dv.getUint16(off, true) * 2;
  off += 2 + dv.getUint16(off, true) * 4;
  return off + 2 + i * 8;
}

describe("DOC: đầu trang kế thừa", () => {
  it("phần không tự định nghĩa đầu/chân trang → không chép lại (OOXML tự kế thừa)", async () => {
    const src = fx("nhom1-rasoat.doc");
    const cfb = new Cfb(src);
    const wd = new Uint8Array(cfb.read("WordDocument")!);
    const tname = new DataView(wd.buffer).getUint16(0x0a, true) & 0x200 ? "1Table" : "0Table";
    const table = new Uint8Array(cfb.read(tname)!);
    const o = fcLcbOff(wd, 11);
    const fc = new DataView(wd.buffer).getUint32(o, true);
    const lcb = new DataView(wd.buffer).getUint32(o + 4, true);
    const tdv = new DataView(table.buffer);
    const n = lcb / 4;
    expect(n).toBeGreaterThanOrEqual(19);
    // Mạch của phần 2 (chỉ số 12…17) → độ dài 0: dồn cp đầu của chúng về cuối mạch 11.
    const end11 = tdv.getInt32(fc + 12 * 4, true);
    for (let k = 13; k <= 18; k++) tdv.setInt32(fc + k * 4, end11, true);
    // Phần nội dung từ 12…18 dồn vào mạch 18 (dấu kết) — không ảnh hưởng mạch thật.
    const others = [{ name: "WordDocument", data: wd }, { name: tname, data: table }, ...["Data"].flatMap((s) => (cfb.read(s) ? [{ name: s, data: new Uint8Array(cfb.read(s)!) }] : []))];
    const b = writeCfb(others);
    const r = readDoc(b);
    expect(r.sections).toHaveLength(2);
    expect(Object.keys(r.sections[0].headers).length).toBeGreaterThan(0);
    expect(r.sections[1].headers).toEqual({});
    expect(r.sections[1].footers).toEqual({});
    const out = await convertLegacy(b, "ke-thua.doc");
    const z = await JSZip.loadAsync(out.bytes);
    const doc = await z.file("word/document.xml")!.async("string");
    const sects = doc.match(/<w:sectPr>[\s\S]*?<\/w:sectPr>/g)!;
    expect(sects).toHaveLength(2);
    expect(sects[0]).toMatch(/headerReference/);
    expect(sects[1]).not.toMatch(/headerReference|footerReference/);
    // Ảnh đầu trang (PNG) chỉ có một bản; hai ảnh còn lại là ảnh trong chú thích/chú thích cuối (giữ từ đợt nhóm 2).
    expect(Object.keys(z.files).filter((f) => f.startsWith("word/media/") && !z.files[f].dir)).toHaveLength(3);
  });
});

describe("DOCX: lề, đầu trang chỉ có bảng", () => {
  it("lề lớn hơn khổ giấy → kẹp; đầu trang kết thúc bằng bảng → thêm đoạn rỗng", async () => {
    const out = await writeDocx({
      blocks: [],
      sections: [
        {
          blocks: [{ type: "p", runs: [{ text: "x" }] }],
          page: { widthTw: 3000, heightTw: 2000, margin: { top: 9000, bottom: 9000, left: 9000, right: 100, header: 9000 } },
          headers: { default: [{ type: "table", rows: [{ cells: [{ blocks: [{ type: "p", runs: [{ text: "ô" }] }] }] }] }] },
        },
      ],
    });
    const z = await JSZip.loadAsync(out);
    const doc = await z.file("word/document.xml")!.async("string");
    const m = /<w:pgMar ([^>]*)\/>/.exec(doc)![1];
    const v = (k: string) => Number(new RegExp(`w:${k}="(-?\\d+)"`).exec(m)![1]);
    expect(v("top") + v("bottom")).toBeLessThanOrEqual(2000 - 1440);
    expect(v("left") + v("right")).toBeLessThanOrEqual(3000 - 1440);
    expect(v("header")).toBeLessThanOrEqual(v("top"));
    const hdr = await z.file(Object.keys(z.files).find((f) => /word\/header\d+\.xml$/.test(f))!)!.async("string");
    expect(hdr).toMatch(/<\/w:tbl><w:p[\s>/][\s\S]*<\/w:hdr>$/);
  });
});

describe("Ipat", () => {
  it("bảng tra [MS-DOC]: 35–62 không tuyến tính, mẫu sọc ≈ 33%/20%", () => {
    expect([35, 36, 37, 38, 39, 40, 43, 61, 62].map(shadePct)).toEqual([2.5, 7.5, 12.5, 15, 17.5, 22.5, 35, 97.5, 97]);
    expect([2, 13, 14, 19, 20, 25, 0, 1, 26].map(shadePct)).toEqual([5, 90, 33, 33, 20, 20, 0, 0, 0]);
  });
});

// ---------------- PPT dựng tay: bom giải nén chung một BLIP, hình tự do nhân bản, nhóm lật ----------------
const u16 = (...v: number[]) => Buffer.concat(v.map((n) => { const b = Buffer.alloc(2); b.writeUInt16LE(n & 0xffff); return b; }));
const u32 = (...v: number[]) => Buffer.concat(v.map((n) => { const b = Buffer.alloc(4); b.writeUInt32LE(n >>> 0); return b; }));
const i16 = (...v: number[]) => Buffer.concat(v.map((n) => { const b = Buffer.alloc(2); b.writeInt16LE(n); return b; }));
const rh = (vi: number, type: number, body: Buffer) => Buffer.concat([u16(vi), u16(type), u32(body.length), body]);
const fopt = (props: [number, number | Buffer][]) => {
  const fixed = props.map(([id, v]) => (Buffer.isBuffer(v) ? Buffer.concat([u16(id | 0x8000), u32(v.length)]) : Buffer.concat([u16(id), u32(v)])));
  const cx = props.flatMap(([, v]) => (Buffer.isBuffer(v) ? [v] : []));
  return rh((props.length << 4) | 3, 0xf00b, Buffer.concat([...fixed, ...cx]));
};
const sp = (type: number, flags: number, anchor: number[], props: [number, number | Buffer][], child = false) =>
  rh(0xf, 0xf004, Buffer.concat([rh((type << 4) | 2, 0xf00a, u32(1024, flags)), fopt(props), child ? rh(0, 0xf00f, u32(...anchor)) : rh(0, 0xf010, i16(...anchor))]));

/** PPT tối giản: N slide (SlidePersist) cùng trỏ một container slide; tùy chọn kho ảnh + luồng Pictures. */
function mkPpt(spgrBody: Buffer, nSlides: number, extra?: { dgg: Buffer; pictures: Buffer }): Uint8Array {
  const spgr = rh(0xf, 0xf003, Buffer.concat([rh(0xf, 0xf004, rh(2, 0xf00a, u32(1023, 0x0005))), spgrBody]));
  const dg = rh(0xf, 0xf002, Buffer.concat([rh(1 << 4, 0xf008, u32(2, 1030)), spgr]));
  const slide = rh(0xf, 0x3ee, Buffer.concat([rh(2, 0x3ef, Buffer.alloc(24)), rh(0xf, 0x040c, dg)]));
  const slwt = rh(0xf, 0xff0, Buffer.concat(Array.from({ length: nSlides }, (_, i) => rh(0, 0x3f3, u32(1, 0, 0, 256 + i, 0)))));
  const docC = rh(0xf, 0x3e8, Buffer.concat([rh(1, 0x3e9, Buffer.concat([u32(5760, 4320), Buffer.alloc(32)])), slwt, ...(extra ? [rh(0xf, 0x040b, extra.dgg)] : [])]));
  const docOff = slide.length;
  const pdOff = docOff + docC.length;
  const pd = rh(0, 0x1772, u32((2 << 20) | 1, 0, docOff));
  const ueOff = pdOff + pd.length;
  const stream = Buffer.concat([slide, docC, pd, rh(0, 0xff5, u32(0, 0, 0, pdOff, 2, 3, 0))]);
  const cu = rh(0, 0xff6, Buffer.concat([u32(20, 0xe391c05f, ueOff), Buffer.alloc(8)]));
  return writeCfb([
    { name: "PowerPoint Document", data: new Uint8Array(stream) },
    { name: "Current User", data: new Uint8Array(cu) },
    ...(extra ? [{ name: "Pictures", data: new Uint8Array(extra.pictures) }] : []),
  ]);
}

describe("PPT: ngân sách", () => {
  it("2000 mục FBSE trỏ cùng một BLIP EMF nén 20 MB → giải nén một lần, nhanh", async () => {
    const N = 2000;
    const raw = Buffer.alloc(20_000_000);
    raw.writeUInt32LE(1, 0);
    raw.writeUInt32LE(108, 4); // chữ ký sai → ảnh bị loại sau khi giải nén (trường hợp tệ nhất cho CPU)
    const zd = deflateSync(raw, { level: 9 });
    const mfh = Buffer.concat([u32(raw.length), u32(0, 0, 1000, 1000), u32(914400, 914400), u32(zd.length), Buffer.from([0, 0xfe])]);
    const pictures = rh(0x3d4 << 4, 0xf01a, Buffer.concat([Buffer.alloc(16), mfh, zd]));
    const fbse = rh((2 << 4) | 2, 0xf007, Buffer.concat([Buffer.from([2, 2]), Buffer.alloc(16), u16(0), u32(pictures.length), u32(1), u32(0), Buffer.from([0, 0, 0, 0])]));
    const dgg = rh(0xf, 0xf000, Buffer.concat([rh(0, 0xf006, u32(2048, 2, 1, 1)), rh((N << 4) | 0xf, 0xf001, Buffer.concat(Array.from({ length: N }, () => fbse)))]));
    const shapes = Buffer.concat(Array.from({ length: N }, (_, i) => sp(75, 0x0a00, [100, 100, 300, 300], [[0x104, i + 1]])));
    const b = mkPpt(shapes, 1, { dgg, pictures });
    const t = Date.now();
    const out = await convertLegacy(b, "bom.ppt");
    expect(Date.now() - t).toBeLessThan(10_000); // trước: ~60 s, ~40 GB giải nén
    expect(out.notes.join(" ")).toMatch(/ảnh không chuyển được/);
  }, 60_000);

  it("ngân sách giải nén dùng chung: hết ngân sách → không giải nén nữa", () => {
    const emf = Buffer.concat([u32(1, 108), Buffer.alloc(32), u32(0x464d4520), Buffer.alloc(964)]);
    const zd = deflateSync(emf);
    const body = Buffer.concat([Buffer.alloc(16), u32(emf.length), u32(0, 0, 1000, 500), u32(914400, 457200), u32(zd.length), Buffer.from([0, 0xfe]), zd]);
    const blip = new Uint8Array(Buffer.concat([u16(0x3d4 << 4), u16(0xf01a), u32(body.length), body]));
    const z = { left: emf.length * 2 + 10 };
    expect(blipImage(blip, 0, 1e9, 1e9, z)).not.toBeNull();
    expect(blipImage(blip, 0, 1e9, 1e9, z)).not.toBeNull();
    expect(blipImage(blip, 0, 1e9, 1e9, z)).toBeNull();
    expect(z.left).toBe(10);
  });

  it("hình tự do nhân bản qua 100 slide cùng bản vẽ → ngân sách hình học, cắt bớt, nhanh", async () => {
    const S = 50;
    const P = 10_000;
    const verts = Buffer.concat([u16(2, 2, 8), u32(0, 0, 100, 100)]);
    const segs = Buffer.concat([u16(P, P, 2), u16(0x4000, 0x0001), ...Array.from({ length: P - 2 }, () => u16(0x6001))]);
    const shapes = Buffer.concat(Array.from({ length: S }, () => sp(0, 0x0a00, [100, 100, 300, 300], [[0x1bf, 0x100010], [0x181, 0xff], [0x145, verts], [0x146, segs]])));
    const b = mkPpt(shapes, 100);
    const r = readPpt(b, new Cfb(b));
    const pts = r.slides.reduce((n, s) => n + (s.shapes ?? []).reduce((k, sh) => k + (sh.path?.length ?? 0), 0), 0);
    expect(pts).toBeGreaterThan(0);
    expect(pts).toBeLessThanOrEqual(2_000_000);
    expect(r.truncated).toBe(true);
    const t = Date.now();
    await convertLegacy(b, "tu-do.ppt");
    expect(Date.now() - t).toBeLessThan(15_000); // trước: ~37 s, ~5 GB
  }, 60_000);
});

describe("PPT: nhóm lật/xoay", () => {
  it("lật ngang nhóm → hình con đổi bên + lật; xoay nhóm 180° → hình con quay quanh tâm nhóm", () => {
    const FILL: [number, number][] = [[0x1bf, 0x100010], [0x181, 0xff]];
    const group = (flags: number, rot: number) =>
      rh(
        0xf,
        0xf003,
        Buffer.concat([
          rh(0xf, 0xf004, Buffer.concat([rh(2, 0xf00a, u32(1030, 0x0201 | flags)), ...(rot ? [fopt([[0x0004, rot << 16]])] : []), rh(0, 0xf009, u32(0, 0, 200, 100)), rh(0, 0xf010, i16(100, 100, 300, 200))])),
          sp(1, 0x0a02, [0, 0, 100, 100], FILL, true),
        ]),
      );
    const box = (b: Uint8Array) => {
      const s = readPpt(b, new Cfb(b)).slides[0].shapes![0];
      return { x: Math.round(s.x * 576), y: Math.round(s.y * 576), w: Math.round(s.w * 576), flipH: !!s.flipH, rotate: s.rotate ?? 0 };
    };
    expect(box(mkPpt(group(0, 0), 1))).toEqual({ x: 100, y: 100, w: 100, flipH: false, rotate: 0 });
    expect(box(mkPpt(group(0x40, 0), 1))).toEqual({ x: 200, y: 100, w: 100, flipH: true, rotate: 0 });
    expect(box(mkPpt(group(0, 180), 1))).toEqual({ x: 200, y: 100, w: 100, flipH: false, rotate: 180 });
  });
});
