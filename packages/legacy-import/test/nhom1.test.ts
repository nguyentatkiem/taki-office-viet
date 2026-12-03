/**
 * Nhóm 1 (chuyển đổi tích hợp, không LibreOffice): DOC — phần/khổ giấy, đầu/chân trang, chú thích, nền ô, ảnh EMF/WMF;
 * PPT — slide cái, bảng, ảnh xem trước biểu đồ (EMF), xoay/lật, lề chữ, hình dựng sẵn, hình tự do.
 * Tệp mẫu hư cấu: fixtures/nhom1.doc (từ src/nhom1-doc.fodt), fixtures/nhom1.ppt.gz (từ src/nhom1-pptx.cjs).
 */
import { readFileSync } from "node:fs";
import path from "node:path";
import { deflateSync, gunzipSync } from "node:zlib";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { Cfb } from "../src/cfb";
import { readDoc } from "../src/doc";
import { blipImage } from "../src/docfmt";
import { convertLegacy } from "../src/index";
import { readPpt } from "../src/ppt";
import { writeCfb } from "./build";

const fx = (n: string) => new Uint8Array(readFileSync(path.join(__dirname, "fixtures", n)));
const pptBytes = () => new Uint8Array(gunzipSync(fx("nhom1.ppt.gz")));
const textOf = (blocks: { type: string; runs?: unknown[] }[] | undefined) =>
  (blocks ?? []).map((b) => (b.type === "p" ? (b.runs as { text?: string; field?: string }[]).map((r) => r.text ?? (r.field ? `{${r.field}}` : "")).join("") : "[bảng]")).join(" | ");

describe("DOC nhóm 1", () => {
  const r = readDoc(fx("nhom1.doc"));
  it("phần: khổ giấy, hướng, lề, trang đầu riêng", () => {
    expect(r.sections).toHaveLength(2);
    expect(r.sections[0].page).toMatchObject({ widthTw: 11906, heightTw: 16838, landscape: false, margin: { left: 1417, right: 1134 } });
    expect(r.sections[0].titlePage).toBe(true);
    expect(r.sections[1].page).toMatchObject({ widthTw: 16838, heightTw: 11906, landscape: true });
    expect(r.sections[1].start).toBe("nextPage");
  });
  it("đầu/chân trang: mặc định, trang đầu, trường số trang", () => {
    const [a, b] = r.sections;
    expect(textOf(a.headers.default)).toBe("Công ty TNHH Hư Cấu Sao Mai — Báo cáo nội bộ");
    expect(textOf(a.headers.first)).toBe("TRANG BÌA — Công ty TNHH Hư Cấu Sao Mai");
    expect(textOf(a.footers.default)).toBe("Trang {page}");
    expect(textOf(a.footers.first)).toBe("Lưu hành nội bộ");
    expect(textOf(b.headers.default)).toBe("Phụ lục ngang — Bảng số liệu hư cấu");
    expect(textOf(b.footers.default)).toBe("Phụ lục — trang {page}");
    expect(textOf(b.headers.first)).toBe(""); // phần 2 tự định nghĩa đầu trang 1 rỗng (không bật "trang đầu khác"); mạch không định nghĩa → undefined, OOXML tự kế thừa
  });
  it("chú thích cuối trang và cuối tài liệu: nội dung + dấu tham chiếu đúng chỗ", () => {
    expect([...r.footnotes.values()].map((p) => textOf(p))).toEqual(["Chú thích thứ nhất: số liệu lấy từ sổ sách hư cấu.", "Chú thích thứ hai."]);
    expect([...r.endnotes.values()].map((p) => textOf(p))).toEqual(["Chú thích cuối tài liệu: phương pháp tính hư cấu."]);
    const refs = r.blocks.flatMap((b) => (b.type === "p" ? b.runs.filter((x) => "noteRef" in x) : []));
    expect(refs).toEqual([{ noteRef: 1 }, { noteRef: 1, endnote: true }, { noteRef: 2 }]);
    expect(r.extraStories).toBe(false);
  });
  it("nền ô bảng, ảnh EMF/WMF, đề mục không đánh số, sang trang trước đoạn", () => {
    const t = r.blocks.find((b) => b.type === "table");
    expect(t && "shades" in t ? t.shades : undefined).toEqual([["FDE68A", "FDE68A", "FDE68A"], [undefined, "BFDBFE", undefined]]);
    const imgs = r.blocks.flatMap((b) => (b.type === "p" ? b.runs.filter((x) => "image" in x) : [])) as { ext: string; image: Uint8Array }[];
    expect(imgs.map((i) => i.ext)).toEqual(["emf", "wmf"]);
    expect(Buffer.from(imgs[0].image.subarray(40, 44)).toString("latin1")).toBe(" EMF");
    expect(Buffer.from(imgs[1].image.subarray(0, 4)).readUInt32LE(0)).toBe(0x9ac6cdd7);
    expect(r.objects).toBe(0);
    const h = r.blocks[0];
    expect(h.type === "p" && h.heading && !h.list).toBe(true);
    expect(r.blocks.some((b) => b.type === "p" && b.pageBreakBefore)).toBe(true);
  });
  it("DOCX: hai sectPr, đầu/chân trang, footnotes + endnotes, w:shd, phần ảnh EMF/WMF hợp lệ", async () => {
    const out = await convertLegacy(fx("nhom1.doc"), "nhom1.doc");
    expect(out.notes).toEqual([]);
    const z = await JSZip.loadAsync(out.bytes);
    const doc = await z.file("word/document.xml")!.async("string");
    expect(doc.match(/<w:sectPr>/g)).toHaveLength(2);
    expect(doc).toMatch(/<w:titlePg\/>/);
    expect(doc).toMatch(/w:orient="landscape"/);
    expect(doc).toMatch(/<w:footnoteReference w:id="1"\/>/);
    expect(doc).toMatch(/<w:endnoteReference w:id="1"\/>/);
    expect(doc).not.toMatch(/w:id="100001"/);
    expect(doc).toMatch(/<w:shd [^>]*w:fill="FDE68A"/);
    expect(await z.file("word/endnotes.xml")!.async("string")).toMatch(/<w:endnote w:id="1">[\s\S]*phương pháp tính hư cấu/);
    expect(await z.file("word/footnotes.xml")!.async("string")).not.toMatch(/phương pháp tính/);
    const footers = await Promise.all(Object.keys(z.files).filter((n) => /word\/footer\d+\.xml$/.test(n)).map((n) => z.file(n)!.async("string")));
    expect(footers.some((f) => /PAGE/.test(f))).toBe(true);
    const media = Object.keys(z.files).filter((n) => n.startsWith("word/media/") && !z.files[n].dir);
    expect(media.map((n) => n.split(".").pop()).sort()).toEqual(["emf", "wmf"]);
    const rels = await z.file("word/_rels/document.xml.rels")!.async("string");
    for (const m of media) expect(rels).toContain(m.slice("word/".length));
    const ct = await z.file("[Content_Types].xml")!.async("string");
    expect(ct).toMatch(/Extension="emf" ContentType="image\/x-emf"/);
    expect(ct).toMatch(/Extension="wmf" ContentType="image\/x-wmf"/);
    expect(ct).toMatch(/\/word\/endnotes\.xml/);
  });
});

describe("PPT nhóm 1", () => {
  const r = readPpt(pptBytes(), new Cfb(pptBytes()), { pictures: true });
  it("slide cái: hình trang trí (không chỗ dành sẵn) + nền; slide trỏ tới", () => {
    expect(r.masters).toHaveLength(1);
    const m = r.masters![0];
    expect(m.background).toBe("F8FAFC");
    expect(m.shapes.map((s) => s.kind)).toEqual(["shape", "text"]);
    expect(m.shapes[1].paragraphs?.[0].runs.map((x) => x.text).join("")).toBe("Công ty Hư Cấu Sao Mai");
    expect(r.slides.map((s) => s.master)).toEqual([0, 0, 0]);
  });
  it("xoay, lật, lề chữ, đường thẳng", () => {
    const sh = r.slides[0].shapes!;
    expect(sh.find((s) => s.rotate === 30)).toBeTruthy();
    expect(sh.find((s) => s.flipV)).toBeTruthy();
    const box90 = sh.find((s) => s.rotate === 90)!;
    expect([box90.w, box90.h].map((v) => Math.round(v * 10) / 10)).toEqual([2.4, 0.8]); // khung lưu đã xoay → đổi rộng/cao
    expect(sh.find((s) => s.paragraphs?.[0]?.runs[0]?.text === "Lề chữ rộng")?.margin?.map(Math.round)).toEqual([36, 6, 6, 24]);
    expect(sh.find((s) => s.geom === "line")?.line).toBe("DC2626");
  });
  it("bảng (nhóm có tableProperties) → ô, gộp cột, tô màu", () => {
    const t = r.slides[1].shapes!.find((s) => s.kind === "table")!;
    expect(t.table!.colW.map((x) => Math.round(x * 10) / 10)).toEqual([3, 1.5, 1.5]);
    const cell = (ri: number, ci: number) => t.table!.rows[ri][ci];
    expect(cell(0, 0).fill).toBe("1E3A8A");
    expect(cell(2, 0)).toMatchObject({ colspan: 2, fill: "FEF3C7" });
    expect(t.table!.rows[2]).toHaveLength(2);
    expect(r.slides[1].shapes!.filter((s) => s.geom === "line")).toHaveLength(0);
  });
  it("biểu đồ OLE → ảnh xem trước EMF", () => {
    expect(r.slides[2].shapes!.find((s) => s.kind === "image")?.image?.ext).toBe("emf");
    expect(r.skippedImages ?? 0).toBe(0);
  });
  it("PPTX: slide cái/bố cục có hình trang trí, a:tbl gộp ô, ảnh EMF, xoay/lật", async () => {
    const out = await convertLegacy(pptBytes(), "nhom1.ppt");
    const z = await JSZip.loadAsync(out.bytes);
    const layouts = await Promise.all(Object.keys(z.files).filter((n) => /ppt\/slideLayouts\/slideLayout\d+\.xml$/.test(n)).map((n) => z.file(n)!.async("string")));
    expect(layouts.some((x) => x.includes("Công ty Hư Cấu Sao Mai") && x.includes("1E3A8A"))).toBe(true);
    const s1 = await z.file("ppt/slides/slide1.xml")!.async("string");
    expect(s1).toMatch(/rot="1800000"/);
    expect(s1).toMatch(/flipV="1"/);
    expect(s1).toMatch(/lIns="457200"/);
    const s2 = await z.file("ppt/slides/slide2.xml")!.async("string");
    expect(s2).toMatch(/<a:tbl>/);
    expect(s2).toMatch(/gridSpan="2"/);
    const media = Object.keys(z.files).filter((n) => n.startsWith("ppt/media/") && !z.files[n].dir);
    expect(media.some((n) => n.endsWith(".emf"))).toBe(true);
    const rels = await z.file("ppt/slides/_rels/slide3.xml.rels")!.async("string");
    expect(rels).toMatch(/\.emf"/);
  });
});

// ---------------- PPT dựng tay: loại hình MSOSPT, hình tự do, xoay 90°, bảng ----------------
const u16 = (...v: number[]) => Buffer.concat(v.map((n) => { const b = Buffer.alloc(2); b.writeUInt16LE(n & 0xffff); return b; }));
const u32 = (...v: number[]) => Buffer.concat(v.map((n) => { const b = Buffer.alloc(4); b.writeUInt32LE(n >>> 0); return b; }));
const i16 = (...v: number[]) => Buffer.concat(v.map((n) => { const b = Buffer.alloc(2); b.writeInt16LE(n); return b; }));
const rh = (vi: number, type: number, body: Buffer) => Buffer.concat([u16(vi), u16(type), u32(body.length), body]);
/** FOPT: [id, giá trị] hoặc [id, dữ liệu phức]. */
const fopt = (props: [number, number | Buffer][]) => {
  const fixed = props.map(([id, v]) => (Buffer.isBuffer(v) ? Buffer.concat([u16(id | 0x8000), u32(v.length)]) : Buffer.concat([u16(id), u32(v)])));
  const cx = props.flatMap(([, v]) => (Buffer.isBuffer(v) ? [v] : []));
  return rh((props.length << 4) | 3, 0xf00b, Buffer.concat([...fixed, ...cx]));
};
const sp = (type: number, flags: number, anchor: number[], props: [number, number | Buffer][], child = false) =>
  rh(0xf, 0xf004, Buffer.concat([rh((type << 4) | 2, 0xf00a, u32(1024, flags)), fopt(props), child ? rh(0, 0xf00f, u32(...anchor)) : rh(0, 0xf010, i16(...anchor))]));
function mkShapesPpt(): Uint8Array {
  const FILL = [0x181, 0x0000ff] as [number, number]; // đỏ
  const FILLED = [0x1bf, 0x100010] as [number, number];
  const tri = Buffer.concat([u16(3, 3, 8), u32(0, 100, 50, 0, 100, 100)]); // đỉnh int32
  const seg = Buffer.concat([u16(4, 4, 2), u16(0x4000, 0x0002, 0x6001, 0x8000)]); // moveTo, lineTo×2, close
  const grpRec = rh(0xf, 0xf004, rh(2, 0xf00a, u32(1023, 0x0005)));
  const cellGroup = rh(
    0xf,
    0xf003,
    Buffer.concat([
      rh(0xf, 0xf004, Buffer.concat([rh(2, 0xf00a, u32(1030, 0x0201)), rh(0, 0xf009, u32(0, 0, 200, 100)), rh(0, 0xf010, i16(1000, 100, 1300, 1150)), rh((1 << 4) | 3, 0xf122, Buffer.concat([u16(0x39f), u32(1)]))])),
      ...[[0, 0, 100, 50], [100, 0, 200, 50], [0, 50, 200, 100]].map((a, k) => sp(1, 0x0a02, a, [FILLED, [0x181, k === 2 ? 0x00ff00 : 0xff0000]], true)),
    ]),
  );
  const spgr = rh(
    0xf,
    0xf003,
    Buffer.concat([
      grpRec,
      sp(4, 0x0a00, [100, 100, 300, 300], [FILLED, FILL]), // hình thoi
      sp(13, 0x0a40, [100, 400, 700, 300], [FILLED, FILL]), // mũi tên phải, lật ngang
      sp(1, 0x0a00, [300, 400, 800, 400], [FILLED, FILL, [0x0004, 90 << 16]]), // xoay 90°: khung lưu 400×100 (t,l,r,b)
      sp(0, 0x0a00, [100, 700, 900, 300], [FILLED, FILL, [0x142, 100], [0x143, 100], [0x145, tri], [0x146, seg]]), // hình tự do tam giác
      cellGroup,
    ]),
  );
  const dg = rh(0xf, 0xf002, Buffer.concat([rh(1 << 4, 0xf008, u32(8, 1031)), spgr]));
  const slide = rh(0xf, 0x3ee, Buffer.concat([rh(2, 0x3ef, Buffer.alloc(24)), rh(0xf, 0x040c, dg)]));
  const slwt = rh(0xf, 0xff0, rh(0, 0x3f3, u32(2, 0, 0, 256, 0)));
  const docC = rh(0xf, 0x3e8, Buffer.concat([rh(1, 0x3e9, Buffer.concat([u32(5760, 4320), Buffer.alloc(32)])), slwt]));
  const pdOff = docC.length + slide.length;
  const pd = rh(0, 0x1772, u32((2 << 20) | 1, 0, docC.length));
  const ueOff = pdOff + pd.length;
  const stream = Buffer.concat([docC, slide, pd, rh(0, 0xff5, u32(0, 0, 0, pdOff, 1, 3, 0))]);
  const cu = rh(0, 0xff6, Buffer.concat([u32(20, 0xe391c05f, ueOff), Buffer.alloc(8)]));
  return writeCfb([
    { name: "PowerPoint Document", data: new Uint8Array(stream) },
    { name: "Current User", data: new Uint8Array(cu) },
  ]);
}

describe("PPT dựng tay", () => {
  it("MSOSPT → prstGeom, lật, xoay 90° đổi khung, hình tự do → custGeom, bảng từ nhóm", async () => {
    const b = mkShapesPpt();
    const r = readPpt(b, new Cfb(b));
    const sh = r.slides[0].shapes!;
    expect(sh.find((s) => s.geom === "diamond")).toBeTruthy();
    expect(sh.find((s) => s.geom === "rightArrow")?.flipH).toBe(true);
    const rot = sh.find((s) => s.rotate === 90)!;
    expect([rot.x, rot.y, rot.w, rot.h].map((v) => Math.round(v * 576))).toEqual([550, 150, 100, 400]);
    const ff = sh.find((s) => s.geom === "custGeom")!;
    expect(ff.path?.map((p) => (p.close ? "Z" : `${p.move ? "M" : "L"}${p.x},${p.y}`))).toEqual(["M0,1", "L0.5,0", "L1,1", "Z"]);
    const t = sh.find((s) => s.kind === "table")!;
    expect(t.table!.rows.map((row) => row.length)).toEqual([2, 1]);
    expect(t.table!.rows[1][0]).toMatchObject({ colspan: 2, fill: "00FF00" });
    const out = await convertLegacy(b, "hinh.ppt");
    const z = await JSZip.loadAsync(out.bytes);
    const xml = await z.file("ppt/slides/slide1.xml")!.async("string");
    expect(xml).toMatch(/prst="diamond"/);
    expect(xml).toMatch(/prst="rightArrow"/);
    expect(xml).toMatch(/<a:custGeom>[\s\S]*<a:close \/>/);
    expect(xml).toMatch(/<a:tbl>/);
  });
});

describe("BLIP siêu tệp", () => {
  const blip = (type: number, inst: number, header: Buffer, data: Buffer) => {
    const body = Buffer.concat([Buffer.alloc(16), header, data]);
    return new Uint8Array(Buffer.concat([u16(inst << 4), u16(type), u32(body.length), body]));
  };
  const mfHeader = (cbSize: number, cbSave: number, compression: number, rect = [0, 0, 1000, 500]) =>
    Buffer.concat([u32(cbSize), u32(...rect), u32(914400, 457200), u32(cbSave), Buffer.from([compression, 0xfe])]);
  const emf = Buffer.concat([u32(1, 108), Buffer.alloc(32), u32(0x464d4520), Buffer.alloc(64)]);
  it("EMF nén DEFLATE → giải nén đúng; không nén cũng được", () => {
    const z = deflateSync(emf);
    expect(blipImage(blip(0xf01a, 0x3d4, mfHeader(emf.length, z.length, 0), z), 0, 1e9, 1e9)).toMatchObject({ ext: "emf" });
    expect(blipImage(blip(0xf01a, 0x3d4, mfHeader(emf.length, emf.length, 0xfe), emf), 0, 1e9, 1e9)?.data.length).toBe(emf.length);
  });
  it("WMF không có tiêu đề placeable → thêm tiêu đề 22 byte, tổng kiểm đúng", () => {
    const wmf = Buffer.concat([u16(1, 9, 0x300), u32(100), u16(0), u32(10), u16(0), Buffer.alloc(6)]);
    const img = blipImage(blip(0xf01b, 0x216, mfHeader(wmf.length, wmf.length, 0xfe), wmf), 0, 1e9, 1e9)!;
    expect(img.ext).toBe("wmf");
    const d = Buffer.from(img.data);
    expect(d.readUInt32LE(0)).toBe(0x9ac6cdd7);
    let x = 0;
    for (let i = 0; i < 10; i++) x ^= d.readUInt16LE(i * 2);
    expect(d.readUInt16LE(20)).toBe(x);
  });
  it("bom giải nén / khai báo dối: vượt trần → null, không cấp phát lớn", () => {
    const bomb = deflateSync(Buffer.alloc(50 * 1024 * 1024));
    expect(blipImage(blip(0xf01a, 0x3d4, mfHeader(1000, bomb.length, 0), bomb), 0, 1e9, 1e6)).toBeNull();
    expect(blipImage(blip(0xf01a, 0x3d4, mfHeader(500 * 1024 * 1024, bomb.length, 0), bomb), 0, 1e9, 1e6)).toBeNull();
    expect(blipImage(blip(0xf01a, 0x3d4, mfHeader(emf.length, 10, 0), Buffer.from("rác rác rác")), 0, 1e9, 1e9)).toBeNull();
  });
});
