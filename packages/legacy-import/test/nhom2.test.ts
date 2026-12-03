/**
 * Nhóm 2 (DOC/PPT): ảnh trong chú thích, hình nổi (ảnh neo, hộp chữ, hình khối), nhận xét, hình tùy biến theo công thức,
 * chỗ dành sẵn ngày/số trang/chân trang của slide cái. Kèm ngân sách (số hình, số nhận xét, độ sâu nhóm, bước tính công thức).
 * Tệp mẫu hư cấu (LibreOffice tạo): fixtures/nhom2-doc.doc (src/nhom2-doc.fodt), fixtures/nhom2-ppt.ppt.gz (src/nhom2-ppt.fodp),
 * fixtures/nhom2-hinh.ppt.gz (src/nhom2-hinh-pptx.cjs).
 */
import { readFileSync } from "node:fs";
import path from "node:path";
import { gunzipSync } from "node:zlib";
import { XMLValidator } from "fast-xml-parser";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { ART_LIMITS, groupLeaves, readArtShapes, type ArtShape } from "../src/docdraw";
import { shapeRunXml } from "../src/docxpost";
import { convertLegacy } from "../src/index";
import type { FloatAnchor, Para, TextDoc } from "../src/model";
import { writeDocx, writePptx } from "../src/ooxml";
import { readPpt } from "../src/ppt";
import { customPath, GUIDE_LIMITS, msoArrayLength, selfIntersects } from "../src/pptgeom";

const fx = (n: string) => {
  const b = new Uint8Array(readFileSync(path.join(__dirname, "fixtures", n)));
  return n.endsWith(".gz") ? new Uint8Array(gunzipSync(b)) : b;
};

async function parts(bytes: Uint8Array): Promise<Map<string, string>> {
  const z = await JSZip.loadAsync(bytes);
  const out = new Map<string, string>();
  for (const n of Object.keys(z.files)) if (/\.(xml|rels)$/.test(n)) out.set(n, await z.file(n)!.async("string"));
  return out;
}

/** Mọi r:embed / r:id / r:link có quan hệ, và đích quan hệ nội bộ tồn tại trong gói. */
async function danglingRels(bytes: Uint8Array): Promise<string[]> {
  const z = await JSZip.loadAsync(bytes);
  const bad: string[] = [];
  for (const name of Object.keys(z.files)) {
    if (!name.endsWith(".xml")) continue;
    const xml = await z.file(name)!.async("string");
    const ids = [...xml.matchAll(/\br:(?:embed|id|link)="([^"]*)"/g)].map((m) => m[1]);
    if (!ids.length) continue;
    const dir = path.posix.dirname(name);
    const rels = (await z.file(`${dir}/_rels/${path.posix.basename(name)}.rels`)?.async("string")) ?? "";
    const map = new Map([...rels.matchAll(/<Relationship\b[^>]*>/g)].map((m) => [m[0].match(/Id="([^"]*)"/)?.[1], m[0]]));
    for (const id of ids) {
      const rel = map.get(id);
      if (!rel) bad.push(`${name}: ${id}`);
      else if (!/TargetMode="External"/.test(rel)) {
        const target = path.posix.normalize(`${dir}/${rel.match(/Target="([^"]*)"/)![1]}`);
        if (!z.files[target]) bad.push(`${name}: ${id} → ${target}`);
      }
    }
  }
  return bad;
}

const PNG = new Uint8Array(Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFBQIAX8jx0gAAAABJRU5ErkJggg==", "base64"));
const anchor = (o: Partial<FloatAnchor> = {}): FloatAnchor => ({ xTw: 1440, yTw: 720, wTw: 2880, hTw: 1440, relH: "column", relV: "paragraph", wrap: "square", ...o });

describe("DOC: ảnh trong chú thích", () => {
  it("nhom1-rasoat: ảnh ở footnotes/endnotes có quan hệ riêng (footnotes.xml.rels / endnotes.xml.rels) trỏ tới tệp media có thật", async () => {
    const out = await convertLegacy(fx("nhom1-rasoat.doc"), "nhom1-rasoat.doc");
    expect(await danglingRels(out.bytes)).toEqual([]);
    const p = await parts(out.bytes);
    for (const part of ["footnotes", "endnotes"]) {
      const xml = p.get(`word/${part}.xml`)!;
      const embeds = [...xml.matchAll(/r:embed="([^"]*)"/g)].map((m) => m[1]);
      expect(embeds.length, part).toBeGreaterThan(0);
      const rels = p.get(`word/_rels/${part}.xml.rels`)!;
      for (const id of embeds) expect(rels).toMatch(new RegExp(`Id="${id}"[^>]*Target="media/`));
    }
    expect(p.get("[Content_Types].xml")).toMatch(/Extension="png"/);
  });

  it("ảnh chú thích dựng tay + chú thích cuối dời chỗ: không r:embed treo, docPr id không trùng", async () => {
    const img = { image: PNG, ext: "png" as const, widthPx: 4, heightPx: 4 };
    const doc: TextDoc = {
      blocks: [],
      sections: [{ blocks: [{ type: "p", runs: [{ text: "a" }, img, { noteRef: 1 }, { noteRef: 2, endnote: true }] }] }],
      footnotes: new Map([[1, [{ type: "p", runs: [{ text: "fn" }, img, img] }]]]),
      endnotes: new Map([[2, [{ type: "p", runs: [{ text: "en" }, img] }]]]),
    };
    const bytes = await writeDocx(doc);
    expect(await danglingRels(bytes)).toEqual([]);
    const p = await parts(bytes);
    const ids = [...p].flatMap(([, x]) => [...x.matchAll(/<wp:docPr id="(\d+)"/g)].map((m) => m[1]));
    expect(ids.length).toBe(4);
    expect(new Set(ids).size).toBe(ids.length);
  });
});

describe("DOC: hình nổi", () => {
  it("nhom2-doc: ảnh neo (wp:anchor, bao vuông), hộp chữ wps:wsp + VML dự phòng, hình chữ nhật/elip/đường có màu", async () => {
    const out = await convertLegacy(fx("nhom2-doc.doc"), "nhom2-doc.doc");
    expect(await danglingRels(out.bytes)).toEqual([]);
    const p = await parts(out.bytes);
    for (const [n, x] of p) expect(XMLValidator.validate(x), n).toBe(true);
    const d = p.get("word/document.xml")!;
    expect(d).not.toMatch(/TAKI[0-9a-f]{16}X/);
    // Ảnh nổi: neo + bao vuông.
    expect(d).toMatch(/<wp:anchor\b[\s\S]*?<wp:wrapSquare\b[\s\S]*?<pic:pic\b/);
    // Hộp chữ: chữ trong w:txbxContent (Choice và Fallback), định dạng giữ.
    const choice = d.match(/<mc:Choice Requires="wps">[\s\S]*?<\/mc:Choice>/g) ?? [];
    expect(choice.length).toBe(5);
    expect((d.match(/<mc:Fallback>/g) ?? []).length).toBe(5);
    const box = choice.find((c) => c.includes("Hộp chữ dòng một"))!;
    expect(box).toMatch(/<wps:txbx><w:txbxContent>/);
    expect(box).toMatch(/Dòng hai trong hộp/);
    expect(box).toMatch(/FFFF99/); // nền vàng
    expect(box).toMatch(/0000FF/); // viền xanh
    expect(d).toMatch(/<mc:Fallback>[\s\S]*?<v:(rect|roundrect)\b[\s\S]*?<v:textbox\b[\s\S]*?Hộp chữ dòng một/);
    // Hình khối.
    const prst = [...d.matchAll(/prst="(\w+)"/g)].map((m) => m[1]);
    expect(prst).toEqual(expect.arrayContaining(["rect", "ellipse", "line"]));
    expect(d).toMatch(/prst="ellipse"[\s\S]*?3366FF/);
    expect(d).toMatch(/prst="line"[\s\S]*?<a:ln\b[^>]*>[\s\S]*?FF0000/);
    // Văn bản thân không mất (chữ hộp không lọt ra ngoài).
    const outside = d.replace(/<mc:AlternateContent>[\s\S]*?<\/mc:AlternateContent>/g, "");
    expect(outside).not.toMatch(/Hộp chữ dòng một/);
    expect(outside).toMatch(/Đoạn có hộp chữ/);
  });

  it("dựng tay: hình xoay/lật, căn trang, đằng sau chữ; hình trong đầu trang bị bỏ (chỉ thân), giới hạn 2000 hình", async () => {
    const shape = (o: object = {}) => ({ shape: { geom: "rect", fill: "FF0000", line: "000000", anchor: anchor(), ...o } });
    const many = Array.from({ length: 2100 }, () => shape());
    const doc: TextDoc = {
      blocks: [],
      sections: [
        {
          blocks: [
            { type: "p", runs: [{ text: "x" }, shape({ rotate: 30, flipH: true, anchor: anchor({ relH: "page", alignH: "center", wrap: "none", behind: true }) })] },
            { type: "p", runs: [{ text: "y" }, shape({ geom: "ellipse", text: [{ type: "p", runs: [{ text: "Trong hình" }] }] as Para[] })] },
            { type: "p", runs: many },
          ],
          headers: { default: [{ type: "p", runs: [{ text: "đầu" }, shape()] }] },
        },
      ],
    };
    const p = await parts(await writeDocx(doc));
    const d = p.get("word/document.xml")!;
    expect(d).toMatch(/<a:xfrm rot="1800000" flipH="1">/);
    expect(d).toMatch(/behindDoc="1"/);
    expect(d).toMatch(/<wp:positionH relativeFrom="page"><wp:align>center<\/wp:align>/);
    expect(d).toMatch(/<wp:wrapNone\/>/);
    expect(d).toMatch(/<w:txbxContent>[\s\S]*?Trong hình/);
    expect((d.match(/<wps:wsp>/g) ?? []).length).toBe(2000);
    const hdr = [...p].filter(([n]) => /word\/header\d*\.xml/.test(n)).map(([, x]) => x).join("");
    expect(hdr).not.toMatch(/wps:wsp|TAKI[0-9a-f]{16}X/);
  });

  it("chữ giống dấu đánh dấu trong văn bản không bị thay (nonce ngẫu nhiên)", async () => {
    const fake = "TAKI0011223344556677XD0";
    const doc: TextDoc = { blocks: [], sections: [{ blocks: [{ type: "p", runs: [{ text: fake }, { shape: { geom: "rect", fill: "00FF00", anchor: anchor() } }] }] }] };
    const d = (await parts(await writeDocx(doc))).get("word/document.xml")!;
    expect(d).toContain(fake);
    expect((d.match(/<wps:wsp>/g) ?? []).length).toBe(1);
  });

  it("Office Art: nhóm lồng sâu hơn giới hạn không đệ quy vô hạn", () => {
    // DggContainer rỗng + dgglbl 0 + DgContainer → SpgrContainer lồng 40 tầng, mỗi tầng một SpContainer.
    const rec = (ver: number, inst: number, type: number, body: Uint8Array) => {
      const h = new Uint8Array(8 + body.length);
      const dv = new DataView(h.buffer);
      dv.setUint16(0, ver | (inst << 4), true);
      dv.setUint16(2, type, true);
      dv.setUint32(4, body.length, true);
      h.set(body, 8);
      return h;
    };
    const cat = (...a: Uint8Array[]) => {
      const o = new Uint8Array(a.reduce((n, x) => n + x.length, 0));
      let k = 0;
      for (const x of a) (o.set(x, k), (k += x.length));
      return o;
    };
    const sp = (spid: number, group: boolean) => {
      const fsp = new Uint8Array(8);
      new DataView(fsp.buffer).setUint32(0, spid, true);
      new DataView(fsp.buffer).setUint32(4, group ? 0x1 : 0, true);
      const anc = new Uint8Array(16);
      new DataView(anc.buffer).setInt32(8, 100, true);
      new DataView(anc.buffer).setInt32(12, 100, true);
      return rec(15, 0, 0xf004, cat(rec(2, 1, 0xf00a, fsp), group ? rec(1, 0, 0xf009, anc) : new Uint8Array(0), rec(0, 0, 0xf00f, anc)));
    };
    let g = cat(sp(1024 + 99, true), sp(5000, false));
    for (let k = 0; k < 40; k++) g = rec(15, 0, 0xf003, cat(sp(1024 + k, true), g));
    const dg = rec(15, 0, 0xf002, g);
    const dgg = rec(15, 0, 0xf000, new Uint8Array(0));
    const table = cat(dgg, new Uint8Array([0]), dg);
    const t0 = Date.now();
    const shapes = readArtShapes(table, { fc: 0, lcb: table.length });
    expect(Date.now() - t0).toBeLessThan(1000);
    expect(shapes.size).toBeGreaterThan(0);
    expect(shapes.size).toBeLessThanOrEqual(ART_LIMITS.depth + 2);
    expect(shapes.has(5000)).toBe(false); // nằm dưới giới hạn độ sâu
  });
});

describe("DOC: hình nổi — rà soát", () => {
  it("nhom1.doc: ảnh “như ký tự” (\\x13 SHAPE \\x14 \\x08 \\x01 \\x15, mốc ký tự/dòng) vẫn nội dòng: 2 wp:inline, 0 wp:anchor", async () => {
    const out = await convertLegacy(fx("nhom1.doc"), "nhom1.doc");
    const d = (await parts(out.bytes)).get("word/document.xml")!;
    expect((d.match(/<wp:anchor /g) ?? []).length).toBe(0);
    expect((d.match(/<wp:inline /g) ?? []).length).toBe(2);
  });

  it("mốc ký tự/dòng → relativeFrom character/line (ảnh nổi và hình vẽ, cả VML)", async () => {
    const a = anchor({ relH: "character", relV: "line" });
    const doc: TextDoc = { blocks: [], sections: [{ blocks: [{ type: "p", runs: [{ text: "x" }, { image: PNG, ext: "png", widthPx: 4, heightPx: 4, anchor: a, rotate: 90, flipH: true }, { shape: { geom: "rect", fill: "00FF00", anchor: a } }] }] }] };
    const d = (await parts(await writeDocx(doc))).get("word/document.xml")!;
    expect((d.match(/<wp:positionH relativeFrom="character">/g) ?? []).length).toBe(2);
    expect((d.match(/<wp:positionV relativeFrom="line">/g) ?? []).length).toBe(2);
    expect(d).toMatch(/mso-position-horizontal-relative:char;mso-position-vertical-relative:line/);
    // Ảnh nổi xoay/lật.
    expect(d).toMatch(/<a:xfrm flipV="false" flipH="true" rot="5400000">/);
  });

  it("nhóm căn giữa: hình con dùng mốc của nhóm nhưng độ lệch riêng (không chồng vào một chỗ)", () => {
    const leaf = (spid: number): ArtShape => ({ spid, type: 1, flipH: false, flipV: false, inset: [], posH: 3, posRelH: 0 });
    const top: ArtShape = { ...leaf(1), type: 0, posH: 2, posRelH: 1, posV: 2, posRelV: 1, group: { coord: { l: 0, t: 0, r: 100, b: 100 }, children: [{ shape: leaf(2), anchor: { l: 0, t: 0, r: 50, b: 50 } }, { shape: leaf(3), anchor: { l: 50, t: 50, r: 100, b: 100 } }] } };
    const out = groupLeaves(top, { l: 1000, t: 2000, r: 3000, b: 4000 }, 100, { left: 100 });
    expect(out.map((o) => o.rect)).toEqual([{ l: 1000, t: 2000, r: 2000, b: 3000 }, { l: 2000, t: 3000, r: 3000, b: 4000 }]);
    for (const o of out) {
      expect(o.pos.posH).toBe(0); // không căn
      expect(o.pos.posV).toBe(0);
      expect(o.pos.posRelH).toBe(1); // mốc của nhóm (trang)
    }
    // Hình đơn: thuộc tính của chính nó.
    expect(groupLeaves(leaf(9), { l: 0, t: 0, r: 1, b: 1 }, 10, { left: 10 })[0].pos.posH).toBe(3);
  });

  it("nhóm lồng rỗng dùng chung: ngân sách lượt duyệt cả tệp chặn khuếch đại CPU", () => {
    let g: ArtShape = { spid: 1, type: 0, flipH: false, flipV: false, inset: [] };
    for (let k = 0; k < 15; k++) {
      const kids = Array.from({ length: 30 }, () => ({ shape: g, anchor: { l: 0, t: 0, r: 1, b: 1 } }));
      g = { spid: 100 + k, type: 0, flipH: false, flipV: false, inset: [], group: { coord: { l: 0, t: 0, r: 1, b: 1 }, children: k === 14 ? kids : kids.map((c) => ({ ...c, shape: { ...c.shape, group: { coord: c.shape.group?.coord ?? { l: 0, t: 0, r: 1, b: 1 }, children: c.shape.group?.children ?? [] } } })) } };
    }
    const visits = { left: 5000 };
    const t0 = Date.now();
    for (let n = 0; n < 1000; n++) groupLeaves(g, { l: 0, t: 0, r: 1, b: 1 }, 2000, visits);
    expect(Date.now() - t0).toBeLessThan(1000);
    expect(visits.left).toBeLessThan(0);
  });

  it("dấu chú thích trong hộp chữ bị bỏ (Choice + Fallback), dấu ở thân giữ", async () => {
    const doc = { blocks: [], sections: [{ blocks: [{ type: "p", runs: [{ text: "a" }, { noteRef: 1 }, { shape: { geom: "rect", text: [{ type: "p", runs: [{ text: "hộp" }, { noteRef: 1 }] }], anchor: anchor() } }] }] }], footnotes: new Map([[1, [{ type: "p", runs: [{ text: "fn" }] }]]]) } as TextDoc;
    const d = (await parts(await writeDocx(doc))).get("word/document.xml")!;
    const boxes = d.match(/<w:txbxContent>[\s\S]*?<\/w:txbxContent>/g) ?? [];
    expect(boxes.length).toBe(2);
    for (const b of boxes) expect(b).not.toMatch(/footnoteReference/);
    expect((d.match(/<w:footnoteReference /g) ?? []).length).toBe(1);
  });

  it("shapeRunXml kẹp tọa độ/khung: posOffset trong int32, extent trong ST_PositiveCoordinate", () => {
    const xml = shapeRunXml({ geom: "rect", anchor: { xTw: 1e12, yTw: -1e12, wTw: 1e12, hTw: -5, relH: "page", relV: "page", wrap: "none" } }, 0, null);
    for (const m of xml.matchAll(/<wp:posOffset>(-?\d+)</g)) expect(Math.abs(Number(m[1]))).toBeLessThanOrEqual(63360 * 635);
    const [, cx, cy] = xml.match(/<wp:extent cx="(\d+)" cy="(\d+)"/)!;
    expect(Number(cx)).toBeLessThanOrEqual(27273042316900);
    expect(Number(cx)).toBe(63360 * 635);
    expect(Number(cy)).toBeGreaterThanOrEqual(1);
    expect(xml).not.toMatch(/e\+|NaN|Infinity/);
  });
});

describe("DOC: nhận xét", () => {
  it("nhom2-doc: comments.xml có 2 nhận xét, tác giả, chữ viết tắt; phạm vi + tham chiếu trong thân", async () => {
    const out = await convertLegacy(fx("nhom2-doc.doc"), "nhom2-doc.doc");
    const p = await parts(out.bytes);
    const c = p.get("word/comments.xml")!;
    const comments = c.match(/<w:comment\b[^>]*>/g) ?? [];
    expect(comments.length).toBe(2);
    expect(c).toMatch(/w:author="Nguyễn Hư Cấu"/);
    expect(c).toMatch(/w:author="Trần Mẫu"/);
    // LibreOffice ghi ATRD với chữ viết tắt rỗng → không có w:initials (chữ viết tắt kiểm ở bài dựng tay).
    expect(c).not.toMatch(/w:date="1970/);
    expect(c).toMatch(/Nhận xét một có phạm vi/);
    expect(c).toMatch(/Nhận xét hai/);
    const d = p.get("word/document.xml")!;
    expect((d.match(/<w:commentRangeStart\b/g) ?? []).length).toBe(1);
    expect((d.match(/<w:commentRangeEnd\b/g) ?? []).length).toBe(1);
    expect((d.match(/<w:commentReference\b/g) ?? []).length).toBe(2);
    const s = d.indexOf("<w:commentRangeStart");
    const e = d.indexOf("<w:commentRangeEnd");
    expect(s).toBeGreaterThan(0);
    expect(e).toBeGreaterThan(s);
    expect(p.get("word/_rels/document.xml.rels")).toMatch(/comments\.xml/);
  });

  it("dựng tay: nhận xét thiếu tham chiếu / tham chiếu đôi / kết thúc trước bắt đầu bị bỏ, không phạm vi treo", async () => {
    const para = (t: string): Para[] => [{ type: "p", runs: [{ text: t }] }];
    const doc: TextDoc = {
      blocks: [],
      sections: [
        {
          blocks: [
            { type: "p", runs: [{ comment: 0, mark: "start" }, { text: "a" }, { comment: 0, mark: "end" }, { comment: 0, mark: "ref" }] },
            { type: "p", runs: [{ comment: 1, mark: "ref" }, { comment: 1, mark: "ref" }] },
            { type: "p", runs: [{ comment: 2, mark: "end" }, { text: "b" }, { comment: 2, mark: "start" }, { comment: 2, mark: "ref" }] },
            { type: "p", runs: [{ comment: 3, mark: "start" }, { text: "c" }] },
          ],
        },
      ],
      comments: new Map([
        [0, { author: "A", initials: "A", paras: para("không") }],
        [1, { author: "B", paras: para("một") }],
        [2, { author: "C", paras: para("hai") }],
        [3, { author: "D", paras: para("ba") }],
      ]),
    };
    const p = await parts(await writeDocx(doc));
    const d = p.get("word/document.xml")!;
    const c = p.get("word/comments.xml")!;
    expect(c).toMatch(/w:initials="A"/);
    const ids = [...c.matchAll(/<w:comment\b[^>]*w:id="(\d+)"/g)].map((m) => m[1]);
    const refs = [...d.matchAll(/<w:commentReference w:id="(\d+)"/g)].map((m) => m[1]);
    expect(new Set(refs)).toEqual(new Set(ids));
    const starts = [...d.matchAll(/<w:commentRangeStart w:id="(\d+)"/g)].map((m) => m[1]);
    const ends = [...d.matchAll(/<w:commentRangeEnd w:id="(\d+)"/g)].map((m) => m[1]);
    expect(starts).toEqual(ends);
    for (const s of starts) expect(ids).toContain(s);
  });
});

/** IMsoArray: n, nAlloc, cb + dữ liệu. */
const arr = (size: number, items: number[][]) => {
  const b = new Uint8Array(6 + items.length * size);
  const dv = new DataView(b.buffer);
  dv.setUint16(0, items.length, true);
  dv.setUint16(2, items.length, true);
  dv.setUint16(4, size, true);
  items.forEach((it, i) => {
    const per = size / it.length;
    it.forEach((v, k) => (per === 2 ? dv.setUint16(6 + i * size + k * 2, v & 0xffff, true) : dv.setUint32(6 + i * size + k * 4, v >>> 0, true)));
  });
  return b;
};
/** Công thức MSOSG: [op, p1, p2, p3] với tham số dạng {g:n} (công thức n), {s:raw} (giá trị đặc biệt) hoặc số. */
type P = number | { g: number } | { s: number };
const guides = (gs: [number, P, P, P][]) =>
  arr(
    8,
    gs.map(([op, ...ps]) => {
      let flags = op;
      const raw = ps.map((p, k) => {
        if (typeof p === "number") return p & 0xffff;
        flags |= 0x2000 << k;
        return "g" in p ? 0x400 | p.g : p.s;
      });
      return [flags, ...raw];
    }),
  );
const SEG = { move: 0x4000, line: (n: number) => n, close: 0x6001, end: 0x8000 };
const G = (n: number) => 0x8000 + n;

describe("PPT: hình theo công thức (custGeom)", () => {
  it("tam giác cân: đỉnh = công thức (geoRight/2) → (0.5,0) (1,1) (0,1)", () => {
    const path = customPath(
      {
        vertices: arr(4, [[G(0), 0], [21600, 21600], [0, 21600]]),
        segments: arr(2, [[SEG.move], [SEG.line(2)], [SEG.close], [SEG.end]]),
        guides: guides([[1, { s: 0x142 }, 1, 2]]), // product(geoRight, 1, 2)
        adjust: [],
      },
      { left: 1000 },
    )!;
    const pts = path.filter((q) => !q.close).map((q) => [q.x, q.y]);
    expect(pts).toEqual([[0.5, 0], [1, 1], [0, 1]]);
    expect(path.at(-1)!.close).toBe(true);
  });

  it("thoi + mũi tên theo điều chỉnh (adjustValue): sum/product/mid/if", () => {
    // Thoi: (mid(0, right), 0) (right, mid) (mid, bottom) (0, mid).
    const diamond = customPath(
      {
        vertices: arr(4, [[G(0), 0], [21600, G(1)], [G(0), 21600], [0, G(1)]]),
        segments: arr(2, [[SEG.move], [SEG.line(3)], [SEG.close], [SEG.end]]),
        guides: guides([[2, 0, { s: 0x142 }, 0], [2, 0, { s: 0x143 }, 0]]),
        adjust: [],
      },
      { left: 1000 },
    )!;
    expect(diamond.filter((q) => !q.close).map((q) => [q.x, q.y])).toEqual([[0.5, 0], [1, 0.5], [0.5, 1], [0, 0.5]]);
    // Mũi tên phải: thân cao theo adjust 2, mũi bắt đầu ở x = adjust 1 (if(adj1 > 0, adj1, 10800)).
    const arrow = customPath(
      {
        vertices: arr(4, [[0, G(1)], [G(0), G(1)], [G(0), 0], [21600, 10800], [G(0), 21600], [G(0), G(2)], [0, G(2)]]),
        segments: arr(2, [[SEG.move], [SEG.line(6)], [SEG.close], [SEG.end]]),
        guides: guides([[6, { s: 0x147 }, { s: 0x147 }, 10800], [0, { s: 0x148 }, 0, 0], [0, 21600, 0, { s: 0x148 }]]),
        adjust: [16200, 5400],
      },
      { left: 1000 },
    )!;
    const a = arrow.filter((q) => !q.close).map((q) => [q.x, q.y]);
    expect(a).toEqual([[0, 0.25], [0.75, 0.25], [0.75, 0], [1, 0.5], [0.75, 1], [0.75, 0.75], [0, 0.75]]);
  });

  it("vòng lặp công thức, độ sâu đệ quy, ngân sách bước, tham số lạ → null (không treo)", () => {
    const base = { vertices: arr(4, [[G(0), 0], [21600, 21600]]), segments: arr(2, [[SEG.move], [SEG.line(1)], [SEG.end]]), adjust: [] };
    // Vòng lặp g0 → g1 → g0.
    expect(customPath({ ...base, guides: guides([[0, { g: 1 }, 0, 0], [0, { g: 0 }, 0, 0]]) }, { left: 1000 })).toBeNull();
    // Chuỗi dài hơn giới hạn độ sâu: g[i] = g[i+1] + 1.
    const n = GUIDE_LIMITS.depth + 10;
    const chain = Array.from({ length: n }, (_, i) => (i < n - 1 ? [0, { g: i + 1 }, 1, 0] : [0, 1, 0, 0]) as [number, P, P, P]);
    expect(customPath({ ...base, guides: guides(chain) }, { left: 100_000 })).toBeNull();
    // Chuỗi ngắn hợp lệ nhưng hết ngân sách bước: ngân sách dùng chung giảm về âm.
    const short = Array.from({ length: 20 }, (_, i) => (i < 19 ? [0, { g: i + 1 }, 1, 0] : [0, 1, 0, 0]) as [number, P, P, P]);
    const budget = { left: 5 };
    expect(customPath({ ...base, guides: guides(short) }, budget)).toBeNull();
    expect(budget.left).toBeLessThan(0);
    expect(customPath({ ...base, guides: guides(short) }, budget)).toBeNull(); // vẫn hết
    expect(customPath({ ...base, guides: guides(short) }, { left: 1000 })).not.toBeNull();
    // Tham số đặc biệt không hỗ trợ (0x1ff), phép toán lạ (op 0x50), chia 0 → product = 0 (không NaN).
    expect(customPath({ ...base, guides: guides([[0, { s: 0x1ff }, 0, 0]]) }, { left: 1000 })).toBeNull();
    expect(customPath({ ...base, guides: guides([[0x50, 0, 0, 0]]) }, { left: 1000 })).toBeNull();
    expect(customPath({ ...base, guides: guides([[1, 5, 5, 0]]) }, { left: 1000 })).not.toBeNull();
  });

  it("độ dài dữ liệu phức kiểu LibreOffice (thiếu 6 byte đầu mảng) được nhận ra; kiểu Office giữ nguyên", () => {
    const a = arr(4, [[1, 2], [3, 4]]); // 6 + 8 byte
    expect(msoArrayLength(a, 0, 8, a.length)).toBe(14);
    expect(msoArrayLength(a, 0, 14, a.length)).toBe(14);
    expect(msoArrayLength(a, 0, 8, 10)).toBe(8); // không đủ byte: giữ khai báo
  });

  it("nhom2-hinh + nhom1 (LibreOffice ghi hình OOXML thành 0xFFF): nhận dạng đủ 18 hình dựng sẵn theo dấu vân tay → prstGeom gốc, không đường viền méo", () => {
    const r = readPpt(fx("nhom2-hinh.ppt.gz"));
    const shapes = (r.slides[0].shapes ?? []).filter((s) => s.fill);
    // Thứ tự như src/nhom2-hinh-pptx.cjs.
    expect(shapes.map((s) => s.geom)).toEqual(["diamond", "star5", "rightArrow", "triangle", "chevron", "hexagon", "ellipse", "roundRect", "can", "donut", "heart", "moon", "leftRightArrow", "star8", "plus", "flowChartTerminator", "pie", "smileyFace"]);
    for (const s of shapes) expect(s.path, s.geom).toBeUndefined();
    // nhom1.ppt: mũi tên phải xoay (trước đây là chữ nhật, sau đó là mũi tên méo) → rightArrow.
    const n1 = readPpt(fx("nhom1.ppt.gz")).slides[0].shapes!.map((s) => s.geom);
    expect(n1.slice(0, 5)).toEqual([undefined, "rightArrow", "diamond", "star5", "triangle"].slice(0, 5).map((g, i) => (i === 0 ? n1[0] : g)));
    expect(n1.filter((g) => g === "custGeom")).toEqual([]);
  });

  it("hình LibreOffice không có trong bảng: đỉnh phụ thuộc hằng bão hòa 32767 hoặc đường viền tự cắt → null (vẽ chữ nhật)", () => {
    const LO = [0, 0, 0, 0] as [number, number, number, number];
    const seg = arr(2, [[SEG.move], [SEG.line(3)], [SEG.close], [SEG.end]]);
    // Hằng 32767 (bão hòa từ 100000/200000 — không biết giá trị thật).
    const sat = { vertices: arr(4, [[G(0), 0], [1000, 1000], [0, 1000], [0, 500]]), segments: seg, guides: guides([[1, 1000, { s: 0x147 }, 32767]]), adjust: [50000] };
    expect(customPath({ ...sat, geo: LO }, { left: 1000 })).toBeNull();
    expect(customPath(sat, { left: 1000 })).not.toBeNull(); // tệp Office (geo* thật): hằng 32767 là hằng thường
    // Hình nơ (tự cắt).
    const bow = { vertices: arr(4, [[0, 0], [1000, 1000], [1000, 0], [0, 1000]]), segments: seg, adjust: [] };
    expect(customPath({ ...bow, geo: LO }, { left: 1000 })).toBeNull();
    expect(customPath(bow, { left: 1000 })).not.toBeNull();
    expect(selfIntersects([{ x: 0, y: 0, move: true }, { x: 0.6, y: 0 }, { x: 1, y: 0.5 }, { x: 0.6, y: 1 }, { x: 0, y: 1 }, { x: 0.4, y: 0.5 }, { x: 0, y: 0, close: true }])).toBe(false); // chevron
    expect(selfIntersects([{ x: 0, y: 0, move: true }, { x: 1, y: 1 }, { x: 1, y: 0 }, { x: 0, y: 1 }, { x: 0, y: 0, close: true }])).toBe(true); // nơ
    // Đường cong: hai cung Bézier cắt nhau trong cùng đường con.
    expect(selfIntersects([{ x: 0, y: 0.5, move: true }, { x: 1, y: 0.5, c: [0.3, -1, 0.7, 2] }, { x: 0, y: 0.5, c: [0.75, -1.2, 0.35, 1.7] }])).toBe(true);
  });

  it("chuyển trọn nhom2-hinh: nhanh, không quan hệ treo", async () => {
    const t0 = Date.now();
    const out = await convertLegacy(fx("nhom2-hinh.ppt.gz"), "nhom2-hinh.ppt");
    expect(out.bytes.length).toBeGreaterThan(0);
    expect(Date.now() - t0).toBeLessThan(10_000);
    expect(await danglingRels(out.bytes)).toEqual([]);
  });
});

describe("PPT: ngày, số trang, chân trang của slide cái", () => {
  it("nhom2-ppt: mỗi slide có p:ph dt/ftr/sldNum theo khung slide cái; số trang là trường slidenum; bố cục có chỗ dành sẵn", async () => {
    const out = await convertLegacy(fx("nhom2-ppt.ppt.gz"), "nhom2-ppt.ppt");
    const p = await parts(out.bytes);
    for (const [n, x] of p) expect(XMLValidator.validate(x), n).toBe(true);
    const slides = [...p.keys()].filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n)).sort();
    expect(slides.length).toBe(2);
    slides.forEach((n, i) => {
      const x = p.get(n)!;
      expect(x).not.toMatch(/TAKI[0-9a-f]{16}F/);
      expect(x).toMatch(/<p:ph type="dt"/);
      expect(x).toMatch(/<p:ph type="ftr"/);
      expect(x).toMatch(/<p:ph type="sldNum"/);
      expect(x).toMatch(/Công ty Hư Cấu Sao Mai/);
      expect(x).toMatch(/03\/12\/2026/);
      expect(x).toMatch(new RegExp(`<a:fld id="\\{[0-9A-F-]+\\}" type="slidenum"><a:rPr\\b[\\s\\S]*?<a:t>${i + 1}</a:t></a:fld>`));
    });
    const layouts = [...p].filter(([n]) => /slideLayouts\/slideLayout\d+\.xml$/.test(n)).map(([, x]) => x).join("");
    for (const t of ["dt", "ftr", "sldNum"]) expect(layouts).toMatch(new RegExp(`<p:ph type="${t}"`));
    // Khung lấy từ slide cái: chân trang nằm ở phần dưới slide.
    const r = readPpt(fx("nhom2-ppt.ppt.gz"));
    const f = r.slides[0].footers!;
    expect(f.map((x) => x.footer).sort()).toEqual(["dt", "ftr", "sldNum"]);
    for (const x of f) expect(x.y).toBeGreaterThan(r.heightIn / 2);
  });

  it("định dạng ngày (formatId) → a:fld datetime{n+1}; số trang → slidenum", async () => {
    const box = (field: "slidenum" | "datetime", dateFormat?: number) => ({ kind: "text" as const, x: 1, y: 1, w: 2, h: 0.5, footer: (field === "slidenum" ? "sldNum" : "dt") as "sldNum" | "dt", paragraphs: [{ text: "", level: 0, bullet: false, runs: [{ text: "", field, ...(dateFormat !== undefined ? { dateFormat } : {}) }] }] });
    const bytes = await writePptx({ widthIn: 10, heightIn: 7.5, slides: [{ boxes: [box("datetime", 3), box("slidenum")] }, { boxes: [box("datetime", 99)] }] });
    const p = await parts(bytes);
    expect(p.get("ppt/slides/slide1.xml")).toMatch(/<a:fld id="\{[0-9A-F-]+\}" type="datetime4">/);
    expect(p.get("ppt/slides/slide1.xml")).toMatch(/type="slidenum"><a:rPr\b[\s\S]*?<a:t>1<\/a:t>/);
    expect(p.get("ppt/slides/slide2.xml")).toMatch(/type="datetime13"/); // kẹp
  });

  it("chữ chân trang giả dấu đánh dấu không thành trường", async () => {
    const r = readPpt(fx("nhom2-ppt.ppt.gz"));
    const ftr = r.slides[0].footers!.find((x) => x.footer === "ftr")!;
    expect(ftr.paragraphs![0].runs[0].field).toBeUndefined();
    expect(r.slides[0].footers!.find((x) => x.footer === "sldNum")!.paragraphs![0].runs[0].field).toBe("slidenum");
  });
});
