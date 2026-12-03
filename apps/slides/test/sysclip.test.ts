// Bảng tạm hệ thống giữa các cửa sổ/phiên bản: mã hóa, kiểm lược đồ, giới hạn, bỏ tham chiếu ngoài. Dữ liệu hư cấu.
import { describe, expect, it } from "vitest";
import type { Shape, Slide } from "@taki/pptx-engine";
import { CLIP_MAX_CHARS, CLIP_ORIGIN, decodeSystemClip, encodeSystemClip, HTML_MAX_CHARS, imageFromHtml, refreshIds } from "../src/clipboard";
import { buildChartXml } from "@taki/pptx-engine";

const PNG = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";
const box = (p: Partial<Shape> = {}): Shape => ({ id: "s1", kind: "rect", name: "Khung", x: 0, y: 0, w: 914400, h: 914400, rot: 0, editable: true, ...p });
const size = { cx: 12192000, cy: 6858000 };

describe("Bảng tạm hệ thống (application/x-taki-slides+json)", () => {
  it("đối tượng: mã hóa → giải mã; bỏ spId/placeholder/target của ảnh và biểu đồ; bỏ video/âm thanh", () => {
    const shapes: Shape[] = [
      box({ spId: 7, placeholder: { type: "title" } }),
      box({ id: "i1", kind: "image", image: { dataUri: PNG, target: "../media/image1.png" } }),
      box({ id: "v1", kind: "other", media: { kind: "video", target: "../media/v.mp4" } }),
    ];
    const { json } = encodeSystemClip({ kind: "shapes", size, copyId: "c1", shapes, theme: { major: "Arial", minor: "Arial", colors: { accent1: "4472C4" } } as never });
    const r = decodeSystemClip(json);
    expect(r.ok).toBe(true);
    if (!r.ok) return;
    expect(r.clip.shapes).toHaveLength(2);
    expect(r.clip.copyId).toBe("c1");
    expect(r.clip.shapes![0].spId).toBeUndefined();
    expect(r.clip.shapes![0].placeholder).toBeUndefined();
    expect(r.clip.shapes![1].image).toEqual({ dataUri: PNG });
    expect(r.clip.theme?.colors.accent1).toBe("4472C4");
  });
  it("từ chối: ảnh tham chiếu ngoài (http/file), lược đồ sai, JSON hỏng, quá lớn, đối tượng không sửa được", () => {
    const enc = (o: unknown) => JSON.stringify({ v: 1, app: "taki-slides", origin: "x", kind: "shapes", size, ...(o as object) });
    expect(decodeSystemClip(enc({ shapes: [box({ kind: "image", image: { dataUri: "https://example.invalid/a.png" } })] })).ok).toBe(false);
    expect(decodeSystemClip(enc({ shapes: [box({ kind: "image", image: { dataUri: "file:///etc/passwd" } })] })).ok).toBe(false);
    expect(decodeSystemClip(enc({ shapes: [{ ...box(), x: "1" }] })).ok).toBe(false);
    // Đối tượng chỉ xem / loại lạ: bỏ qua (đếm), không dán.
    expect(decodeSystemClip(enc({ shapes: [box({ editable: false }), box({ kind: "script" as never })] }))).toMatchObject({ ok: true, skipped: 2, clip: { shapes: [] } });
    expect(decodeSystemClip(JSON.stringify({ v: 2, app: "taki-slides", kind: "shapes", shapes: [] })).ok).toBe(false);
    expect(decodeSystemClip("{hỏng").ok).toBe(false);
    expect(decodeSystemClip("x".repeat(CLIP_MAX_CHARS + 1))).toEqual({ ok: false, reason: "Nội dung bảng tạm quá lớn." });
    // JSON lồng rất sâu (RangeError khi phân tích/duyệt): từ chối, không ném.
    const deep = (n: number) => '{"v":1,"app":"taki-slides","kind":"shapes","origin":"x","size":{"cx":1,"cy":1},"shapes":[{"id":"s","kind":"rect","x":0,"y":0,"w":1,"h":1,"editable":true,"paragraphs":' + "[".repeat(n) + "]".repeat(n) + "}]}";
    expect(decodeSystemClip(deep(5000)).ok).toBe(false);
    expect(() => decodeSystemClip('{"v":1,"app":"taki-slides","kind":"shapes","origin":"x","size":{"cx":1,"cy":1},"shapes":' + "[".repeat(200000) + "]".repeat(200000) + "}")).not.toThrow();
  });
  it("slide: giữ nền/ghi chú/chuyển trang/hiệu ứng dựng lại được; bỏ hiệu ứng giữ nguyên XML; đổi mã đối tượng và ánh xạ đích hiệu ứng", () => {
    const sl: Slide = {
      key: "k", path: "ppt/slides/slide3.xml", source: "ppt/slides/slide1.xml", hidden: false, background: "FFEECC", backgroundRef: "1001", notesText: "Ghi chú",
      shapes: [box(), box({ id: "s2" })],
      anims: [
        { id: "a1", target: "s1", cls: "entr", preset: "fade", trigger: "click", duration: 500, delay: 0, onShape: "s2" },
        { id: "a2", target: "s1", cls: "emph", preset: null, trigger: "click", duration: 500, delay: 0, raw: '<p:par><p:spTgt spid="9"/></p:par>' },
      ],
    };
    const r = decodeSystemClip(encodeSystemClip({ kind: "slides", size, copyId: "c2", slides: [sl] }).json);
    expect(r.ok).toBe(true);
    if (!r.ok) return;
    const s = r.clip.slides![0];
    expect(s.path).toBeNull();
    expect(s.source).toBeUndefined();
    expect(s.backgroundRef).toBeUndefined();
    expect([s.background, s.notesText]).toEqual(["FFEECC", "Ghi chú"]);
    expect(s.anims).toHaveLength(1);
    const f = refreshIds(s);
    expect(f.shapes.map((x) => x.id)).not.toContain("s1");
    expect(f.anims![0].target).toBe(f.shapes[0].id);
    expect(f.anims![0].onShape).toBe(f.shapes[1].id);
  });
  it("ảnh từ HTML (PowerPoint/trình duyệt): chỉ nhận data: URI, không tải ảnh ngoài", () => {
    expect(imageFromHtml(`<html><body><img width=10 src="${PNG}"></body></html>`)).toBe(PNG);
    expect(imageFromHtml('<img src="https://example.invalid/x.png">')).toBeNull();
    expect(imageFromHtml('<img src="file:///C:/Users/a/AppData/Local/Temp/clip_image001.png">')).toBeNull();
    expect(imageFromHtml(`<p><img alt="a"><img class=x src = '${PNG}' ></p>`)).toBe(PNG);
  });
});

describe("Rà soát lượt 4 — bảng tạm hệ thống", () => {
  const enc = (o: unknown) => JSON.stringify({ v: 1, app: "taki-slides", origin: "x", kind: "shapes", size, ...(o as object) });
  const bad = (shape: unknown) => decodeSystemClip(enc({ shapes: [shape] })).ok;
  it("#1 lược đồ chặt: màu/phông/giá trị liệt kê/mảng có kiểu; đoạn, ô bảng, biểu đồ hỏng bị từ chối", () => {
    const chart = (c: object) => box({ kind: "chart", chart: { type: "col", categories: ["A"], series: [{ name: "S", values: [1] }], ...c } as never });
    expect(bad(chart({ series: [{ name: "S", values: [1], color: '000"/><c:INJECTED/><a:x val="' }] }))).toBe(false);
    expect(bad(chart({ categories: [1, 2], series: [{ name: "S", values: "zz" }] }))).toBe(false);
    expect(bad(chart({ type: "radar" }))).toBe(false);
    expect(bad(box({ paragraphs: [{ runs: "x" }] as never }))).toBe(false);
    expect(bad(box({ paragraphs: [null] as never }))).toBe(false);
    expect(bad(box({ paragraphs: [{ runs: [{ text: "a", color: "red;}" }] }] }))).toBe(false);
    expect(bad(box({ paragraphs: [{ runs: [{ text: "a", font: "x}body{display:none" }] }] }))).toBe(false);
    expect(bad(box({ fill: "url(javascript:1)" }))).toBe(false);
    const tbl = (rows: unknown) => box({ kind: "table", table: { cols: [100], rows } as never });
    expect(bad(tbl([{ h: 1, cells: [null] }]))).toBe(false);
    expect(bad(tbl([{ h: 1, cells: [{ paras: [], fill: "zz" }] }]))).toBe(false);
    expect(bad(tbl([{ h: 1, cells: [{ paras: [] }, { paras: [] }] }]))).toBe(false); // số ô ≠ số cột
    // Hợp lệ: trường lạ bị bỏ (dựng lại đối tượng mới, không sao chép nguyên khối).
    const ok = decodeSystemClip(enc({ shapes: [box({ paragraphs: [{ runs: [{ text: "a", color: "ff0000" }] }], evil: { deep: 1 } } as never)] }));
    expect(ok.ok && ok.clip.shapes![0]).toEqual({ id: "s1", kind: "rect", name: "Khung", x: 0, y: 0, w: 914400, h: 914400, rot: 0, editable: true, paragraphs: [{ runs: [{ text: "a", color: "FF0000" }] }] });
    // charts.ts tự kiểm màu: không chèn được XML dù màu lọt vào mô hình.
    const xml = buildChartXml({ type: "col", categories: ["A"], series: [{ name: "S", values: [1], color: '000"/><c:INJECTED/><a:x val="' }] });
    expect(xml).not.toContain("INJECTED");
  });
  it("#1 hiệu ứng dán: bỏ fx (âm thanh/màu), mẫu/kiểu/kích hoạt sai bị bỏ, đoạn ngoài phạm vi bị bỏ; chuyển trang sai bị từ chối", () => {
    const sl = (anims: unknown[], extra: object = {}) => JSON.stringify({ v: 1, app: "taki-slides", origin: "x", kind: "slides", size, slides: [{ hidden: false, shapes: [box({ paragraphs: [{ runs: [{ text: "a" }] }] })], anims, ...extra }] });
    const A = (o: object) => ({ id: "a", target: "s1", cls: "emph", preset: "spin", trigger: "click", duration: 500, delay: 0, ...o });
    const r = decodeSystemClip(sl([A({ fx: { color: "000}body{display:none}x{", soundPart: "ppt/media/x.wav" } }), A({ preset: "boom" }), A({ cls: "x" }), A({ trigger: "x" }), A({ para: 3 }), A({ para: 0 }), A({ dir: "x" })]));
    expect(r.ok).toBe(true);
    if (!r.ok) return;
    const anims = r.clip.slides![0].anims!;
    expect(anims).toHaveLength(2);
    expect(anims[0].fx).toBeUndefined();
    expect(anims[1].para).toBe(0);
    expect(decodeSystemClip(sl([], { transition: { type: "x", duration: 1 } })).ok).toBe(false);
    expect(decodeSystemClip(sl([], { background: "000;}" })).ok).toBe(false);
  });
  it("nhóm / đối tượng khác / SVG: không dán được (nhóm mất khi lưu, SVG không có ảnh PNG dự phòng)", () => {
    const r = decodeSystemClip(enc({ shapes: [box({ id: "g", kind: "group", children: [box()] }), box({ id: "o", kind: "other" }), box({ id: "t" })] }));
    expect(r.ok && [r.clip.shapes!.map((x) => x.id), r.skipped]).toEqual([["t"], 2]);
    expect(bad(box({ kind: "image", image: { dataUri: "data:image/svg+xml;base64,PHN2Zy8+" } }))).toBe(false);
  });
  it("#2 không ReDoS: HTML 4 MB đối kháng xử lý nhanh; HTML quá lớn bị bỏ", () => {
    for (const html of [("<img " + "x".repeat(1000)).repeat(4000), ("<img " + "x".repeat(1000) + ">").repeat(4000), '<img src="data:image/png;base64,' + "A".repeat(4e6)]) {
      const t = performance.now();
      expect(imageFromHtml(html)).toBeNull();
      expect(performance.now() - t).toBeLessThan(500);
    }
    expect(imageFromHtml(`<img src="${PNG}">` + " ".repeat(HTML_MAX_CHARS))).toBeNull();
  });
  it("#5 quá lớn: chỉ ghi dấu hiệu + mã lần chép (dán dùng bộ nhớ của cửa sổ đã chép)", () => {
    const e = encodeSystemClip({ kind: "shapes", size, copyId: "big", shapes: [box({ name: "x".repeat(1000), paragraphs: [{ runs: [{ text: "x".repeat(CLIP_MAX_CHARS) }] }] })] });
    expect(e.oversize).toBe(true);
    expect(e.json.length).toBeLessThan(1000);
    const r = decodeSystemClip(e.json);
    expect(r.ok && [r.clip.oversize, r.clip.copyId, r.clip.origin]).toEqual([true, "big", CLIP_ORIGIN]);
  });
});
