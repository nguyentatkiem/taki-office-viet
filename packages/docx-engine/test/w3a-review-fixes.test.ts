/**
 * W3a — sửa lỗi sau rà soát: dấu run trùng chữ người dùng, kiểu nội dung EMF khi lưu đè, trộn thư với trường
 * MERGEFIELD chèn mới, ảnh bị hoãn do hết hạn chót lô, kết quả worker có ký tự lạ, ký tự XML không hợp lệ,
 * trường mới trong phần bị xóa (theo dõi thay đổi), một EMF dùng hai lần. Dữ liệu hư cấu, tệp dựng tay.
 */
import { describe, expect, it } from "vitest";
import JSZip from "jszip";
import {
  addContentTypeDefault,
  applyVectorResults,
  complexFieldXml,
  convertVectorJobs,
  exportDocx,
  fillMergeFields,
  importDocx,
  isSvgDataUri,
  mergeFieldsIn,
  newObjectOmml,
  snapshotBlocks,
  type VectorRequest,
  type VectorWorkerLike,
} from "../src/index";
import { mkDocx, SECT } from "./mini-docx";

function tinyEmf(salt = 0): Uint8Array {
  const out = new Uint8Array(88 + 24 + 20);
  const dv = new DataView(out.buffer);
  dv.setUint32(0, 1, true);
  dv.setUint32(4, 88, true);
  [0, 0, 199, 99, 0, 0, 5000, 2500].forEach((v, i) => dv.setInt32(8 + i * 4, v, true));
  dv.setUint32(40, 0x464d4520, true);
  dv.setUint32(44, 0x10000, true);
  dv.setUint32(48, out.length, true);
  dv.setUint32(88, 43, true);
  dv.setUint32(92, 24, true);
  [10, 10, 60 + salt, 40].forEach((v, i) => dv.setInt32(96 + i * 4, v, true));
  dv.setUint32(112, 14, true);
  dv.setUint32(116, 20, true);
  return out;
}
const emfSrc = (salt = 0) => `data:image/x-emf;base64,${Buffer.from(tinyEmf(salt)).toString("base64")}`;
const docXml = async (b: Uint8Array) => (await (await JSZip.loadAsync(b)).file("word/document.xml")!.async("string")) as string;
const chip = (key: string, src: string, label: string) => `<span data-tk-opaque="${key}" data-label="${label}" data-tk-src="${src.replace(/"/g, "&quot;")}">${label}</span>`;

describe("W3a · sửa lỗi rà soát (docx-engine)", () => {
  it("#3 chữ người dùng có ký tự dấu \\uE00A…\\uE00B không bị nuốt / thay bằng trường (dấu run có số ngẫu nhiên mỗi lần lưu)", async () => {
    const html = `<p>Ghi chú: abc0def</p><p>Trang ${chip("new:f:a1", "PAGE", "1")}</p>`;
    const xml = await docXml(await exportDocx(html));
    expect((xml.match(/w:fldCharType="begin"/g) ?? []).length).toBe(1);
    expect(xml).toContain("abc");
    expect(xml).toContain("def");
    expect(xml).not.toMatch(/[^]*\.\d+/);
  });

  it("#3b trường/công thức mới trong phần chèn/xóa theo dõi: trường bị xóa dùng w:delInstrText/w:delText; công thức chèn hợp lệ", async () => {
    const html = `<p>X <del data-author="A" data-date="2026-01-01T00:00:00Z">${chip("new:f:d1", "PAGE", "1")}</del> Y <ins data-author="B" data-date="2026-01-01T00:00:00Z">${chip("new:f:i1", "NUMPAGES", "3")} ${chip("new:eq:e1", "x^2", "x")}</ins> <del data-author="A" data-date="2026-01-01T00:00:00Z">${chip("new:eq:e2", "y^2", "y2")}</del></p>`;
    const xml = await docXml(await exportDocx(html));
    const { XMLValidator } = await import("fast-xml-parser");
    expect(XMLValidator.validate(xml)).toBe(true);
    const dels = [...xml.matchAll(/<w:del\b[\s\S]*?<\/w:del>/g)].map((m) => m[0]);
    const fieldDel = dels.find((d) => d.includes("fldChar"))!;
    expect(fieldDel).toContain("<w:delInstrText");
    expect(fieldDel).not.toContain("<w:instrText");
    expect(fieldDel).not.toMatch(/<w:t[ >]/);
    // Công thức bị xóa → chữ hiển thị bị xóa (không có OMML trong w:del).
    expect(dels.some((d) => d.includes(">y2</w:delText>"))).toBe(true);
    expect(dels.every((d) => !d.includes("<m:oMath"))).toBe(true);
    // Trường chèn: các run trong w:ins; công thức chèn: OMML không nằm trong w:ins.
    const insField = [...xml.matchAll(/<w:ins\b[\s\S]*?<\/w:ins>/g)].map((m) => m[0]).find((d) => d.includes("NUMPAGES"))!;
    expect(insField).toContain("<w:instrText");
    expect(xml).toMatch(/<m:oMath xmlns:m=/);
    expect([...xml.matchAll(/<w:ins\b[\s\S]*?<\/w:ins>/g)].every((m) => !m[0].includes("<m:oMath"))).toBe(true);
  });

  it("#4 lưu đè: EMF mới dán vào tệp gốc không khai báo emf → kiểu nội dung image/x-emf (kể cả gốc chỉ có Override)", async () => {
    const src = await mkDocx(`<w:p><w:r><w:t xml:space="preserve">Đoạn một</w:t></w:r></w:p>${SECT()}`);
    const r = await importDocx(src, { fidelity: true, deferVectors: true });
    const edited = r.html.replace("Đoạn một", `Đoạn một <img src="${emfSrc()}">`);
    const out = await exportDocx(edited, { source: r.source, snapshot: snapshotBlocks(r.html), pageSize: r.page?.pageSize, landscape: r.page?.landscape, margins: r.page?.margins });
    const zip = await JSZip.loadAsync(out);
    const ct = (await zip.file("[Content_Types].xml")!.async("string")) as string;
    expect(ct).toContain('Extension="emf" ContentType="image/x-emf"');
    expect(ct).not.toContain("application/octet-stream");
    expect(Object.keys(zip.files).some((n) => /^word\/media\/[^/]+\.emf$/.test(n))).toBe(true);
    // Gốc chỉ có Override (không có Default nào): vẫn thêm được Default.
    const onlyOverride = `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/word/media/x.emf" ContentType="image/x-emf"/></Types>`;
    const fixed = addContentTypeDefault(onlyOverride, "wmf", "image/x-wmf");
    expect(fixed).toContain('<Default Extension="wmf" ContentType="image/x-wmf"/>');
    expect(addContentTypeDefault(fixed, "wmf", "image/x-wmf")).toBe(fixed);
  });

  it("#5 trộn thư thấy trường MERGEFIELD chèn qua Chèn → Trường (ô new:f:) và điền giá trị", () => {
    const html = `<p>Kính gửi ${chip("new:f:m1", "MERGEFIELD HoTen", "«HoTen»")}, lớp <span data-merge="Lop">«Lop»</span>, ${chip("new:f:p1", "PAGE", "1")}</p>`;
    expect(mergeFieldsIn(html)).toEqual(["HoTen", "Lop"]);
    const filled = fillMergeFields(html, { HoTen: "Nguyễn Văn A", Lop: "10A" });
    expect(filled.html).toContain("Kính gửi Nguyễn Văn A, lớp 10A");
    expect(filled.html).toContain('data-tk-src="PAGE"'); // trường khác giữ nguyên
    expect(filled.missing).toEqual([]);
    expect(fillMergeFields(html, { Lop: "10A" }).missing).toEqual(["HoTen"]);
  });

  it("#7 ảnh chưa thử vì lô hết hạn chót → onSkip (để chạy lô sau), không báo null; ảnh quá lớn tự thân → null, không postMessage", async () => {
    const posted: number[] = [];
    const slow = (): VectorWorkerLike => {
      const w: VectorWorkerLike = {
        onmessage: null,
        onerror: null,
        postMessage(m: VectorRequest) {
          posted.push(m.id);
          setTimeout(() => w.onmessage?.({ data: { id: m.id, uri: "data:image/svg+xml;base64,QUJD" } }), 40);
        },
        terminate() {},
      };
      return w;
    };
    const jobs = Array.from({ length: 6 }, (_, i) => ({ key: `k${i}`, kind: "emf" as const, b64: "QUJD" }));
    const results: [string, string | null][] = [];
    const skipped: string[] = [];
    await convertVectorJobs(jobs, slow, { totalMs: 60, onResult: (k, u) => results.push([k, u]), onSkip: (k) => skipped.push(k) });
    expect(results.length).toBeGreaterThanOrEqual(1);
    expect(results.every(([, u]) => u !== null)).toBe(true);
    expect(results.length + skipped.length).toBe(6);
    expect(skipped.length).toBeGreaterThan(0);
    // Ảnh vượt trần mỗi ảnh: hỏng vĩnh viễn, không gửi sang worker.
    posted.length = 0;
    const huge = await convertVectorJobs([{ key: "h", kind: "emf", b64: "A".repeat(20 * 1024 * 1024) }], slow, { onSkip: () => skipped.push("h") });
    expect(huge.get("h")).toBeNull();
    expect(posted).toEqual([]);
    expect(skipped).not.toContain("h");
  });

  it("#8 kết quả worker: chỉ nhận đúng data URI SVG base64; khóa/giá trị lạ không chèn được thuộc tính", async () => {
    expect(isSvgDataUri("data:image/svg+xml;base64,QUJD")).toBe(true);
    expect(isSvgDataUri('data:image/svg+xml;base64,QQ==" onerror="alert(1)')).toBe(false);
    expect(isSvgDataUri("data:image/svg+xml;base64,QQ== ")).toBe(false);
    const html = applyVectorResults(`<img src="x" data-tk-vkey="k">`, () => 'data:image/svg+xml;base64,QQ==" onerror="alert(1)');
    expect(html).not.toContain("onerror");
    const evil: VectorWorkerLike = {
      onmessage: null,
      onerror: null,
      postMessage(m) {
        setTimeout(() => evil.onmessage?.({ data: { id: m.id, uri: 'data:image/svg+xml;base64,QQ==" onload="x' } }), 1);
      },
      terminate() {},
    };
    expect((await convertVectorJobs([{ key: "e", kind: "emf", b64: "QUJD" }], () => evil)).get("e")).toBeNull();
  });

  it("ký tự XML không hợp lệ (U+FFFE/U+FFFF) bị bỏ trong trường phức và OMML mới", () => {
    expect(/[￾￿]/.test(complexFieldXml("MERGEFIELD a￾", "r￿"))).toBe(false);
    expect(/[￾￿]/.test(newObjectOmml("x￿^2", false))).toBe(false);
  });

  it("cùng một EMF dùng hai lần trong tài liệu mới → một phần media; marker PNG so khớp đúng từng byte", async () => {
    const out = await exportDocx(`<p><img src="${emfSrc()}"> <img src="${emfSrc()}"> <img src="${emfSrc(5)}"></p>`);
    const zip = await JSZip.loadAsync(out);
    const media = Object.keys(zip.files).filter((n) => n.startsWith("word/media/") && !zip.files[n].dir);
    expect(media.length).toBe(2);
    expect(media.every((n) => n.endsWith(".emf"))).toBe(true);
    const xml = await docXml(out);
    expect((xml.match(/<a:blip r:embed=/g) ?? []).length).toBe(3);
  });
});
