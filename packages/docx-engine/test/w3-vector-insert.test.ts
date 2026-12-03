/**
 * W3: chuyển EMF/WMF trong Web Worker (giao thức, hủy cứng, ô thay thế), giữ ảnh EMF khi sửa đoạn chứa nó,
 * chèn trường/công thức mới. Dữ liệu hư cấu, tệp dựng tay.
 */
import { afterAll, describe, expect, it } from "vitest";
import { execFileSync } from "node:child_process";
import { existsSync, mkdtempSync, readdirSync, rmSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import JSZip from "jszip";
import {
  applyVectorResults,
  complexFieldXml,
  convertVectorJobs,
  exportDocx,
  fieldNameProblem,
  handleVectorRequest,
  importDocx,
  inlineObjectInfo,
  insertFieldCode,
  newObjectOmml,
  snapshotBlocks,
  vectorKey,
  vectorSizePx,
  type VectorReply,
  type VectorRequest,
  type VectorWorkerLike,
} from "../src/index";
import { mkDocx, SECT } from "./mini-docx";

/** EMF tối thiểu: khung 0..199 × 0..99, khung vật lý 5000 × 2500 (0,01 mm), một hình chữ nhật. */
function tinyEmf(): Uint8Array {
  const head = new Uint8Array(88);
  const hv = new DataView(head.buffer);
  hv.setUint32(0, 1, true);
  hv.setUint32(4, 88, true);
  [0, 0, 199, 99, 0, 0, 5000, 2500].forEach((v, i) => hv.setInt32(8 + i * 4, v, true));
  hv.setUint32(40, 0x464d4520, true);
  hv.setUint32(44, 0x10000, true);
  const rect = new Uint8Array(24);
  const rv = new DataView(rect.buffer);
  rv.setUint32(0, 43, true);
  rv.setUint32(4, 24, true);
  [10, 10, 60, 40].forEach((v, i) => rv.setInt32(8 + i * 4, v, true));
  const eof = new Uint8Array(20);
  const ev = new DataView(eof.buffer);
  ev.setUint32(0, 14, true);
  ev.setUint32(4, 20, true);
  const out = new Uint8Array(head.length + rect.length + eof.length);
  out.set(head);
  out.set(rect, head.length);
  out.set(eof, head.length + rect.length);
  hv.setUint32(48, out.length, true);
  out.set(head);
  return out;
}

const NS = 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';
const drawing = (rid: string) =>
  `<w:r><w:drawing><wp:inline ${NS}><wp:extent cx="1800000" cy="900000"/><wp:docPr id="7" name="Hinh"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="7" name="a.emf"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rid}"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
const IMG_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";

async function emfDocx(): Promise<Uint8Array> {
  const hdr = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:p>${drawing("rIdH")}</w:p></w:hdr>`;
  const sect = SECT().replace("<w:sectPr>", '<w:sectPr><w:headerReference w:type="default" r:id="rIdHdr"/>');
  return mkDocx(
    `<w:p><w:r><w:t xml:space="preserve">Trước ảnh </w:t></w:r>${drawing("rIdE")}<w:r><w:t xml:space="preserve"> sau ảnh.</w:t></w:r></w:p><w:p><w:r><w:t>Đoạn khác.</w:t></w:r></w:p>${sect}`,
    {
      "word/media/a.emf": tinyEmf() as unknown as string,
      "word/header1.xml": hdr,
      "word/_rels/header1.xml.rels": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdH" Type="${IMG_REL}" Target="media/a.emf"/></Relationships>`,
    },
    `<Relationship Id="rIdE" Type="${IMG_REL}" Target="media/a.emf"/><Relationship Id="rIdHdr" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>`,
    '<Default Extension="emf" ContentType="image/x-emf"/>',
  );
}

/** Worker giả chạy đúng bộ xử lý của worker thật (bất đồng bộ như postMessage). */
function fakeWorker(log: string[], opts: { hangOn?: (r: VectorRequest) => boolean } = {}): VectorWorkerLike {
  const w: VectorWorkerLike = {
    onmessage: null,
    onerror: null,
    postMessage(m: VectorRequest) {
      log.push(`post:${m.id}`);
      if (opts.hangOn?.(m)) return; // vòng lặp chạy mãi: không bao giờ trả lời
      setTimeout(() => w.onmessage?.({ data: handleVectorRequest(m) }), 1);
    },
    terminate() {
      log.push("terminate");
    },
  };
  return w;
}

describe("W3 · chuyển EMF/WMF trong worker", () => {
  it("giao thức: yêu cầu → data URI SVG; dữ liệu hỏng / quá hạn → null", () => {
    const ok = handleVectorRequest({ id: 1, kind: "emf", bytes: tinyEmf(), deadline: Date.now() + 1000 });
    expect(ok.id).toBe(1);
    expect(ok.uri).toMatch(/^data:image\/svg\+xml;base64,/);
    expect(handleVectorRequest({ id: 2, kind: "emf", bytes: new Uint8Array(100), deadline: Date.now() + 1000 }).uri).toBeNull();
    expect(handleVectorRequest({ id: 3, kind: "emf", bytes: tinyEmf(), deadline: Date.now() - 1 }).uri).toBeNull();
    expect(handleVectorRequest({ id: 4, kind: "bmp" as never, bytes: tinyEmf(), deadline: Date.now() + 1000 }).uri).toBeNull();
    // Ảnh trong thân gửi base64 (giải mã trong worker, không trên luồng chính).
    expect(handleVectorRequest({ id: 5, kind: "emf", b64: Buffer.from(tinyEmf()).toString("base64"), deadline: Date.now() + 1000 }).uri).toBe(ok.uri);
    expect(handleVectorRequest({ id: 6, kind: "emf", b64: "@@không phải base64@@", deadline: Date.now() + 1000 }).uri).toBeNull();
  });

  it("bộ chạy: ảnh trùng khóa chỉ gửi một lần, báo kết quả từng ảnh, đóng worker khi xong", async () => {
    const log: string[] = [];
    const a = tinyEmf();
    const key = vectorKey(a, "emf");
    const seen: [string, string | null][] = [];
    const res = await convertVectorJobs(
      [
        { key, kind: "emf", bytes: a },
        { key, kind: "emf", bytes: a },
        { key: "emf:100:x", kind: "emf", bytes: new Uint8Array(100) },
      ],
      () => fakeWorker(log),
      { onResult: (k, u) => seen.push([k, u]) },
    );
    expect(res.get(key)).toMatch(/^data:image\/svg\+xml;base64,/);
    expect(res.get("emf:100:x")).toBeNull();
    expect(seen.map((x) => x[0])).toEqual([key, "emf:100:x"]);
    expect(log.filter((x) => x.startsWith("post")).length).toBe(2);
    expect(log.at(-1)).toBe("terminate");
  });

  it("ảnh chạy quá ngân sách → worker bị terminate(), ảnh đó thành ô thay thế, ảnh sau chạy ở worker mới", async () => {
    const log: string[] = [];
    let spawned = 0;
    const slow = new Uint8Array(tinyEmf());
    slow[100] ^= 0xff; // khác nội dung → khóa khác
    const t0 = Date.now();
    const res = await convertVectorJobs(
      [
        { key: "slow", kind: "emf", bytes: slow },
        { key: "ok", kind: "emf", bytes: tinyEmf() },
      ],
      () => {
        spawned++;
        return fakeWorker(log, { hangOn: (r) => r.bytes![100] === slow[100] && r.bytes!.length === slow.length && spawned === 1 });
      },
      { perImageMs: 80, graceMs: 20, totalMs: 2000 },
    );
    expect(Date.now() - t0).toBeLessThan(1500);
    expect(res.get("slow")).toBeNull();
    expect(res.get("ok")).toMatch(/^data:image\/svg\+xml/);
    expect(spawned).toBe(2);
    expect(log.filter((x) => x === "terminate").length).toBe(2);
  });

  it("hạn chót cả tài liệu: hết giờ → mọi ảnh còn lại thành null, không chờ thêm", async () => {
    const log: string[] = [];
    const jobs = Array.from({ length: 5 }, (_, i) => ({ key: `k${i}`, kind: "emf" as const, bytes: tinyEmf() }));
    const t0 = Date.now();
    const res = await convertVectorJobs(jobs, () => fakeWorker(log, { hangOn: () => true }), { perImageMs: 1000, graceMs: 10, totalMs: 120 });
    expect(Date.now() - t0).toBeLessThan(800);
    expect([...res.values()].every((v) => v === null)).toBe(true);
    expect(log.filter((x) => x.startsWith("post")).length).toBe(1);
  });

  it("worker không tạo được / báo lỗi → null (không ném lỗi)", async () => {
    const res = await convertVectorJobs([{ key: "a", kind: "emf", bytes: tinyEmf() }], () => {
      throw new Error("no worker");
    });
    expect(res.get("a")).toBeNull();
    const errW: VectorWorkerLike = { onmessage: null, onerror: null, postMessage() { setTimeout(() => errW.onerror?.(new Error("x")), 1); }, terminate() {} };
    const r2 = await convertVectorJobs([{ key: "b", kind: "emf", bytes: tinyEmf() }], () => errW);
    expect(r2.get("b")).toBeNull();
    // Trả lời không phải SVG (worker bị chiếm quyền) → bỏ.
    const bad: VectorWorkerLike = { onmessage: null, onerror: null, postMessage(m) { setTimeout(() => bad.onmessage?.({ data: { id: m.id, uri: "javascript:alert(1)" } as VectorReply }), 1); }, terminate() {} };
    expect((await convertVectorJobs([{ key: "c", kind: "emf", bytes: tinyEmf() }], () => bad)).get("c")).toBeNull();
  });

  it("trần tổng dung lượng của lô vẫn áp dụng", async () => {
    const res = await convertVectorJobs([{ key: "a", kind: "emf", bytes: tinyEmf() }], () => fakeWorker([]), { maxTotalBytes: 10 });
    expect(res.get("a")).toBeNull();
  });

  it("mở với deferVectors: ảnh thân giữ EMF gốc; đầu trang thành ô chờ có khóa; áp kết quả thay đúng ảnh", async () => {
    const src = await emfDocx();
    const r = await importDocx(src, { fidelity: true, deferVectors: true });
    expect(r.html).toMatch(/<img[^>]*src="data:image\/x-emf;base64,/);
    expect(r.vectorJobs?.length).toBe(1);
    const job = r.vectorJobs![0];
    expect(job.key).toBe(vectorKey(tinyEmf(), "emf"));
    const part = r.headerFooter!.sections[0].parts.find((p) => p.kind === "header")!;
    expect(part.printHtml).toContain(`data-tk-vkey="${job.key}"`);
    expect(applyVectorResults(part.printHtml!, () => undefined)).toBe(part.printHtml);
    const shown = applyVectorResults(part.printHtml!, (k) => (k === job.key ? "data:image/svg+xml;base64,QUJD" : undefined));
    expect(shown).toContain('src="data:image/svg+xml;base64,QUJD"');
    const failed = applyVectorResults(part.printHtml!, () => null);
    expect(failed).not.toContain(part.printHtml!.match(/src="([^"]*)"/)![1]);
    // Không hoãn: như cũ (CLI, xuất ngầm).
    const sync = await importDocx(src, { fidelity: true });
    expect(sync.html).toContain('data-tk-vector="1"');
    expect(sync.vectorJobs).toBeUndefined();
  });

  it("kích thước tự nhiên từ tiêu đề EMF / WMF placeable", () => {
    expect(vectorSizePx(tinyEmf(), "emf")).toEqual({ width: 189, height: 94 });
    const wmf = new Uint8Array(40);
    const dv = new DataView(wmf.buffer);
    dv.setUint32(0, 0x9ac6cdd7, true);
    dv.setInt16(10, 1440, true);
    dv.setInt16(12, 720, true);
    dv.setUint16(14, 1440, true);
    expect(vectorSizePx(wmf, "wmf")).toEqual({ width: 96, height: 48 });
    expect(vectorSizePx(new Uint8Array(10), "emf")).toBeNull();
  });
});

describe("W3 · giữ ảnh EMF khi sửa đoạn chứa nó", () => {
  it("sửa chữ trong đoạn có EMF → lưu: phần media EMF gốc còn và được tham chiếu (quan hệ gốc), không sinh PNG", async () => {
    const src = await emfDocx();
    const r = await importDocx(src, { fidelity: true, deferVectors: true });
    const edited = r.html.replace("sau ảnh.", "sau ảnh — đã sửa.");
    expect(edited).not.toBe(r.html);
    const out = await exportDocx(edited, { source: r.source, snapshot: snapshotBlocks(r.html), pageSize: r.page?.pageSize, landscape: r.page?.landscape, margins: r.page?.margins });
    const zip = await JSZip.loadAsync(out);
    const doc = (await zip.file("word/document.xml")!.async("string")) as string;
    expect(doc).toContain("đã sửa");
    const embed = /<w:p\b(?:(?!<\/w:p>)[\s\S])*đã sửa[\s\S]*?<\/w:p>/.exec(doc)?.[0] ?? "";
    const ids = [...(doc.match(/r:embed="([^"]+)"/g) ?? [])].map((m) => m.slice(9, -1));
    expect(ids.length).toBe(1);
    expect(/r:embed="/.test(doc)).toBe(true);
    const rels = (await zip.file("word/_rels/document.xml.rels")!.async("string")) as string;
    const target = new RegExp(`Id="${ids[0]}"[^>]*Target="([^"]+)"`).exec(rels)?.[1] ?? new RegExp(`Target="([^"]+)"[^>]*Id="${ids[0]}"`).exec(rels)?.[1];
    expect(target).toBe("media/a.emf");
    expect(Object.keys(zip.files).filter((n) => n.startsWith("word/media/") && !zip.files[n].dir)).toEqual(["word/media/a.emf"]);
    expect(await zip.file("word/media/a.emf")!.async("uint8array")).toEqual(tinyEmf());
    expect(embed).toBeTruthy();
    // Đầu trang vẫn trỏ đến ảnh.
    expect(await zip.file("word/_rels/header1.xml.rels")!.async("string")).toContain("media/a.emf");
    // Mở lại: ảnh vẫn là EMF.
    const again = await importDocx(out, { fidelity: true, deferVectors: true });
    expect(again.html).toMatch(/src="data:image\/x-emf;base64,/);
  });

  it("tài liệu mới (không gói gốc) có ảnh EMF: ghi siêu tệp .emf + kiểu nội dung image/x-emf", async () => {
    const b64 = Buffer.from(tinyEmf()).toString("base64");
    const out = await exportDocx(`<p>Ảnh: <img src="data:image/x-emf;base64,${b64}" alt="Sơ đồ"></p><p>Ảnh WMF hỏng: <img src="data:image/x-wmf;base64,AAAA"></p>`);
    const zip = await JSZip.loadAsync(out);
    const media = Object.keys(zip.files).filter((n) => n.startsWith("word/media/"));
    expect(media.some((n) => n.endsWith(".emf"))).toBe(true);
    expect(media.some((n) => n.endsWith(".png"))).toBe(false);
    const ct = (await zip.file("[Content_Types].xml")!.async("string")) as string;
    expect(ct).toContain('Extension="emf" ContentType="image/x-emf"');
    const rels = (await zip.file("word/_rels/document.xml.rels")!.async("string")) as string;
    expect(rels).toMatch(/Target="media\/[^"]+\.emf"/);
    const doc = (await zip.file("word/document.xml")!.async("string")) as string;
    // Kích thước theo khung EMF (189 × 94 px → EMU).
    expect(doc).toContain(`cx="${189 * 9525}"`);
    const back = await importDocx(out);
    expect(back.html).toContain('data-tk-vector="1"');
  });
});

describe("W3 · chèn trường / công thức mới", () => {
  it("mã trường theo loại; tên trường trộn/SEQ được kiểm", () => {
    expect(insertFieldCode("DATE")).toBe('DATE \\@ "dd/MM/yyyy"');
    expect(insertFieldCode("MERGEFIELD", "HoTen")).toBe("MERGEFIELD HoTen");
    expect(insertFieldCode("SEQ", "Bảng")).toBe("SEQ Bảng \\* ARABIC");
    expect(fieldNameProblem("Họ_tên")).toBeNull();
    expect(fieldNameProblem("Họ tên")).toMatch(/dấu cách/);
    expect(fieldNameProblem("")).toBeTruthy();
    expect(fieldNameProblem("1abc")).toBeTruthy();
    expect(() => complexFieldXml("INCLUDETEXT c:/x", "")).toThrow();
  });

  it("trường phức: begin (w:dirty) · instrText · separate · kết quả · end; công thức inline/khối", () => {
    const x = complexFieldXml('DATE \\@ "dd/MM/yyyy"', "03/12/2026");
    expect(x).toMatch(/^<w:r><w:fldChar w:fldCharType="begin" w:dirty="true"\/><\/w:r><w:r><w:instrText xml:space="preserve"> DATE \\@ &quot;dd\/MM\/yyyy&quot; <\/w:instrText><\/w:r><w:r><w:fldChar w:fldCharType="separate"\/><\/w:r><w:r><w:t xml:space="preserve">03\/12\/2026<\/w:t><\/w:r><w:r><w:fldChar w:fldCharType="end"\/><\/w:r>$/);
    expect(newObjectOmml("x^2", false)).toMatch(/^<m:oMath xmlns:m="[^"]+">/);
    expect(newObjectOmml("x^2", true)).toMatch(/^<m:oMathPara xmlns:m="[^"]+"><m:oMath>/);
  });

  const html = (prefixFree = true) =>
    `<p>Ngày lập: <strong><span data-tk-opaque="new:f:a1" data-label="03/12/2026" data-tk-src='DATE \\@ "dd/MM/yyyy"'>03/12/2026</span></strong>, kính gửi <span data-tk-opaque="new:f:a2" data-label="«HoTen»" data-tk-src="MERGEFIELD HoTen">«HoTen»</span>.</p>` +
    `<p>Trang <span data-tk-opaque="new:f:a3" data-label="1" data-tk-src="PAGE">1</span>/<span data-tk-opaque="new:f:a4" data-label="2" data-tk-src="NUMPAGES">2</span>, Bảng <span data-tk-opaque="new:f:a5" data-label="1" data-tk-src="SEQ Bang \\* ARABIC">1</span>, lúc <span data-tk-opaque="new:f:a6" data-label="08:30" data-tk-src='TIME \\@ "HH:mm"'>08:30</span>.</p>` +
    `<p>Diện tích <span data-tk-opaque="new:eq:b1" data-label="S=a^2" data-tk-src="S=a^2">S=a^2</span> mét vuông.</p>` +
    `<p><span data-tk-opaque="new:eq:b2" data-label="x" data-tk-src="\\frac{a+b}{2}">x</span></p>` +
    (prefixFree ? "" : "");

  it("lưu tài liệu mới: trường phức hoàn chỉnh (định dạng run giữ), OMML inline và khối; mở lại thành ô trường/công thức", async () => {
    const out = await exportDocx(html());
    const doc = (await JSZip.loadAsync(out).then((z) => z.file("word/document.xml")!.async("string"))) as string;
    expect((doc.match(/w:fldCharType="begin" w:dirty="true"/g) ?? []).length).toBe(6);
    expect((doc.match(/w:fldCharType="end"/g) ?? []).length).toBe(6);
    expect(doc).toContain("MERGEFIELD HoTen");
    expect(doc).not.toMatch(/[\uE00A\uE00B]/);
    // Trường nằm trong <strong> → các run của trường đậm.
    expect(doc).toMatch(/<w:r><w:rPr><w:b\/>(?:(?!<\/w:r>)[\s\S])*<w:fldChar w:fldCharType="begin"/);
    expect(doc).toMatch(/<w:p\b(?:(?!<\/w:p>)[\s\S])*Diện tích (?:(?!<\/w:p>)[\s\S])*<m:oMath xmlns:m=/);
    expect(doc).toMatch(/<m:oMathPara xmlns:m="[^"]+"><m:oMath>.*<m:f>/);
    const { XMLValidator } = await import("fast-xml-parser");
    expect(XMLValidator.validate(doc)).toBe(true);
    const back = await importDocx(out, { fidelity: true });
    expect((back.html.match(/data-tk-opaque="op:/g) ?? []).length).toBe(8);
    const info = await inlineObjectInfo(out, back.source!.prefix);
    const codes = Object.values(info).map((i) => i.code);
    expect(codes).toContain("MERGEFIELD HoTen");
    expect(codes).toContain("S={a}^{2}");
    expect(Object.values(info).find((i) => i.kind === "equation" && i.display)?.code).toBe("\\frac{a+b}{2}");
  });

  it("lưu đè (gói gốc): đoạn mới/đoạn sửa có trường và công thức chèn mới", async () => {
    const src = await mkDocx(`<w:p><w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">Kính gửi </w:t></w:r></w:p>${SECT()}`);
    const r = await importDocx(src, { fidelity: true });
    const edited = r.html.replace(/Kính gửi\s*/, 'Kính gửi <span data-tk-opaque="new:f:z1" data-label="«HoTen»" data-tk-src="MERGEFIELD HoTen">«HoTen»</span> ') + '<p><span data-tk-opaque="new:eq:z2" data-label="a" data-tk-src="a^2+b^2=c^2">a</span></p>';
    const out = await exportDocx(edited, { source: r.source, snapshot: snapshotBlocks(r.html), pageSize: r.page?.pageSize, landscape: r.page?.landscape, margins: r.page?.margins });
    const doc = (await JSZip.loadAsync(out).then((z) => z.file("word/document.xml")!.async("string"))) as string;
    expect(doc).toMatch(/w:fldCharType="begin" w:dirty="true"/);
    expect(doc).toContain(" MERGEFIELD HoTen ");
    expect(doc).toContain("<m:oMathPara");
    const back = await importDocx(out, { fidelity: true });
    expect((back.html.match(/data-tk-opaque="op:/g) ?? []).length).toBe(2);
  });

  const hasSoffice = (() => {
    try {
      execFileSync("soffice", ["--version"], { stdio: "ignore" });
      return true;
    } catch {
      return false;
    }
  })();
  const tmp = mkdtempSync(path.join(os.tmpdir(), "tk-w3-"));
  afterAll(() => rmSync(tmp, { recursive: true, force: true }));

  it.skipIf(!hasSoffice)("lưu → mở lại → LibreOffice dựng PDF: kết quả trường hiện trong chữ", async () => {
    const out = await exportDocx(html());
    const reopened = await importDocx(out, { fidelity: true });
    const again = await exportDocx(reopened.html.replace("mét vuông", "mét vuông (đã sửa)"), { source: reopened.source, snapshot: snapshotBlocks(reopened.html) });
    const dir = mkdtempSync(path.join(tmp, "lo-"));
    const file = path.join(dir, "truong.docx");
    writeFileSync(file, again);
    const od = path.join(dir, "out");
    for (let i = 0; i < 2 && !(existsSync(od) && readdirSync(od).length); i++) {
      try {
        execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${dir}/profile`, "--convert-to", "pdf", "--outdir", od, file], { stdio: "ignore", timeout: 120000 });
      } catch {
        /* thử lại */
      }
    }
    const text = execFileSync("pdftotext", ["-layout", path.join(od, readdirSync(od)[0]), "-"]).toString();
    expect(text).toContain("Ngày lập:");
    expect(text).toMatch(/Ngày lập: \d{2}\/\d{2}\/\d{4}/);
    expect(text).toContain("HoTen");
    expect(text).toMatch(/Trang 1\/1/);
    expect(text).toContain("(đã sửa)");
  }, 180000);
});
