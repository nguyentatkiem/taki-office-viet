/**
 * Hồi quy rà soát lượt 2 (bộ chuyển tệp cũ): gộp ô bậc hai trong ExcelJS, rowSpan ODT sinh N² ô nối tiếp,
 * tiến trình con CLI/MCP (giới hạn heap không bị NODE_OPTIONS nâng, quá hạn/hết bộ nhớ không kéo theo tiến trình cha).
 */
import { mkdtempSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { convertLegacy, runIsolatedProcess } from "../src";
import { writeXlsx } from "../src/ooxml";
import { mkOdf } from "./build";

describe("gộp ô: không còn bậc hai", () => {
  it("100.000 vùng gộp 1×2 ghi xong nhanh, đủ vùng trong tệp", async () => {
    const merges = Array.from({ length: 100_000 }, (_, i) => ({ r1: i, c1: 0, r2: i, c2: 1 }));
    const t = Date.now();
    const out = await writeXlsx({ sheets: [{ name: "A", cells: new Map(), merges, colWidths: new Map() }] });
    const ms = Date.now() - t;
    const xml = await (await JSZip.loadAsync(out)).file("xl/worksheets/sheet1.xml")!.async("string");
    expect((xml.match(/<mergeCell /g) ?? []).length).toBe(100_000);
    expect(ms).toBeLessThan(15_000); // trước: 20.000 vùng đã mất 40 s
  }, 60_000);

  it("vùng chồng nhau bị bỏ (vùng sau), có ghi chú", async () => {
    const notes: string[] = [];
    const out = await writeXlsx(
      { sheets: [{ name: "A", cells: new Map(), merges: [{ r1: 0, c1: 0, r2: 1, c2: 1 }, { r1: 1, c1: 1, r2: 2, c2: 2 }, { r1: 5, c1: 0, r2: 5, c2: 3 }], colWidths: new Map() }] },
      notes,
    );
    const xml = await (await JSZip.loadAsync(out)).file("xl/worksheets/sheet1.xml")!.async("string");
    expect(xml).toMatch(/A1:B2/);
    expect(xml).not.toMatch(/B2:C3/);
    expect(xml).toMatch(/A6:D6/);
    expect(notes.join(" ")).toMatch(/1 vùng gộp/);
  });

  it("ODS 40.000 vùng gộp chuyển xong (trước: hết 120 s)", async () => {
    const row = '<table:table-row><table:table-cell table:number-columns-spanned="2" office:value-type="float" office:value="1"/><table:covered-table-cell/></table:table-row>';
    const b = await mkOdf("ods", `<office:spreadsheet><table:table table:name="A">${row.repeat(40_000)}</table:table></office:spreadsheet>`);
    const t = Date.now();
    const r = await convertLegacy(b, "gop.ods");
    expect(r.format).toBe("xlsx");
    expect(Date.now() - t).toBeLessThan(30_000);
  }, 90_000);
});

describe("ODT: rowSpan không sinh N² ô nối tiếp", () => {
  it("3000 hàng cùng gộp tới cuối bảng: chuyển nhanh, đầu ra hợp lệ", async () => {
    const rows = Array.from({ length: 3000 }, (_, i) => `<table:table-row><table:table-cell table:number-rows-spanned="${3000 - i}"><text:p>${i}</text:p></table:table-cell></table:table-row>`).join("");
    const b = await mkOdf("odt", `<office:text><table:table><table:table-column/>${rows}</table:table></office:text>`);
    const t = Date.now();
    const r = await convertLegacy(b, "bang.odt");
    expect(r.format).toBe("docx");
    expect(Date.now() - t).toBeLessThan(20_000); // trước: ~58 s rồi hết bộ nhớ
    const xml = await (await JSZip.loadAsync(r.bytes)).file("word/document.xml")!.async("string");
    expect((xml.match(/<w:vMerge/g) ?? []).length).toBeLessThan(25_000);
  }, 60_000);
});

describe("tiến trình con CLI/MCP", () => {
  const dir = mkdtempSync(path.join(os.tmpdir(), "taki-iso-"));
  const script = (name: string, body: string) => {
    const f = path.join(dir, name);
    writeFileSync(f, body);
    return f;
  };

  it("quá hạn → legacy.timeout và tiến trình con bị giết", async () => {
    const f = script("treo.cjs", "process.on('message', () => setInterval(() => {}, 1000));");
    await expect(runIsolatedProcess(f, new Uint8Array(4), "x.doc", { timeoutMs: 1500 })).rejects.toMatchObject({ detail: "legacy.timeout" });
  }, 20_000);

  it("hết bộ nhớ trong con → legacy.tooLarge; NODE_OPTIONS của cha không nâng giới hạn", async () => {
    const f = script("an-bo-nho.cjs", "process.on('message', () => { const a = []; for (;;) a.push(new Array(1e6).fill(Math.random())); });");
    const saved = process.env.NODE_OPTIONS;
    process.env.NODE_OPTIONS = "--max-old-space-size=8192";
    try {
      const t = Date.now();
      await expect(runIsolatedProcess(f, new Uint8Array(4), "x.doc", { heapMb: 96, timeoutMs: 60_000 })).rejects.toMatchObject({ detail: "legacy.tooLarge" });
      expect(Date.now() - t).toBeLessThan(30_000);
    } finally {
      if (saved === undefined) delete process.env.NODE_OPTIONS;
      else process.env.NODE_OPTIONS = saved;
    }
  }, 70_000);

  it("con trả kết quả qua IPC (tuần tự hóa nâng cao giữ Uint8Array)", async () => {
    const f = script(
      "ok.cjs",
      "process.once('message', (m) => process.send({ ok: true, value: { kind: 'doc', format: 'docx', bytes: m.bytes, notes: [m.name], fonts: [], legacyVnFonts: [], engine: 'builtin' } }, () => process.exit(0)));",
    );
    const r = await runIsolatedProcess(f, new Uint8Array([1, 2, 3]), "ten.doc");
    expect(Array.from(r.bytes)).toEqual([1, 2, 3]);
    expect(r.notes).toEqual(["ten.doc"]);
  }, 20_000);
});

describe("đầu ra PPTX được nén", () => {
  it("ODP nhiều slide → PPTX nén DEFLATE (không phình to)", async () => {
    const z = new JSZip();
    z.file("mimetype", "application/vnd.oasis.opendocument.presentation", { compression: "STORE" });
    const box = '<draw:frame svg:x="1cm" svg:y="1cm" svg:width="10cm" svg:height="2cm"><draw:text-box><text:p>Nội dung lặp lại hư cấu để kiểm tra nén</text:p></draw:text-box></draw:frame>';
    const slides = Array.from({ length: 200 }, (_, i) => `<draw:page draw:name="s${i}">${box.repeat(10)}</draw:page>`).join("");
    z.file(
      "content.xml",
      `<?xml version="1.0" encoding="UTF-8"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" office:version="1.2"><office:body><office:presentation>${slides}</office:presentation></office:body></office:document-content>`,
    );
    z.file("META-INF/manifest.xml", '<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2"><manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.presentation"/></manifest:manifest>');
    const b = new Uint8Array(await z.generateAsync({ type: "uint8array", compression: "DEFLATE" }));
    const r = await convertLegacy(b, "nhieu-slide.odp");
    expect(r.format).toBe("pptx");
    const zz = await JSZip.loadAsync(r.bytes);
    const slide = zz.file("ppt/slides/slide1.xml") as unknown as { _data: { compression: { magic: string } } };
    expect(slide._data.compression.magic).toBe("\x08\x00"); // DEFLATE
  }, 60_000);
});
