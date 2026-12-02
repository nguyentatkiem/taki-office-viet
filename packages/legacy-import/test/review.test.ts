/** Hồi quy cho các lỗi tìm thấy trong đợt rà soát + fuzz nhập định dạng cũ (đầu vào nhỏ, sinh lúc chạy). */
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { TakiError } from "@taki/core";
import { Cfb, convertLegacy, inspectLegacy, runIsolated } from "../src/index";
import { formulaAllowed } from "../src/odf";
import { renameSheetRefs } from "../src/ooxml";
import { cleanText } from "../src/sanitize";
import { bof, eof, label, merge, mkDoc, mkOdf, mkPptAmp, mkXls, number, rec } from "./build";

const errOf = async (p: Promise<unknown>) => {
  try {
    await p;
  } catch (e) {
    return e as TakiError;
  }
  return null;
};
const timed = async <T,>(fn: () => Promise<T>) => {
  const t0 = Date.now();
  const r = await fn();
  return { r, ms: Date.now() - t0 };
};
const xlsxOf = async (b: Uint8Array) => {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(Buffer.from(b) as never);
  return wb;
};
const part = async (b: Uint8Array, n: string) => (await JSZip.loadAsync(b)).file(n)?.async("string");

describe("vùng gộp và ô gộp khổng lồ (1, 15)", () => {
  it("XLS: 65535×255 vùng gộp toàn sheet + vùng ngược → không cạn bộ nhớ, bỏ vùng vượt ngân sách và báo", async () => {
    const big: [number, number, number, number][] = [
      [0, 65535, 0, 255],
      [5, 1, 0, 1], // ngược
      [10, 10, 3, 3], // 1 ô
    ];
    const b = mkXls([{ name: "S", recs: [number(0, 0, 1), merge(big)] }]);
    const { r, ms } = await timed(() => convertLegacy(b, "a.xls"));
    expect(ms).toBeLessThan(15000);
    expect(r.notes.join(" ")).toContain("vùng gộp");
    expect((await xlsxOf(r.bytes)).worksheets[0].getCell("A1").value).toBe(1);
  });
  it("ODS: ô gộp 1048576×16384 bị kẹp, chuyển nhanh", async () => {
    const b = await mkOdf(
      "ods",
      '<office:spreadsheet><table:table table:name="A"><table:table-row><table:table-cell table:number-columns-spanned="16384" table:number-rows-spanned="1048576" office:value-type="float" office:value="7"/></table:table-row></table:table></office:spreadsheet>',
    );
    const { r, ms } = await timed(() => convertLegacy(b, "a.ods"));
    expect(ms).toBeLessThan(15000);
    expect((await xlsxOf(r.bytes)).worksheets[0].getCell("A1").value).toBe(7);
  });
  it("ODT: colspan 2 tỷ bị kẹp theo số cột thật; lưới bảng khớp ô gộp", async () => {
    const b = await mkOdf("odt", '<office:text><table:table><table:table-column/><table:table-row><table:table-cell table:number-columns-spanned="2000000000"><text:p>x</text:p></table:table-cell></table:table-row></table:table></office:text>');
    const xml = (await part((await convertLegacy(b, "a.odt")).bytes, "word/document.xml"))!;
    expect((xml.match(/<w:gridCol /g) ?? []).length).toBe(1);
    expect(xml).not.toMatch(/gridSpan w:val="(\d{2,})"/);
  });
});

describe("DOC: đường đi bậc hai (3, 4) và ký tự điều khiển (5)", () => {
  it("PAPX 4000 mục trỏ cùng trang FKP + 2000 ô → nhanh", async () => {
    const text = "a\x07".repeat(2000) + "\r";
    const { ms } = await timed(() => convertLegacy(mkDoc({ text, papx: { n: 4000, crun: 255 } }), "a.doc"));
    expect(ms).toBeLessThan(5000);
  });
  it("trường lồng 20.000 tầng → từ chối nhanh (quá lớn), không treo", async () => {
    const text = "\x13".repeat(20000) + "x" + "\x15".repeat(20000) + "\r";
    const { r: e, ms } = await timed(() => errOf(convertLegacy(mkDoc({ text }), "a.doc")));
    expect(ms).toBeLessThan(5000);
    expect(e).toMatchObject({ detail: "legacy.tooLarge" });
  });
  it("trường lồng vừa phải giữ phần kết quả", async () => {
    const r = await convertLegacy(mkDoc({ text: "Trước \x13 PAGE \x14" + "7" + "\x15 sau\r" }), "a.doc");
    const xml = (await part(r.bytes, "word/document.xml"))!;
    expect(xml).toContain("Trước ");
    expect(xml).toContain("7");
    expect(xml).not.toContain("PAGE");
  });
  it("ngắt cột 0x0E thành ngắt đoạn; 0x10–0x1D, U+FFFE bị bỏ; đầu ra XML hợp lệ", async () => {
    const r = await convertLegacy(mkDoc({ text: "Cột một\x0eCột hai\x10\x1d￾ xong\r" }), "a.doc");
    const xml = (await part(r.bytes, "word/document.xml"))!;
    expect(xml).toContain("Cột một");
    expect(xml).toMatch(/Cột hai\s*xong|Cột hai xong/);
    expect(xml).not.toMatch(/[\u0000-\u0008\u000b\u000c\u000e-\u001f￾￿]/);
  });
  it("Word 6/95 và .doc thực chất là HTML/DOCX được nhận đúng", async () => {
    const w95 = mkDoc({ text: "x\r" }).slice();
    const e = new Cfb(w95).find("WordDocument")!;
    new DataView(w95.buffer).setUint16((e.start + 1) * 512 + 2, 0x0065, true); // nFib của Word 6.0
    expect(await inspectLegacy(w95, "a.doc")).toMatchObject({ kind: "doc", problem: "legacy.word95" });
    expect(await errOf(convertLegacy(w95, "a.doc"))).toMatchObject({ detail: "legacy.word95" });
    const html = new TextEncoder().encode("<!DOCTYPE html><html><body><p>Xin chào</p></body></html>");
    expect((await inspectLegacy(html, "a.doc")).problem).toBe("legacy.htmlDoc");
    const docx = new Uint8Array(readFileSync(path.join(__dirname, "../../../taki/templates/bao-gia.docx")));
    const r = await convertLegacy(docx, "bao-gia.doc");
    expect(r.format).toBe("docx");
    expect(r.bytes).toBe(docx);
    expect(r.notes[0]).toContain("đổi đuôi");
  });
});

describe("XLS (5, 13, 14)", () => {
  it("chuỗi có U+FFFE/ký tự điều khiển và số NaN → đầu ra hợp lệ", async () => {
    const nan = Buffer.alloc(14);
    nan.writeUInt16LE(1, 0);
    nan.writeDoubleLE(NaN, 6);
    const b = mkXls([{ name: "S", recs: [label(0, 0, "A￾B\u0001C"), rec(0x0203, nan)] }]);
    const r = await convertLegacy(b, "a.xls");
    const ws = (await xlsxOf(r.bytes)).worksheets[0];
    expect(ws.getCell("A1").value).toBe("ABC");
    expect(ws.getCell("A2").value).toBeNull();
  });
  it("biểu đồ nhúng (BOF/EOF lồng) không cắt ngắn sheet", async () => {
    const b = mkXls([{ name: "S", recs: [number(0, 0, 1), bof(0x20), rec(0x1002, Buffer.alloc(16)), eof(), number(5, 0, 6)] }]);
    const ws = (await xlsxOf((await convertLegacy(b, "a.xls")).bytes)).worksheets[0];
    expect(ws.getCell("A6").value).toBe(6);
  });
  it("mọi sheet đều ẩn → sheet đầu được hiện", async () => {
    const b = mkXls([
      { name: "A", recs: [number(0, 0, 1)], hidden: 1 },
      { name: "B", recs: [number(0, 0, 2)], hidden: 1 },
    ]);
    const r = await convertLegacy(b, "a.xls");
    const wb = await xlsxOf(r.bytes);
    expect(wb.worksheets[0].state).toBe("visible");
    expect(wb.worksheets[1].state).toBe("hidden");
  });
});

describe("PPT khuếch đại tham chiếu (6)", () => {
  it("2000 slide trỏ cùng một container 200.000 ký tự → giới hạn ký tự, nhanh, có ghi chú", async () => {
    const { r, ms } = await timed(() => convertLegacy(mkPptAmp(2000, 200_000), "a.ppt"));
    expect(ms).toBeLessThan(30000);
    expect(r.notes.join(" ")).toContain("chỉ chuyển phần đầu");
  });
});

describe("ODF (7, 8, 9, 10)", () => {
  it("một ảnh 10 MB tham chiếu 300 lần → giải nén một lần, ngân sách ảnh", async () => {
    const img = new Uint8Array(10 * 1024 * 1024);
    img.set([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
    const frames = '<draw:frame svg:width="1in" svg:height="1in"><draw:image xlink:href="Pictures/a.png"/></draw:frame>'.repeat(300);
    const b = await mkOdf("odt", `<office:text><text:p>${frames}</text:p></office:text>`, { "Pictures/a.png": img });
    const { r, ms } = await timed(() => convertLegacy(b, "a.odt"));
    expect(ms).toBeLessThan(30000);
    expect(r.notes.join(" ")).toMatch(/ảnh/);
  }, 60000);
  it("danh sách 5000 mục: chỉ mục kiểu danh sách dựng một lần", async () => {
    const items = Array.from({ length: 5000 }, (_, i) => `<text:list-item><text:p>Mục ${i}</text:p></text:list-item>`).join("");
    const b = await mkOdf("odt", `<office:text><text:list text:style-name="L1">${items}</text:list></office:text>`);
    const { ms } = await timed(() => convertLegacy(b, "a.odt"));
    expect(ms).toBeLessThan(10000);
  });
  it("công thức DDE/WEBSERVICE/HYPERLINK bị bỏ (giữ giá trị), công thức tính toán giữ", async () => {
    const cell = (f: string, v: number) => `<table:table-cell table:formula="${f}" office:value-type="float" office:value="${v}"/>`;
    const b = await mkOdf(
      "ods",
      `<office:spreadsheet><table:table table:name="A"><table:table-row>${cell("of:=DDE(&quot;soffice&quot;;&quot;x&quot;;&quot;y&quot;)", 1)}${cell('of:=WEBSERVICE(&quot;http://vd.invalid/&quot;)', 2)}${cell("of:=HYPERLINK(&quot;file:///etc/passwd&quot;)", 3)}${cell("of:=SUM([.A2:.A3])", 4)}</table:table-row></table:table></office:spreadsheet>`,
    );
    const r = await convertLegacy(b, "a.ods");
    const ws = (await xlsxOf(r.bytes)).worksheets[0];
    expect(ws.getCell("A1").value).toBe(1);
    expect(ws.getCell("B1").value).toBe(2);
    expect(ws.getCell("C1").value).toBe(3);
    expect(ws.getCell("D1").value).toMatchObject({ formula: "SUM(A2:A3)" });
    expect(r.notes.join(" ")).toContain("3 công thức dùng hàm không được phép");
    expect(formulaAllowed("A1|B1")).toBe(false);
    expect(formulaAllowed('IF(A1>0,"a|b",SUM(B1:B2))')).toBe(true);
    expect(formulaAllowed("INFO(\"system\")")).toBe(false);
  });
  it("tên sheet dài/trùng sau khi cắt → công thức được viết lại theo tên mới", async () => {
    const A = "Doanh thu chi nhánh Hà Nội năm 2024";
    const B = "Doanh thu chi nhánh Hà Nội năm 2025";
    const sheet = (n: string, v: number) => `<table:table table:name="${n}"><table:table-row><table:table-cell office:value-type="float" office:value="${v}"/></table:table-row></table:table>`;
    const b = await mkOdf(
      "ods",
      `<office:spreadsheet>${sheet(A, 100)}${sheet(B, 200)}<table:table table:name="Tổng"><table:table-row><table:table-cell table:formula="of:=[$'${B}'.A1]" office:value-type="float" office:value="200"/></table:table-row></table:table></office:spreadsheet>`,
    );
    const wb = await xlsxOf((await convertLegacy(b, "a.ods")).bytes);
    const names = wb.worksheets.map((w) => w.name);
    expect(new Set(names).size).toBe(3);
    const f = (wb.getWorksheet("Tổng")!.getCell("A1").value as { formula: string }).formula;
    expect(f).toBe(`'${names[1]}'!A1`);
    expect(renameSheetRefs("SUM('a b'!A1,X!B2)", new Map([["a b", "c"], ["X", "Y Z"]]))).toBe("SUM(c!A1,'Y Z'!B2)");
  });
  it("mã hóa ODF nhận ra với tiền tố namespace bất kỳ", async () => {
    const b = await mkOdf("odt", "<office:text><text:p>x</text:p></office:text>", {}, '<m:file-entry xmlns:m="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" m:full-path="content.xml"><m:encryption-data/></m:file-entry>');
    expect((await inspectLegacy(b, "a.odt")).encrypted).toBe(true);
  });
  it("ngày trước 1900 giữ dạng chữ; 1900-01-01 = sê-ri 1; thời lượng âm", async () => {
    const c = (t: string) => `<table:table-cell ${t}/>`;
    const b = await mkOdf(
      "ods",
      `<office:spreadsheet><table:table table:name="A"><table:table-row>${c('office:value-type="date" office:date-value="1850-05-01"><text:p>01/05/1850</text:p></table:table-cell><table:table-cell office:value-type="date" office:date-value="1900-01-01"')}${c('office:value-type="time" office:time-value="-PT1H"')}</table:table-row></table:table></office:spreadsheet>`.replace("<table:table-cell office:value-type=\"date\" office:date-value=\"1850-05-01\"><text:p>01/05/1850</text:p></table:table-cell><table:table-cell office:value-type=\"date\" office:date-value=\"1900-01-01\"/>", '<table:table-cell office:value-type="date" office:date-value="1850-05-01"><text:p>01/05/1850</text:p></table:table-cell><table:table-cell office:value-type="date" office:date-value="1900-01-01"/>'),
    );
    const out = (await convertLegacy(b, "a.ods")).bytes;
    const ws = (await xlsxOf(out)).worksheets[0];
    expect(ws.getCell("A1").value).toBe("01/05/1850");
    // Excel hiển thị sê-ri 1 là 01/01/1900 (ExcelJS đọc lệch một ngày vì bỏ qua lỗi năm nhuận 1900 của Excel) → kiểm giá trị thô.
    expect((await part(out, "xl/worksheets/sheet1.xml"))!).toMatch(/<c r="B1"[^>]*><v>1<\/v>/);
    expect(Number(/<c r="C1"[^>]*><v>([^<]+)<\/v>/.exec((await part(out, "xl/worksheets/sheet1.xml"))!)![1])).toBeCloseTo(-1 / 24, 6);
  });
});

describe("DOCM/DOTM: gỡ macro và phần nguy hiểm (11)", () => {
  it("DOTM → DOCX: kiểu nội dung tài liệu thường, không còn VBA, rels mồ côi, customUI, mẫu bên ngoài", async () => {
    const z = await JSZip.loadAsync(readFileSync(path.join(__dirname, "../../../taki/templates/bao-gia.docx")));
    let ct = await z.file("[Content_Types].xml")!.async("string");
    ct = ct
      .replace("application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml", "application/vnd.ms-word.template.macroEnabledTemplate.main+xml")
      .replace("</Types>", '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/><Override PartName="/word/vbaData.xml" ContentType="application/vnd.ms-word.vbaData+xml"/><Override PartName="/customUI/customUI14.xml" ContentType="application/xml"/></Types>');
    z.file("[Content_Types].xml", ct);
    z.file("word/vbaProject.bin", new Uint8Array([0xd0, 0xcf, 1]));
    z.file("word/vbaData.xml", '<?xml version="1.0"?><wne:vbaSuppData xmlns:wne="http://schemas.microsoft.com/office/word/2006/wordml"/>');
    z.file("word/_rels/vbaProject.bin.rels", '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2006/relationships/wordVbaData" Target="vbaData.xml"/></Relationships>');
    z.file("customUI/customUI14.xml", '<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui" onLoad="AutoOpen"/>');
    const root = await z.file("_rels/.rels")!.async("string");
    z.file("_rels/.rels", root.replace("</Relationships>", '<Relationship Id="rUI" Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" Target="customUI/customUI14.xml"/></Relationships>'));
    const rels = await z.file("word/_rels/document.xml.rels")!.async("string");
    z.file("word/_rels/document.xml.rels", rels.replace("</Relationships>", '<Relationship Id="rIdVba" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>'));
    z.file("word/_rels/settings.xml.rels", '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rT" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/attachedTemplate" Target="http://vd.invalid/mau.dotm" TargetMode="External"/></Relationships>');
    const settings = await z.file("word/settings.xml")!.async("string");
    z.file("word/settings.xml", settings.replace(/(<w:settings\b[^>]*>)/, '$1<w:attachedTemplate r:id="rT"/>'));
    const dotm = new Uint8Array(await z.generateAsync({ type: "uint8array" }));
    const r = await convertLegacy(dotm, "mau.dotm");
    const out = await JSZip.loadAsync(r.bytes);
    const names = Object.keys(out.files);
    expect(names.filter((n) => /vba|customUI/i.test(n))).toEqual([]);
    const outCt = await out.file("[Content_Types].xml")!.async("string");
    expect(outCt).toContain("wordprocessingml.document.main+xml");
    expect(outCt).not.toMatch(/macroEnabled|vbaProject|vbaData|customUI/);
    expect(await out.file("_rels/.rels")!.async("string")).not.toContain("extensibility");
    expect(await out.file("word/_rels/settings.xml.rels")!.async("string")).not.toContain("attachedTemplate");
    expect(await out.file("word/settings.xml")!.async("string")).not.toContain("attachedTemplate");
    expect(r.notes.join(" ")).toContain("mẫu (template) ở bên ngoài");
  });
});

describe("cách ly và vệ sinh", () => {
  it("cleanText bỏ ký tự XML cấm và surrogate lẻ, giữ tiếng Việt và emoji", () => {
    expect(cleanText("Xin\u0001 chào￾ 😀\ud800")).toBe("Xin chào 😀");
  });
  it("runIsolated: worker treo → hết giờ; worker cạn bộ nhớ → quá lớn", async () => {
    const dir = mkdtempSync(path.join(os.tmpdir(), "taki-iso-"));
    const spin = path.join(dir, "spin.mjs");
    writeFileSync(spin, "import { parentPort } from 'node:worker_threads'; parentPort.once('message', () => { for (;;) {} });");
    const hog = path.join(dir, "hog.mjs");
    writeFileSync(hog, "import { parentPort } from 'node:worker_threads'; parentPort.once('message', () => { const a = []; for (;;) a.push(new Array(1e5).fill(Math.random())); });");
    expect(await errOf(runIsolated(spin, new Uint8Array(4), "a.doc", { timeoutMs: 500 }))).toMatchObject({ detail: "legacy.timeout" });
    expect(await errOf(runIsolated(hog, new Uint8Array(4), "a.doc", { heapMb: 64, timeoutMs: 30000 }))).toMatchObject({ detail: "legacy.tooLarge" });
  }, 60000);
});
