import { readFileSync } from "node:fs";
import path from "node:path";
import { gunzipSync } from "node:zlib";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { TakiError } from "@taki/core";
import { sniff } from "@taki/zip-gate";
import { Cfb, convertLegacy, convertOfFormula, inspectLegacy, legacyKindFromName } from "../src/index";
import { CfbError } from "../src/cfb";

const FX = path.join(__dirname, "fixtures");
const fx = (n: string) => new Uint8Array(n.endsWith(".gz") ? gunzipSync(readFileSync(path.join(FX, n))) : readFileSync(path.join(FX, n)));
const zipText = async (bytes: Uint8Array, part: string) => (await JSZip.loadAsync(bytes)).file(part)!.async("string");
const errOf = async (p: Promise<unknown>) => {
  try {
    await p;
  } catch (e) {
    return e;
  }
  return null;
};

/** Offset tệp của luồng ở cấp gốc (luồng ≥ 4096 byte nằm trong sector thường 512 byte). */
function streamOffset(bytes: Uint8Array, name: string): number {
  const c = new Cfb(bytes);
  const e = c.find(name)!;
  expect(e.size).toBeGreaterThanOrEqual(4096);
  return (e.start + 1) * 512;
}

describe("nhận diện tệp cũ/ODF", () => {
  it("nhận đúng loại theo nội dung, kể cả khi đuôi sai", async () => {
    expect((await inspectLegacy(fx("bao-gia.doc"), "a.doc")).kind).toBe("doc");
    expect((await inspectLegacy(fx("thu-chi.xls"), "a.xls")).kind).toBe("xls");
    expect((await inspectLegacy(fx("ke-hoach.ppt.gz"), "a.ppt")).kind).toBe("ppt");
    expect((await inspectLegacy(fx("bao-gia.odt"), "a.odt")).kind).toBe("odt");
    expect((await inspectLegacy(fx("thu-chi.ods"), "a.ods")).kind).toBe("ods");
    expect((await inspectLegacy(fx("bao-cao-tuan.odp"), "a.odp")).kind).toBe("odp");
    // XLS bị đổi đuôi thành .doc → vẫn đọc như bảng tính.
    const r = await convertLegacy(fx("thu-chi.xls"), "doi-duoi.doc");
    expect(r.format).toBe("xlsx");
  });
  it("tệp có mật khẩu: DOC (cờ fEncrypted), XLS (FILEPASS), ODF (manifest) → báo mật khẩu, không chuyển", async () => {
    const doc = fx("bao-gia.doc").slice();
    doc[streamOffset(doc, "WordDocument") + 0x0b] |= 0x01;
    expect(await inspectLegacy(doc, "x.doc")).toMatchObject({ encrypted: true, problem: "legacy.encrypted" });
    // Cờ fEncrypted bật nhưng không có tiêu đề mã hóa thật trong luồng bảng → tệp hỏng (không treo, không hỏi mật khẩu vô ích).
    expect(await errOf(convertLegacy(doc, "x.doc"))).toMatchObject({ code: "INVALID_FILE", detail: "legacy.corrupt" });

    const xls = fx("thu-chi.xls").slice();
    const off = streamOffset(xls, "Workbook");
    const bofLen = xls[off + 2] | (xls[off + 3] << 8);
    xls[off + 4 + bofLen] = 0x2f; // bản ghi thứ hai → FILEPASS
    xls[off + 4 + bofLen + 1] = 0x00;
    expect((await inspectLegacy(xls, "x.xls")).encrypted).toBe(true);

    const z = await JSZip.loadAsync(fx("bao-gia.odt"));
    const man = await z.file("META-INF/manifest.xml")!.async("string");
    const injected = man.replace(/(<manifest:file-entry[^>]*manifest:full-path="content.xml"[^>]*?)\s*\/>/, '$1><manifest:encryption-data manifest:checksum-type="SHA1/1K" manifest:checksum="x"/></manifest:file-entry>');
    expect(injected).not.toBe(man);
    z.file("META-INF/manifest.xml", injected);
    const enc = new Uint8Array(await z.generateAsync({ type: "uint8array" }));
    expect(await errOf(convertLegacy(enc, "x.odt"))).toMatchObject({ code: "PASSWORD_REQUIRED" });
  });
  it("RTF và tệp rác báo lý do rõ, không ném lỗi lạ", async () => {
    expect((await inspectLegacy(new TextEncoder().encode("{\\rtf1\\ansi Xin chào}"), "a.rtf")).problem).toBe("legacy.rtf");
    const junk = new Uint8Array(5000).map((_, i) => (i * 7919) & 0xff);
    const e = await errOf(convertLegacy(junk, "a.doc"));
    expect(e).toBeInstanceOf(TakiError);
    expect((e as TakiError).detail).toBe("legacy.corrupt");
  });
  it("legacyKindFromName", () => {
    expect(legacyKindFromName("C:\\x\\Bao cao.XLT")).toBe("xls");
    expect(legacyKindFromName("a.ott")).toBe("odt");
    expect(legacyKindFromName("a.docx")).toBeNull();
  });
});

describe("chuyển đổi", () => {
  it("DOC → DOCX: chữ tiếng Việt nguyên vẹn, bảng dựng lại đúng hàng (kể cả hàng có ô gộp)", async () => {
    const r = await convertLegacy(fx("bao-gia.doc"), "bao-gia.doc");
    expect(r.format).toBe("docx");
    expect((await sniff(r.bytes, "x.docx")).status).toBe("editable");
    const xml = await zipText(r.bytes, "word/document.xml");
    expect(xml).toContain("Máy tính xách tay văn phòng");
    expect(xml).toContain("Điều kiện thanh toán: chuyển khoản trong 07 ngày");
    expect((xml.match(/<w:tr[ >]/g) ?? []).length).toBe(7);
    expect(xml).toContain("Tổng thanh toán");
    expect(r.fonts).toContain("Times New Roman");
    // Định dạng không cần LibreOffice: ảnh nội dòng (PICF), đậm, căn lề, cỡ chữ, màu, độ rộng cột, ô gộp ngang.
    const z = await JSZip.loadAsync(r.bytes);
    expect(Object.keys(z.files).some((n) => /^word\/media\/.+\.png$/.test(n))).toBe(true);
    expect(r.notes.join(" ")).not.toContain("ảnh/đối tượng nhúng");
    expect(xml).toMatch(/<w:b\/>/);
    expect(xml).toMatch(/<w:jc w:val="center"\/>/);
    expect(xml).toMatch(/<w:jc w:val="(right|end)"\/>/);
    expect(xml).toMatch(/<w:sz w:val="36"\/>/);
    expect(xml).toMatch(/w:ascii="Times New Roman"/);
    expect(xml).toMatch(/<w:color w:val="1F5FD1"\/>/);
    expect(xml).toMatch(/<w:gridCol w:w="1512"\/>/);
    expect(xml).toMatch(/<w:gridSpan w:val="\d"\/>/);
  });
  it("ODT → DOCX: đậm, căn giữa, bảng có ô gộp, ảnh", async () => {
    const r = await convertLegacy(fx("bao-gia.odt"), "bao-gia.odt");
    const z = await JSZip.loadAsync(r.bytes);
    const xml = await z.file("word/document.xml")!.async("string");
    expect(xml).toContain("BÁO GIÁ");
    expect(xml).toMatch(/<w:jc w:val="center"\/>/);
    expect(xml).toMatch(/<w:b\/>|<w:b w:val="true"\/>/);
    expect(xml).toMatch(/<w:gridSpan w:val="5"\/>/);
    expect(Object.keys(z.files).some((n) => n.startsWith("word/media/"))).toBe(true);
  });
  for (const src of ["thu-chi.xls", "thu-chi.ods"]) {
    it(`${src} → XLSX: giá trị, ngày, công thức (kể cả công thức dùng chung), ô gộp, độ rộng cột`, async () => {
      const r = await convertLegacy(fx(src), src);
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(Buffer.from(r.bytes) as never);
      const ws = wb.worksheets[0];
      expect(ws.name).toBe("Thu chi tháng");
      expect(ws.getCell("A1").value).toBe("THU CHI");
      expect(ws.getCell("A1").font?.bold).toBe(true);
      const d = ws.getCell("A11");
      expect(d.numFmt).toBe("dd/mm/yyyy");
      expect(d.value instanceof Date ? d.value.toISOString().slice(0, 10) : d.value).toBe("2026-01-02");
      expect(ws.getCell("B7").value).toMatchObject({ formula: "SUM(C11:C16)", result: 85000000 });
      expect(ws.getCell("E12").value).toMatchObject({ formula: "E11+C12-D12", result: 38000000 });
      expect(ws.getCell("C11").numFmt).toMatch(/#,##0/);
      expect((ws as unknown as { _merges: Record<string, unknown> })._merges).toHaveProperty("A1");
      expect(ws.getColumn(2).width).toBeGreaterThan(25);
      expect(r.notes.join(" ")).not.toMatch(/công thức .* chưa dịch được/);
    });
  }
  it("ODP → PPTX: cỡ 16:9, hộp chữ, ảnh", async () => {
    const r = await convertLegacy(fx("bao-cao-tuan.odp"), "bao-cao-tuan.odp");
    const z = await JSZip.loadAsync(r.bytes);
    const pres = await z.file("ppt/presentation.xml")!.async("string");
    const cx = Number(/<p:sldSz cx="(\d+)" cy="(\d+)"/.exec(pres)![1]);
    const cy = Number(/<p:sldSz cx="(\d+)" cy="(\d+)"/.exec(pres)![2]);
    expect(Math.round((cx / cy) * 100) / 100).toBe(1.78);
    const slides = Object.keys(z.files).filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n));
    expect(slides.length).toBe(4);
    expect(await z.file("ppt/slides/slide2.xml")!.async("string")).toContain("Kết quả công việc");
    expect(Object.keys(z.files).some((n) => n.startsWith("ppt/media/"))).toBe(true);
  });
  it("PPT → PPTX: đúng thứ tự slide, tiêu đề, gạch đầu dòng, ghi chú", async () => {
    const r = await convertLegacy(fx("ke-hoach.ppt.gz"), "ke-hoach.ppt");
    const z = await JSZip.loadAsync(r.bytes);
    const s1 = await z.file("ppt/slides/slide1.xml")!.async("string");
    const s2 = await z.file("ppt/slides/slide2.xml")!.async("string");
    expect(s1).toContain("Kế hoạch quý I — Công ty Ví Dụ");
    expect(s1).toContain("Doanh thu mục tiêu: 1.250.000.000 ₫");
    expect(s2).toContain("Rủi ro và đề xuất");
    const notes = Object.keys(z.files).filter((n) => /^ppt\/notesSlides\/notesSlide\d+\.xml$/.test(n));
    const all = (await Promise.all(notes.map((n) => z.file(n)!.async("string")))).join("");
    expect(all).toContain("nhấn mạnh mục tiêu doanh thu");
  });
  it("PPT → PPTX: vị trí khung, định dạng chữ, hình tô màu, ảnh, màu nền (không cần LibreOffice)", async () => {
    const r = await convertLegacy(fx("dinh-dang.ppt.gz"), "dinh-dang.ppt");
    expect(r.engine).toBe("builtin");
    const z = await JSZip.loadAsync(r.bytes);
    const s1 = await z.file("ppt/slides/slide1.xml")!.async("string");
    const s2 = await z.file("ppt/slides/slide2.xml")!.async("string");
    // Màu nền slide 1, tiêu đề đỏ đậm 40 pt căn giữa.
    expect(s1).toMatch(/<p:bg>.*FFF4D6/s);
    expect(s1).toMatch(/<a:rPr[^>]*sz="4000"[^>]*b="1"[^>]*>.*?C00000.*?Kế hoạch quý Một/s);
    expect(s1).toMatch(/algn="ctr"/);
    // Run nghiêng màu xanh, gạch chân, gạch đầu dòng, phông Times New Roman.
    expect(s1).toMatch(/i="1"[^>]*>.*?1F5FD1.*?tăng trưởng 15%/s);
    expect(s1).toMatch(/u="sng"/);
    expect(s1).toMatch(/<a:buChar/);
    expect(s1).toContain('typeface="Times New Roman"');
    // Hình chữ nhật xanh lá; ảnh PNG đúng vị trí (0,6 in; 4,2 in).
    expect(s1).toMatch(/2E7D32/);
    expect(Object.keys(z.files).some((n) => /^ppt\/media\/.+\.png$/.test(n))).toBe(true);
    expect(s1).toMatch(/<a:off x="549275" y="3840163"\/>|<a:off x="5492\d\d" y="38\d{5}"\/>/);
    // Slide 2: khung chữ tô 333399, chữ trắng; khung căn phải.
    expect(s2).toMatch(/333399/);
    expect(s2).toMatch(/FFFFFF.*Trang hai/s);
    expect(s2).toMatch(/algn="r"/);
    expect(r.notes.join(" ")).not.toMatch(/không đọc được bố cục/);
  });
  it("DOCM → DOCX: gỡ macro, giữ nguyên nội dung", async () => {
    const z = await JSZip.loadAsync(readFileSync(path.join(__dirname, "../../../taki/templates/bao-gia.docx")));
    let ct = await z.file("[Content_Types].xml")!.async("string");
    ct = ct
      .replace("application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml", "application/vnd.ms-word.document.macroEnabled.main+xml")
      .replace("<Types ", '<Types ').replace("</Types>", '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>');
    z.file("[Content_Types].xml", ct);
    z.file("word/vbaProject.bin", new Uint8Array([0xd0, 0xcf, 1, 2, 3]));
    const rels = await z.file("word/_rels/document.xml.rels")!.async("string");
    z.file("word/_rels/document.xml.rels", rels.replace("</Relationships>", '<Relationship Id="rIdVba" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>'));
    const docm = new Uint8Array(await z.generateAsync({ type: "uint8array" }));
    expect((await sniff(docm, "a.docm")).status).toBe("needsConversion");
    const r = await convertLegacy(docm, "a.docm");
    const out = await JSZip.loadAsync(r.bytes);
    expect(out.file("word/vbaProject.bin")).toBeNull();
    expect(await out.file("[Content_Types].xml")!.async("string")).not.toMatch(/macroEnabled|vbaProject/);
    expect(await out.file("word/_rels/document.xml.rels")!.async("string")).not.toContain("vbaProject");
    expect(await out.file("word/document.xml")!.async("string")).toBe(await z.file("word/document.xml")!.async("string"));
    expect(r.notes.join(" ")).toContain("Macro VBA đã được gỡ");
  });
  it("phông cũ TCVN3/VNI được báo để chuyển mã", async () => {
    const z = await JSZip.loadAsync(fx("bao-gia.odt"));
    const c = await z.file("content.xml")!.async("string");
    z.file("content.xml", c.replace("<office:font-face-decls>", '<office:font-face-decls><style:font-face style:name=".VnTime" svg:font-family=".VnTime"/>'));
    const r = await convertLegacy(new Uint8Array(await z.generateAsync({ type: "uint8array" })), "x.odt");
    expect(r.legacyVnFonts).toEqual([".VnTime"]);
    expect(r.notes.join(" ")).toContain("Công cụ tiếng Việt");
  });
});

describe("an toàn với đầu vào xấu", () => {
  it("ODF zip bomb bị chặn", async () => {
    const z = new JSZip();
    z.file("mimetype", "application/vnd.oasis.opendocument.text", { compression: "STORE" });
    z.file("content.xml", "<x>" + "0".repeat(30 * 1024 * 1024) + "</x>", { compression: "DEFLATE" });
    const bytes = new Uint8Array(await z.generateAsync({ type: "uint8array", compression: "DEFLATE" }));
    const e = await errOf(convertLegacy(bytes, "bom.odt"));
    expect(e).toBeInstanceOf(TakiError);
  });
  it("XML có DOCTYPE/ENTITY (billion laughs) bị từ chối", async () => {
    const z = await JSZip.loadAsync(fx("bao-gia.odt"));
    z.file("content.xml", '<?xml version="1.0"?><!DOCTYPE x [<!ENTITY a "aaaaaaaaaa"><!ENTITY b "&a;&a;&a;&a;&a;">]><office:document-content><office:body><office:text><text:p>&b;</text:p></office:text></office:body></office:document-content>');
    const e = await errOf(convertLegacy(new Uint8Array(await z.generateAsync({ type: "uint8array" })), "x.odt"));
    expect(e).toMatchObject({ code: "INVALID_FILE" });
  });
  it("ODS lặp hàng khổng lồ bị giới hạn (không treo, chỉ giữ một phần và báo)", async () => {
    const z = await JSZip.loadAsync(fx("thu-chi.ods"));
    z.file(
      "content.xml",
      '<?xml version="1.0"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"><office:body><office:spreadsheet><table:table table:name="A"><table:table-row table:number-rows-repeated="1048576"><table:table-cell table:number-columns-repeated="3" office:value-type="float" office:value="1"/></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>',
    );
    const t0 = Date.now();
    const r = await convertLegacy(new Uint8Array(await z.generateAsync({ type: "uint8array" })), "x.ods");
    expect(r.notes.join(" ")).toContain("lặp lại quá nhiều lần");
    expect(Date.now() - t0).toBeLessThan(20000);
  });
  it("tệp bị cắt ngắn và tệp bị đảo byte ngẫu nhiên: chỉ ném TakiError, không treo", async () => {
    for (const [name, data] of [
      ["bao-gia.doc", fx("bao-gia.doc")],
      ["thu-chi.xls", fx("thu-chi.xls")],
      ["ke-hoach.ppt", fx("ke-hoach.ppt.gz")],
    ] as const) {
      const cut = data.slice(0, Math.floor(data.length / 2));
      const e = await errOf(convertLegacy(cut, name));
      if (e) expect(e).toBeInstanceOf(TakiError);
      let seed = 12345;
      const rnd = () => ((seed = (seed * 1103515245 + 12345) & 0x7fffffff) / 0x7fffffff);
      for (let k = 0; k < 25; k++) {
        const m = data.slice();
        for (let j = 0; j < 40; j++) m[Math.floor(rnd() * m.length)] = Math.floor(rnd() * 256);
        const err = await errOf(convertLegacy(m, name));
        if (err) expect(err).toBeInstanceOf(TakiError);
      }
    }
  }, 60000);
  it("CFB: vòng lặp trong FAT và sector ngoài phạm vi bị phát hiện", () => {
    const b = fx("bao-gia.doc").slice();
    // Trỏ sector thư mục ra ngoài tệp.
    new DataView(b.buffer).setUint32(0x30, 0x00ffffff, true);
    expect(() => new Cfb(b)).toThrow(CfbError);
    expect(() => new Cfb(new Uint8Array(100))).toThrow(CfbError);
  });
});

describe("công thức OpenFormula → Excel", () => {
  it.each([
    ["of:=SUM([.A1:.B5])", "SUM(A1:B5)"],
    ["of:=[.A1]+[$'Bảng 2'.$B$3]", "A1+'Bảng 2'!$B$3"],
    ["of:=IF([.A1]>0;\"có; không\";\"[.x]\")", 'IF(A1>0,"có; không","[.x]")'],
    ["of:=[$Sheet2.A1:.B2]", "Sheet2!A1:B2"],
    ["of:=VLOOKUP([.A2];[$Data.A1:.C9];2;0)", "VLOOKUP(A2,Data!A1:C9,2,0)"],
  ])("%s", (inp, out) => expect(convertOfFormula(inp)).toBe(out));
  it("tham chiếu tệp ngoài → không dịch (giữ giá trị)", () => {
    expect(convertOfFormula("of:=['file:///x.ods'#$Sheet1.A1]")).toBeNull();
  });
});
