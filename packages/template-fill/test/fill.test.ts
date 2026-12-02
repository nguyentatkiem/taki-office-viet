import { execFileSync } from "node:child_process";
import { createHash } from "node:crypto";
import { mkdtempSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { deflateSync } from "node:zlib";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { fillDocx, fillPptx, fillXlsx, listPlaceholders, previewHtml, validate, type FieldDef } from "../src/index";

const TPL = path.resolve(__dirname, "../../../taki/templates");
const manifest = JSON.parse(readFileSync(path.join(TPL, "manifest.json"), "utf8")) as { templates: { id: string; file: string; fields: FieldDef[]; previewTemplate: string }[] };
const tpl = (id: string) => manifest.templates.find((t) => t.id === id)!;
const read = (f: string) => new Uint8Array(readFileSync(path.join(TPL, f)));
const sha = (b: Uint8Array) => createHash("sha256").update(b).digest("hex");

function png(w: number, h: number, rgb: [number, number, number]): Uint8Array {
  const crcT = (buf: Buffer) => {
    let c = 0xffffffff;
    for (const x of buf) {
      c ^= x;
      for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
    return (c ^ 0xffffffff) >>> 0;
  };
  const chunk = (type: string, data: Buffer) => {
    const len = Buffer.alloc(4);
    len.writeUInt32BE(data.length);
    const td = Buffer.concat([Buffer.from(type), data]);
    const crc = Buffer.alloc(4);
    crc.writeUInt32BE(crcT(td));
    return Buffer.concat([len, td, crc]);
  };
  const raw = Buffer.alloc((w * 3 + 1) * h);
  for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) raw.set(rgb, y * (w * 3 + 1) + 1 + x * 3);
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(w, 0);
  ihdr.writeUInt32BE(h, 4);
  ihdr[8] = 8;
  ihdr[9] = 2;
  return new Uint8Array(Buffer.concat([Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]), chunk("IHDR", ihdr), chunk("IDAT", deflateSync(raw)), chunk("IEND", Buffer.alloc(0))]));
}

const hasSoffice = (() => {
  try {
    execFileSync("soffice", ["--version"], { stdio: "ignore" });
    return true;
  } catch {
    return false;
  }
})();
function libreText(bytes: Uint8Array, ext: string): string {
  const dir = mkdtempSync(path.join(os.tmpdir(), "tf-lo-"));
  const f = path.join(dir, `in.${ext}`);
  writeFileSync(f, bytes);
  execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${dir}/p`, "--convert-to", "pdf", "--outdir", dir, f], { stdio: "ignore", timeout: 120000 });
  const pdf = readdirSync(dir).find((n) => n.endsWith(".pdf"))!;
  return execFileSync("pdftotext", [path.join(dir, pdf), "-"]).toString();
}

const VALUES = {
  "company.name": "Công ty TNHH Minh An & Cộng sự <MA> \"Q\"",
  "company.taxCode": "0100123456",
  "company.address": "Số 28 Duy Tân, Cầu Giấy, Hà Nội",
  "company.phone": "024 3762 6688",
  "company.email": "lienhe@minhan.example",
  "company.signer": "Trần Thị Bình",
  "company.signerTitle": "Giám đốc",
  "doc.number": "BG-2026-0012",
  "doc.date": "14/03/2026",
  "doc.validUntil": "31/03/2026",
  "doc.subject": "Phần mềm văn phòng",
  "customer.name": "Công ty Cổ phần Minh Phát",
  "report.month": "03/2026",
  "report.openingBalance": "10.000.000",
  "report.week": "Tuần 11/2026",
  "report.department": "Phòng Kinh doanh",
};

async function docxWith(bodyXml: string): Promise<Uint8Array> {
  const z = new JSZip();
  z.file("[Content_Types].xml", '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  z.file("_rels/.rels", '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  z.file("word/document.xml", `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${bodyXml}</w:body></w:document>`);
  return z.generateAsync({ type: "uint8array" });
}
async function docText(bytes: Uint8Array) {
  return (await (await JSZip.loadAsync(bytes)).file("word/document.xml")!.async("string"));
}

describe("DOCX", () => {
  it("placeholder bị Word tách nhiều run vẫn được thay, giữ định dạng run đầu, escape ký tự đặc biệt", async () => {
    const src = await docxWith('<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Kính gửi {{cus</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>tomer.</w:t></w:r><w:r><w:t>name}} nhé</w:t></w:r></w:p>');
    const out = await fillDocx(src, { "customer.name": 'A & B <C> "Đà Nẵng"' });
    const xml = await docText(out);
    expect(xml).toContain("<w:b/></w:rPr><w:t xml:space=\"preserve\">Kính gửi A &amp; B &lt;C&gt; &quot;Đà Nẵng&quot;</w:t>");
    expect(xml).toContain("<w:t xml:space=\"preserve\"> nhé</w:t>");
    expect(xml).not.toContain("{{");
    expect(xml).not.toContain("tomer.");
  });

  it("nhiều placeholder trong một đoạn, xuống dòng thành w:br, thiếu giá trị → rỗng hoặc giữ", async () => {
    const src = await docxWith("<w:p><w:r><w:t>{{a}}-{{b}}-{{c}}</w:t></w:r></w:p>");
    const xml = await docText(await fillDocx(src, { a: "1\n2", c: "3" }));
    expect(xml).toMatch(/<w:t[^>]*>1<\/w:t><w:br\/><w:t[^>]*>2--3<\/w:t>/);
    const kept = await docText(await fillDocx(src, { a: "x" }, {}, { missing: "keep" }));
    expect(kept).toContain("x-{{b}}-{{c}}");
  });

  it("mẫu Báo giá: điền đủ, thay logo, mẫu gốc không đổi, LibreOffice đọc được", async () => {
    const src = read("bao-gia.docx");
    const before = sha(src);
    const keys = await listPlaceholders(src, "docx");
    expect(keys).toEqual(expect.arrayContaining(["company.name", "company.logo", "doc.validUntil", "customer.name"]));
    const logo = png(400, 100, [30, 90, 200]);
    const out = await fillDocx(src, VALUES, { "company.logo": { bytes: logo, mime: "image/png" } });
    expect(sha(src)).toBe(before);
    expect(sha(read("bao-gia.docx"))).toBe(before);
    const zip = await JSZip.loadAsync(out);
    const xml = await zip.file("word/document.xml")!.async("string");
    expect(xml).not.toMatch(/\{\{/);
    expect(Object.keys(zip.files).some((n) => /^word\/media\/taki-logo-1\.png$/.test(n))).toBe(true);
    const rels = await zip.file("word/_rels/document.xml.rels")!.async("string");
    expect(rels).toContain('Target="media/taki-logo-1.png"');
    // Khung 150×50 px, ảnh 4:1 → rộng giữ, cao giảm theo tỉ lệ
    const m = /<wp:extent cx="(\d+)" cy="(\d+)"/.exec(xml)!;
    expect(Math.round(Number(m[1]) / Number(m[2]))).toBe(4);
    if (hasSoffice) {
      const txt = libreText(out, "docx");
      expect(txt).toContain("Công ty TNHH Minh An & Cộng sự <MA>");
      expect(txt).toContain("0100123456");
      expect(txt).toContain("31/03/2026");
      expect(txt).toContain("Trần Thị Bình");
    }
  }, 120000);

  it("không có logo → xóa ảnh giữ chỗ", async () => {
    const out = await fillDocx(read("bao-gia.docx"), VALUES);
    const xml = await docText(out);
    expect(xml).not.toContain("<w:drawing>");
    expect(xml).not.toContain("{{company.logo}}");
  });
});

describe("XLSX", () => {
  it("MST giữ chuỗi có số 0 đầu, ngày thành ngày, số thành số, nội suy vẫn là chuỗi", async () => {
    const src = read("thu-chi.xlsx");
    const before = sha(src);
    const out = await fillXlsx(src, { ...VALUES, "company.taxCode": "0100123456" }, { fields: tpl("thu-chi").fields });
    expect(sha(src)).toBe(before);
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(Buffer.from(out) as unknown as ArrayBuffer);
    const ws = wb.worksheets[0];
    expect(ws.getCell("B3").value).toBe("0100123456");
    const d = ws.getCell("B4").value as Date;
    expect(d instanceof Date).toBe(true);
    expect(d.toISOString().slice(0, 10)).toBe("2026-03-14");
    expect(ws.getCell("B4").numFmt).toBe("dd/mm/yyyy");
    expect(ws.getCell("B6").value).toBe(10000000);
    expect(ws.getCell("A2").value).toBe(VALUES["company.name"]);
    expect(ws.getCell("E3").value).toBe("03/2026");
    const xml = await (await JSZip.loadAsync(out)).file("xl/workbook.xml")!.async("string");
    expect(xml).toContain('fullCalcOnLoad="1"');
    if (hasSoffice) {
      const txt = libreText(out, "xlsx");
      expect(txt).toContain("0100123456");
      expect(txt).toContain("14/03/2026");
    }
  }, 120000);

  it("số không bắt buộc để trống → ô trống, không để lại placeholder", async () => {
    const out = await fillXlsx(read("thu-chi.xlsx"), { ...VALUES, "report.openingBalance": "" }, { fields: tpl("thu-chi").fields });
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(Buffer.from(out) as unknown as ArrayBuffer);
    expect(wb.worksheets[0].getCell("B6").value).toBeNull();
  });
});

describe("PPTX", () => {
  it("điền chữ và logo, LibreOffice đọc được", async () => {
    const src = read("bao-cao-tuan.pptx");
    const before = sha(src);
    const logo = png(100, 100, [200, 60, 30]);
    const out = await fillPptx(src, VALUES, { "company.logo": { bytes: logo, mime: "image/png" } });
    expect(sha(src)).toBe(before);
    const zip = await JSZip.loadAsync(out);
    const s1 = await zip.file("ppt/slides/slide1.xml")!.async("string");
    expect(s1).not.toContain("{{");
    expect(s1).toContain('name="Logo"');
    expect(Object.keys(zip.files)).toContain("ppt/media/taki-logo-1.png");
    if (hasSoffice) {
      const txt = libreText(out, "pptx");
      expect(txt).toContain("Tuần 11/2026");
      expect(txt).toContain("Phòng Kinh doanh");
      expect(txt).toContain("Trần Thị Bình");
    }
  }, 120000);
});

describe("validate", () => {
  const fields = tpl("bao-gia").fields;
  it("báo thiếu trường bắt buộc và sai định dạng", () => {
    const r = validate({ "company.name": "A", "company.taxCode": "12345", "company.email": "sai", "doc.date": "31/02/2026" }, fields);
    expect(r.missingRequired).toEqual(expect.arrayContaining(["company.address", "doc.number", "doc.validUntil", "customer.name"]));
    expect(r.invalid.map((x) => x.key).sort()).toEqual(["company.email", "company.taxCode", "doc.date"]);
    expect(r.ok).toBe(false);
  });
  it("MST 10 số và dạng chi nhánh 13 ký tự hợp lệ", () => {
    for (const mst of ["0100123456", "0100123456-001"]) expect(validate({ "company.taxCode": mst }, [{ key: "company.taxCode", label: "MST", type: "taxCode", required: true, source: "profile" }]).ok).toBe(true);
  });
});

describe("previewHtml", () => {
  it("đánh dấu ô thiếu, escape giá trị, chèn logo data URI", () => {
    const t = tpl("bao-gia");
    const html = previewHtml(t, { "company.name": "<b>X</b>" }, { "company.logo": { dataUri: "data:image/png;base64,AAAA" } });
    expect(html).toContain("&lt;b&gt;X&lt;/b&gt;");
    expect(html).toContain('<mark class="missing">[Nhập hiệu lực đến]</mark>');
    expect(html).toContain('<img class="logo" alt="Logo" src="data:image/png;base64,AAAA">');
    expect(previewHtml(t, {}, { "company.logo": { dataUri: "javascript:alert(1)" } })).not.toContain("javascript:");
    const final = previewHtml(t, { "company.name": "A" }, {}, { markOptional: false });
    expect(final).not.toContain("[Nhập điện thoại]");
    expect(final).toContain("[Nhập hiệu lực đến]");
  });
});
