// Hồi quy cho các lỗi do review phát hiện (chuyển bảng mã). Dữ liệu hư cấu.
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { convertDocxText, convertLegacy, convertLegacySegments, convertXlsxText, detectEncoding, previewDocx, toTcvn3, toViqr, toVni } from "../src";
import { UNICODE_CORPUS } from "./unicode-corpus";

describe("Unicode có dấu Latin-1 không bị nhận nhầm là bảng mã cũ", () => {
  it("bộ câu đủ lớn", () => expect(UNICODE_CORPUS.length).toBeGreaterThanOrEqual(200));
  it.each(UNICODE_CORPUS)("%s → unicode, chuyển = giữ nguyên", (s) => {
    expect(detectEncoding(s).encoding).toBe("unicode");
    expect(convertLegacy(s, "viqr")).toBe(s);
    expect(convertLegacy(s, "nfd")).toBe(s);
  });
  it("văn bản bảng mã cũ thật vẫn nhận đúng", () => {
    const s = "Cộng hòa xã hội chủ nghĩa Việt Nam";
    expect(detectEncoding(toTcvn3(s)).encoding).toBe("tcvn3");
    expect(detectEncoding(toVni(s)).encoding).toBe("vni");
    expect(detectEncoding(toViqr(s)).encoding).toBe("viqr");
  });
});

describe("VIQR: dấu câu cuối từ", () => {
  it.each(["What? No.", "He said: go. Then he left.", "Is it ok? yes. a. b.", "email me at a.b@c.com", "file.txt", "Version 2.0 ready."])("không đổi văn bản không phải VIQR: %s", (s) => {
    expect(convertLegacy(s, "viqr")).toBe(s);
  });
  it.each(["ở Hà Nội", "Tôi ở Huế", "Vui vẻ. Tạm biệt", "Cộng hòa xã hội chủ nghĩa Việt Nam"])("khứ hồi %s", (s) => {
    expect(convertLegacy(toViqr(s), "viqr")).toBe(s);
  });
});

describe("chuyển nhiều run trong một đoạn", () => {
  it("convertLegacySegments chia lại đúng ranh giới", () => {
    expect(convertLegacySegments(["Vie", "ät Nam"], "vni")).toEqual(["Việ", "t Nam"]);
    expect(convertLegacySegments(["Vie^", ".t Nam"], "viqr")).toEqual(["Việ", "t Nam"]);
    expect(convertLegacySegments(["Vie^.t", " Nam"], "viqr")).toEqual(["Việt", " Nam"]);
    const t = toTcvn3("Cộng hòa");
    expect(convertLegacySegments([t.slice(0, 2), t.slice(2)], "tcvn3").join("")).toBe("Cộng hòa");
  });
});

const NS = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"`;
async function mkDocx(body: string, styles?: string) {
  const z = new JSZip();
  z.file("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`);
  z.file("_rels/.rels", `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`);
  z.file("word/document.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${body}</w:body></w:document>`);
  if (styles) z.file("word/styles.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles ${NS}>${styles}</w:styles>`);
  return z.generateAsync({ type: "uint8array" });
}
const docXml = async (b: Uint8Array) => (await JSZip.loadAsync(b)).file("word/document.xml")!.async("string");
const F = (f: string, extra = "") => `<w:rPr><w:rFonts w:ascii="${f}" w:hAnsi="${f}"/>${extra}</w:rPr>`;

describe("DOCX", () => {
  it("VNI tách run: dấu ở run sau vẫn ghép đúng", async () => {
    const d = await mkDocx(`<w:p><w:r>${F("VNI-Times")}<w:t>Vie</w:t></w:r><w:r>${F("VNI-Times", "<w:b/>")}<w:t xml:space="preserve">ät Nam</w:t></w:r></w:p>`);
    expect((await previewDocx(d, "vni"))[0].after).toBe("Việt Nam");
    const xml = await docXml(await convertDocxText(d, "vni"));
    expect(xml).toContain("<w:t>Việ</w:t>");
    expect(xml).toContain(`<w:t xml:space="preserve">t Nam</w:t>`);
    expect(xml).toContain("<w:b/>");
  });
  it("VIQR tách run", async () => {
    const d = await mkDocx(`<w:p><w:r><w:t>Vie^</w:t></w:r><w:r><w:t xml:space="preserve">.t Nam</w:t></w:r></w:p>`);
    expect((await previewDocx(d, "viqr"))[0].after).toBe("Việt Nam");
  });
  it("phông lấy từ kiểu ký tự w:rStyle", async () => {
    const styles = `<w:style w:type="character" w:styleId="VnChu"><w:name w:val="Vn chu"/><w:rPr><w:rFonts w:ascii=".VnTime" w:hAnsi=".VnTime"/></w:rPr></w:style>`;
    const body = `<w:p><w:r><w:rPr><w:rStyle w:val="VnChu"/></w:rPr><w:t>${toTcvn3("Cộng hòa")}</w:t></w:r></w:p><w:p><w:r><w:t>Tôi là Hà</w:t></w:r></w:p>`;
    const d = await mkDocx(body, styles);
    const rows = await previewDocx(d, "tcvn3");
    expect(rows.map((r) => r.after)).toEqual(["Cộng hòa", "Tôi là Hà"]);
    const xml = await docXml(await convertDocxText(d, "tcvn3"));
    // rFonts đặt sau rStyle (đúng thứ tự schema)
    expect(xml).toMatch(/<w:rStyle w:val="VnChu"\/><w:rFonts w:ascii="Times New Roman"/);
  });
  it("rPr có w:rPrChange lồng w:rPr: đọc/ghi phông hiện hành, giữ nguyên phần cũ", async () => {
    const rpr = `<w:rPr><w:rFonts w:ascii=".VnTime" w:hAnsi=".VnTime"/><w:rPrChange w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr></w:rPrChange></w:rPr>`;
    const d = await mkDocx(`<w:p><w:r>${rpr}<w:t>${toTcvn3("Việt Nam")}</w:t></w:r></w:p>`);
    expect((await previewDocx(d, "tcvn3"))[0].after).toBe("Việt Nam");
    const xml = await docXml(await convertDocxText(d, "tcvn3"));
    expect(xml).toContain(`<w:rPrChange w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr></w:rPrChange></w:rPr>`);
    expect(xml).toMatch(/<w:rPr><w:rFonts w:ascii="Times New Roman"[^>]*\/><w:rPrChange/);
    expect(xml).toContain("<w:t>Việt Nam</w:t>");
  });
});

describe("XLSX: chuỗi dữ liệu có $& $' không bị hiểu là mẫu thay thế", () => {
  it("giữ nguyên ký tự $", async () => {
    const z = new JSZip();
    z.file("xl/sharedStrings.xml", `<sst><si><t>${toTcvn3("Giá")} US$$ and $' end $&amp;</t></si></sst>`);
    z.file("xl/worksheets/sheet1.xml", `<worksheet><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData></worksheet>`);
    const out = await convertXlsxText(await z.generateAsync({ type: "uint8array" }), "tcvn3");
    expect(await (await JSZip.loadAsync(out)).file("xl/sharedStrings.xml")!.async("string")).toBe(`<sst><si><t>Giá US$$ and $' end $&amp;</t></si></sst>`);
  });
});
