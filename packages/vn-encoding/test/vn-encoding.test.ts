import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import {
  convertDocxText,
  convertLegacy,
  convertPlain,
  convertXlsxText,
  detectEncoding,
  fontsUsed,
  isValidVietnameseSyllable,
  previewDocx,
  previewXlsx,
  suspiciousWords,
  toTcvn3,
  toViqr,
  toVni,
} from "../src/index";
import { ALL_LETTERS, SENTENCES, WORDS } from "./corpus";

describe("kho thử", () => {
  it("≥300 từ, phủ 72 chữ có thanh", () => {
    expect(WORDS.length).toBeGreaterThanOrEqual(300);
    expect(ALL_LETTERS).toHaveLength(72);
  });
});

describe("TCVN3", () => {
  it("bảng mã mẫu đã biết", () => {
    expect(convertLegacy("Cæ phÇn Ph¸t triÓn", "tcvn3")).toBe("Cổ phần Phát triển");
    expect(convertLegacy("ViÖt Nam ®éc lËp", "tcvn3")).toBe("Việt Nam độc lập");
    expect(convertLegacy("§Ò xuÊt", "tcvn3")).toBe("Đề xuất");
  });
  it("khứ hồi mọi chữ thường + thanh và chữ HOA không thanh", () => {
    for (const l of ALL_LETTERS) expect(convertLegacy(toTcvn3(l), "tcvn3")).toBe(l);
    for (const l of ["Ă", "Â", "Ê", "Ô", "Ơ", "Ư", "Đ", "đ"]) expect(convertLegacy(toTcvn3(l), "tcvn3")).toBe(l);
  });
  it("khứ hồi kho từ (chữ thường)", () => {
    for (const w of WORDS) {
      const lower = w.toLocaleLowerCase("vi");
      expect(convertLegacy(toTcvn3(lower), "tcvn3")).toBe(lower);
    }
  });
  it("phông H: hiển thị chữ HOA", () => {
    expect(convertLegacy("b¸o c¸o", "tcvn3", { tcvn3Uppercase: true })).toBe("BÁO CÁO");
  });
  it("ký tự cp1252 vùng 0x80–0x9F không bị biến dạng", () => {
    expect(convertLegacy("“Tr©n träng” – 2025", "tcvn3")).toBe("“Trân trọng” – 2025");
  });
});

describe("VNI", () => {
  it("bảng mã mẫu đã biết", () => {
    expect(convertLegacy("Vieät Nam", "vni")).toBe("Việt Nam");
    expect(convertLegacy("Tröôøng ñaïi hoïc", "vni")).toBe("Trường đại học");
    expect(convertLegacy("COÄNG HOØA", "vni")).toBe("CỘNG HÒA");
  });
  it("khứ hồi mọi chữ (thường + HOA) và kho câu", () => {
    for (const l of ALL_LETTERS) {
      expect(convertLegacy(toVni(l), "vni")).toBe(l);
      expect(convertLegacy(toVni(l.toUpperCase()), "vni")).toBe(l.toUpperCase());
    }
    for (const s of SENTENCES) expect(convertLegacy(toVni(s), "vni")).toBe(s);
    for (const w of WORDS) expect(convertLegacy(toVni(w), "vni")).toBe(w);
  });
});

describe("VIQR", () => {
  it("mẫu cơ bản", () => {
    expect(convertLegacy("Vie^.t Nam", "viqr")).toBe("Việt Nam");
    expect(convertLegacy("DDa^y la` tie^'ng Vie^.t", "viqr")).toBe("Đây là tiếng Việt");
    expect(convertLegacy("ddu+o+`ng", "viqr")).toBe("đường");
  });
  it("dấu câu cuối câu không thành dấu thanh; \\ thoát ký tự", () => {
    expect(convertLegacy("To^i ddi ho.c. Ba.n co' kho?e kho^ng?", "viqr")).toBe("Tôi đi học. Bạn có khỏe không?");
    expect(convertLegacy("Ba\\. Xong", "viqr")).toBe("Ba. Xong");
    expect(convertLegacy("ca? nha`", "viqr")).toBe("cả nhà");
  });
  it("khứ hồi kho câu và từ", () => {
    for (const s of SENTENCES) expect(convertLegacy(toViqr(s), "viqr", { viqrStrict: true })).toBe(s);
    for (const w of WORDS) expect(convertLegacy(toViqr(w), "viqr", { viqrStrict: true })).toBe(w);
    // không cần chế độ chặt khi dấu câu đi sau là dấu phẩy
    expect(convertLegacy(toViqr("đề nghị, bản sao"), "viqr")).toBe("đề nghị, bản sao");
  });
});

describe("NFD", () => {
  it("chuẩn hóa về NFC", () => {
    const nfd = "Hà Nội".normalize("NFD");
    expect(convertLegacy(nfd, "nfd")).toBe("Hà Nội");
    expect(detectEncoding(nfd).encoding).toBe("nfd");
  });
});

describe("âm tiết và từ nghi vấn", () => {
  it("âm tiết hợp lệ", () => {
    for (const w of ["Việt", "nghiêng", "khuỷu", "quyển", "giữ", "gì", "đường", "thuyền", "oái", "yêu", "khuya", "ngoằn", "Đ".toLowerCase() + "ể"]) expect(isValidVietnameseSyllable(w), w).toBe(true);
  });
  it("âm tiết sai", () => {
    for (const w of ["Viêtj", "ăê", "ngfh", "hàá", "xyz", "Cæ"]) expect(isValidVietnameseSyllable(w), w).toBe(false);
  });
  it("từ còn rác hoặc sai cấu trúc bị đánh dấu", () => {
    const s = suspiciousWords("Công ty Cæ phÇn và Viêtj Nam");
    expect(s.map((x) => x.word)).toEqual(["Cæ", "phÇn", "Viêtj"]);
    expect(suspiciousWords("Hello world, Việt Nam 2025")).toEqual([]);
  });
});

describe("nhận diện bảng mã", () => {
  const plain = SENTENCES.join("\n");
  it("TCVN3", () => {
    const d = detectEncoding(toTcvn3(plain.toLocaleLowerCase("vi")));
    expect(d.encoding).toBe("tcvn3");
    expect(d.confidence).toBeGreaterThan(0.7);
  });
  it("VNI", () => {
    const d = detectEncoding(toVni(plain));
    expect(d.encoding).toBe("vni");
    expect(d.confidence).toBeGreaterThan(0.7);
  });
  it("VIQR", () => {
    expect(detectEncoding(toViqr(plain)).encoding).toBe("viqr");
  });
  it("Unicode và văn bản không dấu", () => {
    expect(detectEncoding(plain).encoding).toBe("unicode");
    expect(detectEncoding("Hello world, this is English text.").encoding).toBe("unicode");
  });
  it("từng câu ngắn", () => {
    let ok = 0;
    for (const s of SENTENCES) {
      if (detectEncoding(toTcvn3(s.toLocaleLowerCase("vi"))).encoding === "tcvn3") ok++;
      if (detectEncoding(toVni(s)).encoding === "vni") ok++;
    }
    expect(ok / (SENTENCES.length * 2)).toBeGreaterThan(0.85);
  });
});

async function docx(body: string, styles = "") {
  const z = new JSZip();
  z.file("[Content_Types].xml", "<Types/>");
  z.file("word/document.xml", `<?xml version="1.0"?><w:document xmlns:w="w"><w:body>${body}</w:body></w:document>`);
  z.file("word/styles.xml", `<w:styles xmlns:w="w">${styles}</w:styles>`);
  z.file("word/media/image1.png", new Uint8Array([1, 2, 3, 4]));
  z.file("word/header1.xml", `<w:hdr xmlns:w="w"><w:p><w:r><w:rPr><w:rFonts w:ascii=".VnTime" w:hAnsi=".VnTime"/></w:rPr><w:t>${toTcvn3("trường 1")}</w:t></w:r></w:p></w:hdr>`);
  return z.generateAsync({ type: "uint8array" });
}
const r = (text: string, font?: string) =>
  `<w:r>${font ? `<w:rPr><w:b/><w:rFonts w:ascii="${font}" w:hAnsi="${font}"/></w:rPr>` : ""}<w:t xml:space="preserve">${text}</w:t></w:r>`;

describe("DOCX", () => {
  it("chỉ chuyển run phông TCVN3, thay phông, giữ phần khác nguyên byte", async () => {
    const src = await docx(
      `<w:p>${r(toTcvn3("báo cáo &amp;"), ".VnTime")}${r("Unicode giữ nguyên", "Arial")}</w:p><w:p>${r("1.250.000", ".VnTime")}</w:p><w:p>${r(toTcvn3("tiêu đề"), ".VnTimeH")}</w:p>`,
    );
    const rows = await previewDocx(src, "tcvn3");
    expect(rows[0].after).toBe("báo cáo &Unicode giữ nguyên");
    const out = await convertDocxText(src, "tcvn3");
    const z = await JSZip.loadAsync(out);
    const doc = await z.file("word/document.xml")!.async("string");
    expect(doc).toContain(">báo cáo &amp;</w:t>");
    expect(doc).toContain("Unicode giữ nguyên");
    expect(doc).toContain("1.250.000");
    expect(doc).toContain(">TIÊU ĐỀ</w:t>");
    expect(doc).toContain('w:ascii="Times New Roman"');
    expect(doc).toContain("<w:b/>");
    expect(doc).toContain('w:ascii="Arial"');
    const hdr = await z.file("word/header1.xml")!.async("string");
    expect(hdr).toContain(">trường 1<");
    const orig = await JSZip.loadAsync(src);
    expect(await z.file("word/media/image1.png")!.async("uint8array")).toEqual(await orig.file("word/media/image1.png")!.async("uint8array"));
    expect(await z.file("word/styles.xml")!.async("string")).toBe(await orig.file("word/styles.xml")!.async("string"));
  });

  it("run không có rPr thừa kế phông cũ từ docDefaults → chèn phông Unicode", async () => {
    const styles = `<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=".VnTime" w:hAnsi=".VnTime"/></w:rPr></w:rPrDefault></w:docDefaults>`;
    const src = await docx(`<w:p>${r(toTcvn3("cảm ơn"))}</w:p>`, styles);
    const doc = await (await JSZip.loadAsync(await convertDocxText(src, "tcvn3"))).file("word/document.xml")!.async("string");
    expect(doc).toMatch(/<w:r><w:rPr><w:rFonts w:ascii="Times New Roman"[^>]*\/><\/w:rPr><w:t[^>]*>cảm ơn<\/w:t>/);
  });

  it("đoạn không chọn giữ nguyên", async () => {
    const src = await docx(`<w:p>${r(toTcvn3("một"), ".VnTime")}</w:p><w:p>${r(toTcvn3("hai"), ".VnTime")}</w:p>`);
    const doc = await (await JSZip.loadAsync(await convertDocxText(src, "tcvn3", { include: (i) => i === 0 }))).file("word/document.xml")!.async("string");
    expect(doc).toContain(">một<");
    expect(doc).toContain(`>${toTcvn3("hai")}<`);
  });

  it("phông được dùng", async () => {
    const src = await docx(`<w:p>${r("a", ".VnTime")}${r("b", "VNI-Times")}${r("c", "Arial")}${r("d", ".VnArialH")}</w:p>`);
    const f = await fontsUsed(src);
    const by = Object.fromEntries(f.map((x) => [x.name, x]));
    expect(by[".VnTime"].kind).toBe("tcvn3");
    expect(by[".VnTime"].suggestion).toBe("Times New Roman");
    expect(by["VNI-Times"].kind).toBe("vni");
    expect(by["Arial"].kind).toBe("unicode");
    expect(by[".VnArialH"].uppercase).toBe(true);
    expect(by[".VnArialH"].suggestion).toBe("Arial");
  });
});

describe("XLSX", () => {
  it("chuyển sharedStrings + chuỗi nội dòng, giữ số/công thức", async () => {
    const z = new JSZip();
    z.file("xl/sharedStrings.xml", `<sst><si><t>${toTcvn3("doanh thu")}</t></si><si><r><rPr><rFont val=".VnTime"/></rPr><t>${toTcvn3("chi phí")}</t></r></si></sst>`);
    z.file("xl/worksheets/sheet1.xml", `<worksheet><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1"><f>SUM(C1:C2)</f><v>1250000</v></c><c r="C1" t="inlineStr"><is><t>${toTcvn3("ghi chú")}</t></is></c></row></sheetData></worksheet>`);
    z.file("xl/styles.xml", `<styleSheet><fonts><font><name val=".VnTime"/></font></fonts></styleSheet>`);
    const src = await z.generateAsync({ type: "uint8array" });
    const rows = await previewXlsx(src, "tcvn3");
    expect(rows.map((x) => x.after)).toEqual(["doanh thu", "chi phí", "ghi chú"]);
    const out = await JSZip.loadAsync(await convertXlsxText(src, "tcvn3"));
    const sheet = await out.file("xl/worksheets/sheet1.xml")!.async("string");
    expect(sheet).toContain("<f>SUM(C1:C2)</f><v>1250000</v>");
    expect(sheet).toContain("<t>ghi chú</t>");
    expect(await out.file("xl/sharedStrings.xml")!.async("string")).toContain('<rFont val="Times New Roman"/>');
    expect(await out.file("xl/styles.xml")!.async("string")).toContain('<name val="Times New Roman"/>');
  });
});

describe("văn bản thuần", () => {
  it("cp1252 → UTF-8, giữ CRLF, BOM tùy chọn", () => {
    const legacy = toTcvn3("dòng một\r\ndòng hai");
    const bytes = Uint8Array.from([...legacy].map((c) => c.charCodeAt(0)));
    const out = convertPlain(bytes, "tcvn3", { bom: true });
    expect([...out.subarray(0, 3)]).toEqual([0xef, 0xbb, 0xbf]);
    expect(new TextDecoder().decode(out.subarray(3))).toBe("dòng một\r\ndòng hai");
  });
  it("cp1258", () => {
    const out = convertPlain(new Uint8Array([0x54, 0xea, 0x6e]), "cp1258");
    expect(new TextDecoder().decode(out)).toBe("Tên");
  });
});

describe("đọc văn bản thuần", () => {
  it("chữ rác TCVN3 đã lưu dạng UTF-8 vẫn chuyển đúng", () => {
    const utf8Garbage = new TextEncoder().encode(toTcvn3("công ty cổ phần"));
    expect(new TextDecoder().decode(convertPlain(utf8Garbage, "tcvn3"))).toBe("công ty cổ phần");
  });
});
