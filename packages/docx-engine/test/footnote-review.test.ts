import JSZip from "jszip";
import { XMLValidator } from "fast-xml-parser";
import { describe, expect, it } from "vitest";
import { editFootnotesXml, exportDocx, importDocx, readPrintInfo, snapshotBlocks } from "../src/index";
import { mkDocx, SECT, W } from "./mini-docx";

const run = (t: string, rPr = "") => `<w:r>${rPr}<w:t xml:space="preserve">${t}</w:t></w:r>`;
const FN_REL = '<Relationship Id="rIdF" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>';
const FN_CT = '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>';
const fnXml = (body: string) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes ${W}><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>${body}</w:footnotes>`;
const REF = (id: number) => `<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;
const NOTE = (id: number, t: string) => `<w:footnote w:id="${id}"><w:p><w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>${run(` ${t}`)}</w:p></w:footnote>`;

describe("chú thích có định dạng — lỗi rà soát W3b", () => {
  it("liên kết có ký tự điều khiển: XML vẫn hợp lệ", () => {
    const out = editFootnotesXml(fnXml(NOTE(1, "Cũ.")), { "1": [[{ t: "x", href: "https://vidu.example/a\u0001b" }]] });
    expect(XMLValidator.validate(out)).toBe(true);
  });

  it("liên kết lưu dạng trường HYPERLINK đọc lại thành <a href> (sửa lại vẫn giữ liên kết)", async () => {
    const body = `<w:p>${run("Đoạn")}${REF(1)}</w:p>${SECT()}`;
    const src = await mkDocx(body, { "word/footnotes.xml": fnXml(NOTE(1, "Cũ.")) }, FN_REL, FN_CT);
    const r = await importDocx(src, { fidelity: true });
    const out = await exportDocx(r.html, { source: r.source, snapshot: snapshotBlocks(r.html), footnoteEdits: { "1": [[{ t: "xem " }, { t: "trang", href: "https://vidu.example/" }]] } });
    const fx = await (await JSZip.loadAsync(out)).file("word/footnotes.xml")!.async("string");
    expect(fx).toContain("HYPERLINK");
    const pi = await readPrintInfo(out);
    expect(pi.footnotes["1"]?.[0]).toContain("trang");
    expect(pi.footnotesHtml?.["1"]).toContain('href="https://vidu.example/"');
  });
});

const fnXml1 = (body: string) => `<?xml version="1.0" encoding="UTF-8"?><w:footnotes ${W}>${body}</w:footnotes>`;
const NOTE1 = `<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>a</w:t></w:r></w:p></w:footnote>`;
describe("chú thích — liên kết và đoạn chữ thuần", () => {
  it("ký tự điều khiển trong liên kết không vào w:instr", () => {
    const out = editFootnotesXml(fnXml1(NOTE1), { "1": [[{ t: "x", href: "https://vidu.example/a\u0001b" }]] });
    expect(out).not.toMatch(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/);
  });
});

describe("đoạn chữ thuần không kế thừa đậm/nghiêng/gạch/chỉ số của run nền", () => {
  it("bỏ đậm cả chú thích (đoạn thành chuỗi thuần) → run lưu không còn đậm, giữ cỡ chữ", () => {
    const note = `<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:rPr><w:b/><w:sz w:val="18"/></w:rPr><w:t xml:space="preserve"> Đậm cũ</w:t></w:r></w:p></w:footnote>`;
    const out = editFootnotesXml(fnXml1(note), { "1": ["Không đậm nữa", "Đoạn hai"] });
    expect(out).not.toContain("<w:b/>");
    expect(out).toContain('<w:rPr><w:sz w:val="18"/></w:rPr><w:t xml:space="preserve"> Không đậm nữa</w:t>');
  });
});

describe("liên kết không hợp lệ", () => {
  it("bỏ liên kết javascript:/không có máy chủ; mã hóa khoảng trắng", () => {
    const out = editFootnotesXml(fnXml1(NOTE1), { "1": [[{ t: "a", href: "javascript:alert(1)" }, { t: "b", href: "https://" }, { t: "c", href: "https://vidu.example/a b" }]] });
    expect(out).not.toContain("javascript");
    expect(out.match(/HYPERLINK/g)?.length).toBe(1);
    expect(out).toContain("https://vidu.example/a%20b");
    expect(XMLValidator.validate(out)).toBe(true);
  });
});
