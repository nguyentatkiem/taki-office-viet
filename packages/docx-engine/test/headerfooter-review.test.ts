import JSZip from "jszip";
import { XMLValidator } from "fast-xml-parser";
import { describe, expect, it } from "vitest";
import { applyHeaderFooter, emptyHeaderFooter, exportDocx, importDocx, paragraphFromText, paragraphText, partToText, readHeaderFooter, snapshotBlocks, textToParagraphs } from "../src/index";
import { mkDocx, P, W } from "./mini-docx";

const hdr = (inner: string) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr ${W}>${inner}</w:hdr>`;
const HREL = (id: string, t: string) => `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="${t}"/>`;
const HCT = (p: string) => `<Override PartName="/word/${p}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>`;
const part = async (b: Uint8Array, n: string) => (await (await JSZip.loadAsync(b)).file(n)?.async("string")) ?? "";
const withHeader = (h: string, body = P("Thân")) => mkDocx(body + `<w:sectPr><w:headerReference w:type="default" r:id="rIdH1"/><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>`, { "word/header1.xml": hdr(h) }, HREL("rIdH1", "header1.xml"), HCT("header1.xml"));

describe("hồi quy rà soát · đầu/chân trang", () => {
  it("ngắt dòng, gạch nối không ngắt khứ hồi đúng; mỗi đoạn giữ định dạng riêng khi chỉ sửa một đoạn", async () => {
    const src = await withHeader(
      `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>CÔNG TY A</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:br/><w:t>Số 12</w:t><w:noBreakHyphen/><w:t>3B</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:rPr><w:i/><w:sz w:val="16"/></w:rPr><w:t>Dòng hai nghiêng nhỏ</w:t></w:r></w:p>`,
    );
    const m = await readHeaderFooter(src);
    const p = m.sections[0].parts[0];
    expect(p.editable).toBe(true);
    expect(paragraphText(p.paragraphs[0])).toBe("CÔNG TY A\nSố 12‑3B");
    const [p1, p2] = p.paragraphs;
    p.paragraphs = [p1, paragraphFromText("Dòng 2 nghiêng nhỏ", { align: p2.align, bold: p2.bold, italic: p2.italic, sizePt: p2.sizePt }, p2)];
    p.dirty = true;
    const out = await applyHeaderFooter(src, m);
    const x = await part(out, "word/header1.xml");
    expect(XMLValidator.validate(x)).toBe(true);
    expect(x).toMatch(/<w:jc w:val="center"\/>(?:(?!<\/w:p>)[\s\S])*<w:b\/>(?:(?!<\/w:p>)[\s\S])*<w:br\/>(?:(?!<\/w:p>)[\s\S])*<w:noBreakHyphen\/>/);
    expect(x).toMatch(/<w:jc w:val="right"\/>(?:(?!<\/w:p>)[\s\S])*<w:i\/>(?:(?!<\/w:p>)[\s\S])*<w:sz w:val="16"\/>(?:(?!<\/w:p>)[\s\S])*Dòng 2 nghiêng nhỏ/);
    const back = await readHeaderFooter(out);
    expect(paragraphText(back.sections[0].parts[0].paragraphs[0])).toBe("CÔNG TY A\nSố 12‑3B");
  });

  it("tab vị trí (ptab), liên kết, nhiều kiểu chữ trong một đoạn, chữ bị xóa theo dõi → chỉ đọc", async () => {
    for (const [inner, reason] of [
      [`<w:p><w:r><w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/><w:t>Mã</w:t></w:r></w:p>`, "other"],
      [`<w:p><w:hyperlink r:id="rIdX"><w:r><w:t>web</w:t></w:r></w:hyperlink></w:p>`, "link"],
      [`<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Đậm</w:t></w:r><w:r><w:t> thường</w:t></w:r></w:p>`, "mixed"],
      [`<w:p><w:del w:id="1" w:author="A"><w:r><w:delText>cũ</w:delText></w:r></w:del><w:r><w:t>mới</w:t></w:r></w:p>`, "other"],
    ] as const) {
      const p = (await readHeaderFooter(await withHeader(inner))).sections[0].parts[0];
      expect(p.editable, inner).toBe(false);
      expect(p.reason).toBe(reason);
    }
  });

  it("phần đầu trang dùng chung hai section: sửa ở section 2 tạo bản riêng, section 1 giữ nguyên", async () => {
    const ref = `<w:headerReference w:type="default" r:id="rIdH1"/>`;
    const src = await mkDocx(
      `<w:p><w:pPr><w:sectPr>${ref}<w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr><w:r><w:t>S1</w:t></w:r></w:p>` + P("S2") + `<w:sectPr>${ref}<w:pgSz w:w="11906" w:h="16838"/></w:sectPr>`,
      { "word/header1.xml": hdr(`<w:p><w:r><w:t>Chung</w:t></w:r></w:p>`) },
      HREL("rIdH1", "header1.xml"),
      HCT("header1.xml"),
    );
    const m = await readHeaderFooter(src);
    const p = m.sections[1].parts[0];
    p.paragraphs = textToParagraphs("Riêng section 2", { align: "left", bold: false, italic: false }, p.paragraphs[0]);
    p.dirty = true;
    const back = await readHeaderFooter(await applyHeaderFooter(src, m));
    expect(partToText(back.sections[0].parts[0])).toBe("Chung");
    expect(partToText(back.sections[1].parts[0])).toBe("Riêng section 2");
  });

  it("nhiều vòng mở-sửa-lưu: không trùng rId, ký tự đặc biệt được thoát, ký tự điều khiển bị bỏ", async () => {
    let bytes = await withHeader(`<w:p><w:r><w:t>Đầu</w:t></w:r></w:p>`, P("A") + P("B"));
    for (let i = 0; i < 3; i++) {
      const r = await importDocx(bytes, { fidelity: true });
      const hf = r.headerFooter!;
      hf.sections[0].parts[0].paragraphs = textToParagraphs(`Đầu ${i} <x> & "q"\u0007 {Trang}/{Tổng số trang}`, { align: "center", bold: false, italic: false }, hf.sections[0].parts[0].paragraphs[0]);
      hf.sections[0].parts[0].dirty = true;
      bytes = await exportDocx(r.html.replace("B<", `B${i}<`), { source: r.source, snapshot: snapshotBlocks(r.html), headerFooter: hf, pageSize: r.page?.pageSize, margins: r.page?.margins });
      const ids = [...(await part(bytes, "word/_rels/document.xml.rels")).matchAll(/Id="([^"]+)"/g)].map((mm) => mm[1]);
      expect(new Set(ids).size).toBe(ids.length);
    }
    const h = await part(bytes, "word/header1.xml");
    expect(XMLValidator.validate(h)).toBe(true);
    expect(h).toContain("Đầu 2 &lt;x&gt; &amp;");
    expect(h).not.toContain("\u0007");
  });

  it("bật chẵn/lẻ trên gói không có settings.xml: tạo settings.xml kèm quan hệ", async () => {
    const hf = emptyHeaderFooter();
    hf.evenAndOdd = true;
    hf.dirty = true;
    const out = await applyHeaderFooter(await mkDocx(P("x") + `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>`), hf);
    expect(await part(out, "word/settings.xml")).toContain("<w:evenAndOddHeaders/>");
    expect(await part(out, "word/_rels/document.xml.rels")).toContain('Target="settings.xml"');
    expect(await part(out, "[Content_Types].xml")).toContain('PartName="/word/settings.xml"');
  });
});
