// @vitest-environment happy-dom
/** Hồi quy lượt rà soát 2 (Word): trình soạn thật + tệp mẫu nhiều tính năng (dữ liệu hư cấu). */
import { TextSelection } from "@tiptap/pm/state";
import { afterEach, describe, expect, it } from "vitest";
import { modelSource } from "@taki/docx-engine";
import { handDocx, mount, partXml, posAfter, type Mounted } from "./word-harness";

let m: Mounted | null = null;
afterEach(async () => {
  await m?.unmount();
  m = null;
});

const blocks = async (b: Uint8Array) => modelSource(await partXml(b))!.blocks.map((x) => x.xml);

describe("lưu nhiều lần", () => {
  it("lưu lần 2 (shell thay đối tượng doc sau khi lưu) vẫn giữ nguyên XML các khối không sửa", async () => {
    const src = handDocx();
    m = await mount(src);
    const orig = await blocks(src);
    const out1 = await m.save();
    expect(await blocks(out1)).toEqual(orig);
    // App.tsx sau khi lưu: doc = { ...doc, displayName, format, readOnly } — cùng bytes.
    await m.render({ ...m.doc, displayName: "b.docx", readOnly: false });
    const out2 = await m.save();
    expect(await blocks(out2)).toEqual(orig);
  });

  it("sửa → lưu → sửa → lưu: khối không sửa giữ nguyên byte, khối sửa giữ định dạng gốc", async () => {
    const src = handDocx();
    m = await mount(src);
    const orig = await blocks(src);
    const ed = m.ed;
    ed.view.dispatch(ed.state.tr.insertText(" X", posAfter(ed, "Phụ lục cuối")));
    const out1 = await m.save();
    await m.render({ ...m.doc, displayName: "b.docx" });
    ed.view.dispatch(ed.state.tr.insertText(" Y", posAfter(ed, "Nội dung khổ ngang")));
    const out2 = await m.save();
    const b2 = await blocks(out2);
    expect(b2.length).toBe(orig.length);
    const changed = b2.map((x, i) => (x === orig[i] ? -1 : i)).filter((i) => i >= 0);
    expect(changed.length).toBe(2);
    const xml2 = await partXml(out2);
    expect(xml2).toContain("Phụ lục cuối X.");
    expect(xml2).toContain("Nội dung khổ ngang Y.");
    expect((xml2.match(/<w:sectPr\b/g) ?? []).length).toBe((( await partXml(src)).match(/<w:sectPr\b/g) ?? []).length);
    expect(await blocks(out1)).not.toEqual(b2);
  });
});

/** Bảng chứa "Gộp ngang" trong document.xml đã lưu. */
function mainTable(xml: string): string {
  const i = xml.indexOf("Gộp ngang");
  const start = xml.lastIndexOf("<w:tbl>", xml.lastIndexOf("<w:tbl>", i) - 1) >= 0 && xml.slice(xml.lastIndexOf("<w:tbl>", i), i).includes("<w:tblStyle") ? xml.lastIndexOf("<w:tbl>", i) : xml.lastIndexOf("<w:tbl>", i);
  // Bảng ngoài: tìm </w:tbl> khớp (bảng lồng bên trong).
  let depth = 0;
  const re = /<w:tbl>|<\/w:tbl>/g;
  re.lastIndex = start;
  for (let m = re.exec(xml); m; m = re.exec(xml)) {
    depth += m[0] === "<w:tbl>" ? 1 : -1;
    if (depth === 0) return xml.slice(start, m.index + m[0].length);
  }
  return "";
}
function topRows(tbl: string): string[] {
  const out: string[] = [];
  let depth = 0;
  let rowStart = -1;
  const re = /<w:tbl>|<\/w:tbl>|<w:tr\b[^>]*>|<\/w:tr>/g;
  for (let m = re.exec(tbl); m; m = re.exec(tbl)) {
    if (m[0] === "<w:tbl>") depth++;
    else if (m[0] === "</w:tbl>") depth--;
    else if (depth === 1 && m[0].startsWith("<w:tr")) rowStart = m.index;
    else if (depth === 1 && m[0] === "</w:tr>") out.push(tbl.slice(rowStart, m.index + 5));
  }
  return out;
}
const spanSum = (row: string) => {
  // ô cấp 1 của hàng (bỏ ô bảng lồng)
  let sum = 0;
  let depth = 0;
  const re = /<w:tbl>|<\/w:tbl>|<w:tc>|<w:gridSpan w:val="(\d+)"\/>/g;
  let lastTc = false;
  for (let m = re.exec(row); m; m = re.exec(row)) {
    if (m[0] === "<w:tbl>") depth++;
    else if (m[0] === "</w:tbl>") depth--;
    else if (depth === 0 && m[0] === "<w:tc>") {
      sum += 1;
      lastTc = true;
    } else if (depth === 0 && m[1] && lastTc) {
      sum += Number(m[1]) - 1;
      lastTc = false;
    }
  }
  return sum;
};

describe("bảng có ô gộp sau khi đổi cấu trúc", () => {
  for (const op of ["deleteRow", "mergeCells", "addColumnAfter"] as const) {
    it(`${op}: lưới cột khớp tổng gridSpan, ô còn lại giữ tcPr gốc`, async () => {
      m = await mount(handDocx());
      const ed = m.ed;
      ed.view.dispatch(ed.state.tr.setSelection(TextSelection.create(ed.state.doc, posAfter(ed, "A3"))));
      if (op === "mergeCells") {
        const { CellSelection } = await import("@tiptap/pm/tables");
        const cellOf = (needle: string) => {
          const $p = ed.state.doc.resolve(posAfter(ed, needle) - 1);
          for (let d = $p.depth; d > 0; d--) if ($p.node(d).type.name === "tableCell") return $p.before(d);
          return -1;
        };
        ed.view.dispatch(ed.state.tr.setSelection(CellSelection.create(ed.state.doc, cellOf("A3"), cellOf("B3"))));
      }
      expect(ed.commands[op]()).toBe(true);
      const xml = await partXml(await m.save());
      const tbl = mainTable(xml);
      const grid = (/<w:tblGrid>([\s\S]*?)<\/w:tblGrid>/.exec(tbl)?.[1].match(/<w:gridCol\b/g) ?? []).length;
      const sums = topRows(tbl).map(spanSum);
      expect(Math.max(...sums)).toBe(grid);
      // Ô "C1" (vMerge restart, nền vàng) không bị đụng tới vẫn giữ nền.
      expect(tbl).toMatch(/<w:shd w:val="clear" w:fill="FFFF00"\/>[\s\S]*?C1/);
      // Viền bảng gốc giữ nguyên.
      expect(tbl).toContain('w:color="FF0000"');
      expect(tbl).not.toMatch(/<w:gridCol w:w="100"\/>/);
    });
  }
});

/** pPr của đoạn chứa `needle` trong document.xml. */
function paraOf(xml: string, needle: string): string {
  const i = xml.indexOf(`>${needle}<`);
  const start = xml.lastIndexOf("<w:p>", i) >= xml.lastIndexOf("<w:p ", i) ? xml.lastIndexOf("<w:p>", i) : xml.lastIndexOf("<w:p ", i);
  return xml.slice(start, xml.indexOf("</w:p>", i) + 6);
}
const numOf = (p: string) => ({ ilvl: /<w:ilvl w:val="(\d+)"\/>/.exec(p)?.[1], numId: /<w:numId w:val="(\d+)"\/>/.exec(p)?.[1] });

describe("thụt/lùi mục danh sách có sẵn", () => {
  it("sink: giữ numId gốc, chỉ tăng ilvl (đánh số liên tục b), không tạo danh sách mới", async () => {
    m = await mount(handDocx());
    const ed = m.ed;
    ed.view.dispatch(ed.state.tr.setSelection(TextSelection.create(ed.state.doc, posAfter(ed, "Mục hai"))));
    expect(ed.commands.sinkListItem("listItem")).toBe(true);
    const out = await m.save();
    const xml = await partXml(out);
    expect(numOf(paraOf(xml, "Mục hai"))).toEqual({ ilvl: "1", numId: "1" });
    expect(numOf(paraOf(xml, "Mục hai a"))).toEqual({ ilvl: "2", numId: "1" });
    expect(numOf(paraOf(xml, "Mục một"))).toEqual({ ilvl: "0", numId: "1" });
    const numbering = await partXml(out, "word/numbering.xml");
    expect(numbering).not.toMatch(/startOverride/);
  });
  it("lift: lùi mục cấp 2 về cấp 1 vẫn trong danh sách gốc", async () => {
    m = await mount(handDocx());
    const ed = m.ed;
    ed.view.dispatch(ed.state.tr.setSelection(TextSelection.create(ed.state.doc, posAfter(ed, "Mục hai a"))));
    expect(ed.commands.liftListItem("listItem")).toBe(true);
    const xml = await partXml(await m.save());
    expect(numOf(paraOf(xml, "Mục hai a"))).toEqual({ ilvl: "0", numId: "1" });
  });
});

describe("điều khiển nội dung (w:sdt) cấp thân", () => {
  it("sửa chữ bên trong vẫn giữ sdtPr (alias, tag) bao quanh đoạn", async () => {
    m = await mount(handDocx());
    const ed = m.ed;
    ed.view.dispatch(ed.state.tr.insertText(" đã sửa", posAfter(ed, "Điều khiển nội dung")));
    const xml = await partXml(await m.save());
    expect(xml).toMatch(/<w:sdt><w:sdtPr><w:alias w:val="Tên"\/><w:tag w:val="ten"\/><\/w:sdtPr><w:sdtContent><w:p>(?:(?!<\/w:sdtContent>)[\s\S])*Điều khiển nội dung đã sửa[\s\S]*?<\/w:sdtContent><\/w:sdt>/);
    // Mục lục (sdt khác) không đổi.
    expect(xml).toContain('<w:docPartGallery w:val="Table of Contents"/>');
  });
  it("Enter trong điều khiển: cả hai đoạn nằm trong cùng sdt", async () => {
    m = await mount(handDocx());
    const ed = m.ed;
    ed.view.dispatch(ed.state.tr.setSelection(TextSelection.create(ed.state.doc, posAfter(ed, "Điều khiển"))));
    ed.commands.splitBlock();
    const xml = await partXml(await m.save());
    const sdt = /<w:sdt><w:sdtPr><w:alias w:val="Tên"\/>[\s\S]*?<\/w:sdt>/.exec(xml)?.[0] ?? "";
    expect(sdt).toContain("Điều khiển");
    expect(sdt).toContain(" nội dung");
    expect((sdt.match(/<w:p\b/g) ?? []).length).toBe(2);
  });
});

describe("xóa vắt qua ngắt section", () => {
  it("PDF tách section giống tệp DOCX lưu ra (số section và hướng trang khớp)", async () => {
    const { readHeaderFooter } = await import("@taki/docx-engine");
    m = await mount(handDocx());
    const ed = m.ed;
    ed.view.dispatch(ed.state.tr.delete(posAfter(ed, "Kết thúc"), posAfter(ed, "Chương 2")));
    const out = await m.save();
    const back = await readHeaderFooter(out);
    const pdf = await m.ref.current.exportAs("pdf");
    const secs = pdf.pdfOptions.sections as { widthPt: number; heightPt: number; html: string }[];
    expect(secs.length).toBe(back.sections.length);
    expect(secs.map((x) => x.widthPt > x.heightPt)).toEqual(back.sections.map((x) => x.landscape));
    // Phần đầu (dọc) chứa đoạn đã gộp; "Nội dung khổ ngang" nằm ở section ngang.
    expect(secs[0].html).toContain("Kết thúc");
    expect(secs[0].widthPt).toBeLessThan(secs[0].heightPt);
    const land = secs.find((x) => x.widthPt > x.heightPt)!;
    expect(land.html).toContain("Nội dung khổ ngang");
  });
});

describe("PDF/In: chú thích và đánh số danh sách theo Word", () => {
  it("in nội dung chú thích cuối trang và cuối tài liệu; danh sách nhiều cấp 1. / a) / i.", async () => {
    m = await mount(handDocx());
    const pdf = await m.ref.current.exportAs("pdf");
    const secs = pdf.pdfOptions.sections as { html: string; footnotes?: { label: string; paras: string[] }[] }[];
    const all = secs.map((x) => x.html).join("\n");
    // Chú thích cuối trang: gửi kèm section để Main in ở chân trang chứa tham chiếu (tham chiếu là liên kết đánh dấu).
    const fns = secs.flatMap((x) => x.footnotes ?? []);
    expect(fns.map((n) => n.paras.join(" ")).join(" ")).toContain("Nội dung footnote hư cấu.");
    expect(fns[0].label).toBe("1");
    expect(all).toMatch(/href="https:\/\/taki\.invalid\/fn\/\d+"><sup class="dx-noteref" data-fn="\d+">1<\/sup>/);
    expect(all).toContain("Nội dung endnote hư cấu.");
    // Chú thích cuối tài liệu ở section cuối; đánh số i (mặc định của Word).
    expect(secs[secs.length - 1].html).toContain("Nội dung endnote hư cấu.");
    expect(all).toMatch(/class="dx-noteref" data-note="en:1" data-n="i"/);
    // Dấu danh sách theo numbering.xml.
    const markers = [...all.matchAll(/list-style-type:'([^']*)'/g)].map((x) => x[1].trim());
    expect(markers.slice(0, 5)).toEqual(["1.", "a)", "i.", "2.", "a)"]);
  });
});

describe("dán đoạn có nhận xét / chú thích", () => {
  const count = (xml: string, re: RegExp) => (xml.match(re) ?? []).length;
  for (const where of ["sau", "trước"] as const) {
    it(`bản sao dán ${where} bản gốc: mỗi nhận xét/chú thích chỉ một tham chiếu`, async () => {
      m = await mount(handDocx());
      const ed = m.ed;
      const a = posAfter(ed, "Công ty") - "Công ty".length;
      const b = posAfter(ed, "thay đổi.");
      const slice = ed.state.doc.slice(a, b);
      const at = where === "sau" ? posAfter(ed, "Phụ lục cuối.") : posAfter(ed, "Chương 1 Giới thiệu") ;
      ed.view.dispatch(ed.state.tr.setSelection(TextSelection.create(ed.state.doc, at)).replaceSelection(slice));
      const xml = await partXml(await m.save());
      expect(count(xml, /<w:commentRangeStart\b[^>]*w:id="0"/g)).toBe(1);
      expect(count(xml, /<w:commentRangeEnd\b[^>]*w:id="0"/g)).toBe(1);
      expect(count(xml, /<w:commentReference\b[^>]*w:id="0"/g)).toBe(1);
      expect(count(xml, /<w:footnoteReference\b[^>]*w:id="1"/g)).toBe(1);
      expect(count(xml, /<w:endnoteReference\b[^>]*w:id="1"/g)).toBe(1);
      // Chữ của bản sao vẫn còn.
      expect(count(xml, /Đoạn có nhận xét/g)).toBe(2);
    });
  }
});

describe("liên kết trong đoạn đã sửa", () => {
  it("dùng lại quan hệ liên kết sẵn có, không để lại quan hệ thừa", async () => {
    m = await mount(handDocx());
    const ed = m.ed;
    ed.view.dispatch(ed.state.tr.insertText(" nữa", posAfter(ed, "trang web")));
    const out = await m.save();
    const xml = await partXml(out);
    const rels = await partXml(out, "word/_rels/document.xml.rels");
    const links = [...rels.matchAll(/<Relationship\b[^>]*relationships\/hyperlink"[^>]*\/>/g)].map((x) => x[0]);
    expect(links).toHaveLength(1);
    const id = /Id="([^"]+)"/.exec(links[0])![1];
    expect(xml).toMatch(new RegExp(`<w:hyperlink\\b[^>]*r:id="${id}"`));
  });
});

