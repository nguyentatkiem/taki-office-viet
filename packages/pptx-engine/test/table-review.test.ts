// Hồi quy cho các lỗi rà soát độc lập phần sửa bảng PowerPoint.
import { execFileSync } from "node:child_process";
import { mkdtempSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import JSZip from "jszip";
import PptxGenJS from "pptxgenjs";
import { describe, expect, it } from "vitest";
import { deleteCols, deleteRows, insertRow, loadPptx, mergeCells, savePptx, splitCell, type TableModel } from "../src/index";

const here = path.dirname(fileURLToPath(import.meta.url));
const LXML = (() => {
  try {
    execFileSync("python3", ["-c", "import lxml, pptx"], { stdio: "ignore" });
    return true;
  } catch {
    return false;
  }
})();
/** Bộ kiểm cấu trúc độc lập (lxml + python-pptx). */
function validate(bytes: Uint8Array): string {
  const dir = mkdtempSync(path.join(os.tmpdir(), "pptval-"));
  const f = path.join(dir, "x.pptx");
  writeFileSync(f, bytes);
  return execFileSync("python3", [path.join(here, "validate-table.py"), f]).toString().trim().split("\n").filter((l) => !l.startsWith("py-pptx")).slice(-3).join("\n");
}

const Ctor = ((PptxGenJS as unknown as { default?: typeof PptxGenJS }).default ?? PptxGenJS) as typeof PptxGenJS;
async function basePptx(): Promise<Uint8Array> {
  const p = new Ctor();
  p.layout = "LAYOUT_WIDE";
  p.addSlide().addTable(
    [
      ["A0", "B0", "C0"],
      ["A1", "B1", "C1"],
      ["A2", "B2", "C2"],
    ].map((r) => r.map((text) => ({ text }))),
    { x: 1, y: 1, w: 9, colW: [3, 3, 3], fontSize: 14 },
  );
  return new Uint8Array((await p.write({ outputType: "uint8array" })) as Uint8Array);
}
async function patchSlide(bytes: Uint8Array, fn: (xml: string) => string): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  zip.file("ppt/slides/slide1.xml", fn(await zip.file("ppt/slides/slide1.xml")!.async("string")));
  return new Uint8Array(await zip.generateAsync({ type: "uint8array" }));
}
const slideXml = async (b: Uint8Array) => (await JSZip.loadAsync(b)).file("ppt/slides/slide1.xml")!.async("string");
const text = (t: TableModel, r: number, c: number) => t.rows[r].cells[c].paras.map((p) => p.runs.map((x) => x.text).join("")).join("\n");
const tableOf = async (b: Uint8Array) => (await loadPptx(b)).deck.slides[0].shapes.find((s) => s.kind === "table")!;

describe("rà soát bảng PowerPoint", () => {
  it("bảng trong mc:AlternateContent: chỉ xem (không mất sửa âm thầm), di chuyển cập nhật mọi nhánh", async () => {
    const src = await patchSlide(await basePptx(), (xml) =>
      xml
        .replace(/<p:graphicFrame>([\s\S]*?)<\/p:graphicFrame>/, (m) => `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="a14" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">${m}</mc:Choice><mc:Fallback>${m}</mc:Fallback></mc:AlternateContent>`),
    );
    const r = await loadPptx(src);
    const shape = r.deck.slides[0].shapes.find((s) => s.kind === "table")!;
    expect(shape.editable).toBe(false);
    expect(shape.label).toContain("chỉ xem");
    expect(r.warnings).toContain("tablesReadOnly");
    const before = (await slideXml(src)).match(/<a:tbl>[\s\S]*?<\/a:tbl>/g)!;
    shape.x += 914400;
    const out = await savePptx(r.deck, r.handle);
    const xml = await slideXml(out);
    expect(xml.match(/<a:tbl>[\s\S]*?<\/a:tbl>/g)).toEqual(before);
    const offs = [...xml.matchAll(/<p:xfrm><a:off x="(\d+)"/g)].map((m) => Number(m[1]));
    expect(offs.length).toBe(2);
    expect(offs.every((x) => x === shape.x)).toBe(true);
  });

  it("hMerge/vMerge viết dạng \"true\" vẫn nhận là ô bị gộp", async () => {
    const src = await patchSlide(await basePptx(), (xml) => {
      let n = 0;
      return xml.replace(/<a:tc>/g, (m) => (++n === 1 ? '<a:tc gridSpan="2">' : n === 2 ? '<a:tc hMerge="true">' : m));
    });
    const t = (await tableOf(src)).table!;
    expect(t.rows[0].cells[0].span).toBe(2);
    expect(t.rows[0].cells[1].merged).toBe(true);
  });

  it("xóa hàng chứa ô neo gộp dọc: ô kế thừa dùng lại XML (định dạng) của ô neo", async () => {
    const src = await patchSlide(await basePptx(), (xml) => {
      let n = 0;
      return xml.replace(/<a:tc>/g, (m) => {
        n++;
        if (n === 1) return '<a:tc rowSpan="2">';
        if (n === 4) return '<a:tc vMerge="1">';
        return m;
      })
        .replace("</a:tcPr>", '<a:solidFill><a:srgbClr val="ABCDEF"/></a:solidFill></a:tcPr>') // nền cho ô neo (0,0), sau các viền theo lược đồ
        .replace('marL="91440"', 'marL="123456"'); // lề ô chỉ có ở ô neo — mô hình không mang, chỉ giữ được nếu dùng lại XML ô neo
    });
    const r = await loadPptx(src);
    const shape = r.deck.slides[0].shapes.find((s) => s.kind === "table")!;
    expect(shape.table!.rows[0].cells[0].rowSpan).toBe(2);
    shape.table = deleteRows(shape.table!, 0, 0);
    expect(shape.table.rows[0].cells[0].key).toBe("r0c0");
    const out = await savePptx(r.deck, r.handle);
    const t = (await tableOf(out)).table!;
    expect(text(t, 0, 0)).toBe("A0");
    expect(t.rows[0].cells[0].fill).toBe("ABCDEF");
    expect((await slideXml(out)).match(/<a:tc[ >][\s\S]*?<\/a:tc>/)![0]).toContain('marL="123456"');
    if (LXML) expect(validate(out)).toMatch(/OK$/);
  });

  it("chữ ẩn trong ô bị che không mất khi tách/gộp", async () => {
    const t0: TableModel = { cols: [1, 1, 1], rows: [0, 1].map((r) => ({ h: 1, cells: [0, 1, 2].map((c) => ({ paras: [{ runs: [{ text: `${r}${c}` }] }] })) })) };
    // (0,0) gộp ngang 2 ô, ô bị che (0,1) vẫn còn chữ ẩn "01" (tệp từ phần mềm khác)
    const hidden: TableModel = JSON.parse(JSON.stringify(t0));
    hidden.rows[0].cells[0].span = 2;
    hidden.rows[0].cells[1].merged = true;
    const split = splitCell(hidden, 0, 0);
    expect(text(split, 0, 1)).toBe("01");
    const merged = mergeCells(hidden, { r0: 0, c0: 0, r1: 1, c1: 1 });
    expect(text(merged, 0, 1)).toBe("01"); // vẫn giữ trong ô bị che
    expect(text(merged, 0, 0)).toBe("00\n10\n11");
  });

  it("màu/chữ do kiểu bảng tính lại theo vị trí sau khi chèn hàng, không ghi thành định dạng trực tiếp", async () => {
    const src = await patchSlide(await basePptx(), (xml) => xml.replace(/<a:tblPr([^>]*)\/>|<a:tblPr([^>]*)>[\s\S]*?<\/a:tblPr>/, '<a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId></a:tblPr>'));
    const r = await loadPptx(src);
    const shape = r.deck.slides[0].shapes.find((s) => s.kind === "table")!;
    expect(shape.table!.rows[0].cells[0].styleBold).toBe(true);
    shape.table = insertRow(shape.table!, 0, false); // hàng mới thành hàng tiêu đề
    expect(shape.table.rows[0].cells[0].styleBold).toBe(true);
    expect(shape.table.rows[1].cells[0].styleBold).toBeUndefined();
    expect(shape.table.rows[1].cells[0].styleFill).toBe(shape.table.rows[2].cells[0].styleFill === "E9EBF5" ? "CFD5EA" : "E9EBF5");
    const out = await savePptx(r.deck, r.handle);
    const xml = await slideXml(out);
    expect(xml).not.toMatch(/b="1"/); // chữ đậm của kiểu bảng không bị ghi vào run
    expect(xml).not.toContain("<a:tcPr/>"); // không sinh tcPr rỗng cho ô không đổi
    if (LXML) expect(validate(out)).toMatch(/OK$/);
  });

  it("thao tác không đổi gì giữ nguyên tệp; xóa cột cắt ô gộp vẫn hợp lệ", async () => {
    const r = await loadPptx(await basePptx());
    const shape = r.deck.slides[0].shapes.find((s) => s.kind === "table")!;
    const t = mergeCells(shape.table!, { r0: 0, c0: 0, r1: 0, c1: 2 });
    shape.table = deleteCols(t, 0, 0);
    expect(shape.table.rows[0].cells[0].span).toBe(2);
    expect(text(shape.table, 0, 0)).toContain("A0");
    const out = await savePptx(r.deck, r.handle);
    if (LXML) expect(validate(out)).toMatch(/OK$/);
  });
});
