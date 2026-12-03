// Kiểu bảng: danh mục GUID dựng sẵn, đọc tableStyles.xml, đổi kiểu/cờ, nướng kiểu khi dán sang tệp khác. Dữ liệu hư cấu.
import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { bakeTableStyle, BUILTIN_TABLE_STYLES, builtinTableStyle, DEFAULT_TABLE_STYLE, loadPptx, resolveTableCell, savePptx, setTableStyle, type TableModel } from "../src/index";

function has(cmd: string, args: string[]) {
  try {
    execFileSync(cmd, args, { stdio: "ignore" });
    return true;
  } catch {
    return false;
  }
}
const SOFFICE = has("soffice", ["--version"]);
const PYPPTX = has("python3", ["-c", "import pptx"]);
const tmp = () => mkdtempSync(path.join(os.tmpdir(), "pptstyle-"));

const COLORS = { dk1: "000000", lt1: "FFFFFF", accent1: "4472C4", accent2: "ED7D31", accent3: "A5A5A5", accent4: "FFC000", accent5: "5B9BD5", accent6: "70AD47" };
const MED2_ACC2 = "{21E4AEA4-8DFA-4A89-87EB-49C32662AFE0}";
const LIGHT1_ACC3 = "{C083E6E3-FA7D-4D7B-A595-EF9225AFEA82}";
const CUSTOM = "{0D1E2F30-AAAA-4BBB-8CCC-123456789ABC}";

/** Bảng 4×3 do python-pptx tạo (kiểu mặc định Kiểu vừa 2 – Nhấn 1). */
function pyDeck(): Uint8Array {
  const dir = tmp();
  const f = path.join(dir, "t.pptx");
  execFileSync("python3", ["-c", `
import sys
from pptx import Presentation
from pptx.util import Inches
p = Presentation()
s = p.slides.add_slide(p.slide_layouts[6])
t = s.shapes.add_table(4, 3, Inches(1), Inches(1), Inches(6), Inches(2)).table
for r in range(4):
    for c in range(3):
        t.cell(r, c).text = f"Ô {r}-{c}"
p.save(sys.argv[1])
`, f]);
  return new Uint8Array(readFileSync(f));
}

async function withCustomStyle(bytes: Uint8Array): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  const tsPath = "ppt/tableStyles.xml";
  const ts = (await zip.file(tsPath)?.async("string")) ?? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="${DEFAULT_TABLE_STYLE}"></a:tblStyleLst>`;
  const def = `<a:tblStyle styleId="${CUSTOM}" styleName="Kiểu riêng Taki"><a:wholeTbl><a:tcTxStyle><a:schemeClr val="dk1"/></a:tcTxStyle><a:tcStyle><a:tcBdr><a:insideH><a:ln w="12700"><a:solidFill><a:srgbClr val="7F7F7F"/></a:solidFill></a:ln></a:insideH></a:tcBdr><a:fill><a:solidFill><a:srgbClr val="FFF8E1"/></a:solidFill></a:fill></a:tcStyle></a:wholeTbl><a:firstRow><a:tcTxStyle b="on"><a:srgbClr val="FFFFFF"/></a:tcTxStyle><a:tcStyle><a:tcBdr/><a:fill><a:solidFill><a:srgbClr val="8E24AA"/></a:solidFill></a:fill></a:tcStyle></a:firstRow></a:tblStyle>`;
  zip.file(tsPath, ts.includes("</a:tblStyleLst>") ? ts.replace("</a:tblStyleLst>", def + "</a:tblStyleLst>") : ts.replace(/<a:tblStyleLst([^>]*)\/>/, `<a:tblStyleLst$1>${def}</a:tblStyleLst>`));
  const slide = "ppt/slides/slide1.xml";
  const xml = (await zip.file(slide)!.async("string")).replace(/<a:tableStyleId>[^<]*<\/a:tableStyleId>/, `<a:tableStyleId>${CUSTOM}</a:tableStyleId>`);
  zip.file(slide, xml);
  return new Uint8Array(await zip.generateAsync({ type: "uint8array" }));
}

const tableOf = (d: { slides: { shapes: { kind: string; table?: TableModel }[] }[] }) => d.slides[0].shapes.find((s) => s.kind === "table")!.table!;

describe("Danh mục kiểu bảng dựng sẵn", () => {
  it("74 kiểu (đủ danh mục Office, gồm Kiểu tối 2), GUID không trùng, đúng định dạng; có Kiểu vừa 2 – Nhấn 1 mặc định", () => {
    expect(BUILTIN_TABLE_STYLES).toHaveLength(74);
    expect(new Set(BUILTIN_TABLE_STYLES.map((s) => s.id)).size).toBe(74);
    for (const s of BUILTIN_TABLE_STYLES) expect(s.id).toMatch(/^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/);
    expect(BUILTIN_TABLE_STYLES.find((s) => s.id === DEFAULT_TABLE_STYLE)?.name).toBe("Kiểu vừa 2 – Nhấn 1");
  });

  it("Kiểu vừa 2 – Nhấn 2: tiêu đề màu nhấn 2, chữ trắng đậm; hàng xen kẽ đậm/nhạt; cột đầu, hàng tổng", () => {
    const def = builtinTableStyle(MED2_ACC2)!;
    const flags = { firstRow: true, bandRow: true, firstCol: true, lastRow: true };
    expect(resolveTableCell(def, flags, 0, 1, 5, 4, COLORS)).toMatchObject({ fill: "ED7D31", color: "FFFFFF", bold: true });
    const b1 = resolveTableCell(def, flags, 1, 1, 5, 4, COLORS).fill;
    const b2 = resolveTableCell(def, flags, 2, 1, 5, 4, COLORS).fill;
    expect(b1).not.toBe(b2);
    expect(resolveTableCell(def, flags, 2, 0, 5, 4, COLORS)).toMatchObject({ fill: "ED7D31", bold: true });
    expect(resolveTableCell(def, flags, 4, 2, 5, 4, COLORS)).toMatchObject({ fill: "ED7D31", bold: true });
    // Viền trắng giữa các ô.
    expect(resolveTableCell(def, flags, 2, 2, 5, 4, COLORS).borders.l).toEqual({ color: "FFFFFF", width: 12700 });
  });
});

describe.runIf(PYPPTX)("Đổi kiểu bảng và lưu", () => {
  it("đổi sang Kiểu nhạt 1 – Nhấn 3, bật hàng tổng và cột đầu: lưu tblPr đúng, python-pptx đọc lại đúng cờ", async () => {
    const { deck, handle } = await loadPptx(pyDeck());
    const shape = deck.slides[0].shapes.find((s) => s.kind === "table")!;
    expect(shape.table!.styleInfo?.styleId).toBe(DEFAULT_TABLE_STYLE);
    expect(shape.table!.rows[0].cells[0].styleFill).toBe(handle.theme.colors.accent1);
    shape.table = setTableStyle(shape.table!, { styleId: LIGHT1_ACC3, lastRow: true, firstCol: true }, deck.theme?.colors);
    // Kiểu nhạt 1: tiêu đề không tô, chữ đậm; hàng xen kẽ tô nhạt.
    expect(shape.table.rows[0].cells[1].styleFill).toBeUndefined();
    expect(shape.table.rows[0].cells[1].styleBold).toBe(true);
    expect(shape.table.rows[1].cells[1].styleFill).toBeDefined();
    const out = await savePptx(deck, handle);
    const xml = await (await JSZip.loadAsync(out)).file("ppt/slides/slide1.xml")!.async("string");
    expect(xml).toContain(`<a:tableStyleId>${LIGHT1_ACC3}</a:tableStyleId>`);
    const tblPr = /<a:tblPr[^>]*>/.exec(xml)![0];
    for (const a of ["firstRow", "firstCol", "lastRow", "bandRow"]) expect(tblPr).toContain(`${a}="1"`);
    const re = tableOf((await loadPptx(out)).deck);
    expect(re.styleInfo).toMatchObject({ styleId: LIGHT1_ACC3, firstRow: true, bandRow: true, lastRow: true, firstCol: true });
    expect(re.rows[3].cells[1].styleBold).toBe(true);
    const dir = tmp();
    const f = path.join(dir, "o.pptx");
    writeFileSync(f, out);
    const py = execFileSync("python3", ["-c", `
import sys, json
from pptx import Presentation
t = [s for s in Presentation(sys.argv[1]).slides[0].shapes if s.has_table][0].table
print(json.dumps([t.first_row, t.last_row, t.first_col, t.horz_banding]))
`, f]).toString();
    expect(JSON.parse(py)).toEqual([true, true, true, true]);
  });

  it("kiểu tùy biến trong tableStyles.xml được dùng để hiển thị; nướng kiểu cho ra nền/chữ/viền trực tiếp", async () => {
    const { deck, handle } = await loadPptx(await withCustomStyle(pyDeck()));
    const t = tableOf(deck);
    expect(t.styleInfo?.def?.name).toBe("Kiểu riêng Taki");
    expect(t.rows[0].cells[0]).toMatchObject({ styleFill: "8E24AA", styleColor: "FFFFFF", styleBold: true });
    expect(t.rows[2].cells[0].styleFill).toBe("FFF8E1");
    expect(t.rows[1].cells[0].styleBorders?.b).toEqual({ color: "7F7F7F", width: 12700 });
    const baked = bakeTableStyle(t);
    expect(baked.styleInfo).toBeUndefined();
    expect(baked.rows[0].cells[0].fill).toBe("8E24AA");
    expect(baked.rows[0].cells[0].paras[0].runs[0]).toMatchObject({ color: "FFFFFF", b: true });
    expect(baked.rows[1].cells[0].borders?.b).toEqual({ color: "7F7F7F", width: 12700 });
    // Lưu lại không làm mất tableStyles.xml và kiểu tùy biến.
    const out = await savePptx(deck, handle);
    expect(await (await JSZip.loadAsync(out)).file("ppt/tableStyles.xml")!.async("string")).toContain(CUSTOM);
  });

  it.runIf(SOFFICE)("LibreOffice hiển thị kiểu dựng sẵn theo GUID (màu tiêu đề = màu nhấn 2 của theme)", async () => {
    const { deck, handle } = await loadPptx(pyDeck());
    const shape = deck.slides[0].shapes.find((s) => s.kind === "table")!;
    shape.table = setTableStyle(shape.table!, { styleId: MED2_ACC2 }, deck.theme?.colors);
    const accent2 = handle.theme.colors.accent2.toLowerCase();
    expect(shape.table.rows[0].cells[0].styleFill?.toLowerCase()).toBe(accent2);
    const dir = tmp();
    writeFileSync(path.join(dir, "s.pptx"), await savePptx(deck, handle));
    execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${dir}/lo`, "--convert-to", "odp", "--outdir", dir, path.join(dir, "s.pptx")], { stdio: "ignore", timeout: 120000 });
    const zip = await JSZip.loadAsync(readFileSync(path.join(dir, "s.odp")));
    const all = (await zip.file("content.xml")!.async("string")) + (await zip.file("styles.xml")!.async("string"));
    expect(all.toLowerCase()).toContain(`fill-color="#${accent2}"`);
  }, 180000);
});

describe("Định nghĩa kiểu dựng sẵn theo bảng chuẩn Office", () => {
  it("Kiểu vừa 2 – Nhấn 1: nền tint 20%, xen kẽ tint 40%, tiêu đề màu nhấn chữ trắng, viền trắng", async () => {
    const { builtinTableStyle, resolveTableCell } = await import("../src/tablestyles");
    const def = builtinTableStyle("{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}")!;
    const head = resolveTableCell(def, { firstRow: true, bandRow: true }, 0, 0, 4, 3, COLORS);
    expect(head.fill).toBe("4472C4");
    expect(head.color).toBe("FFFFFF");
    expect(head.bold).toBe(true);
    const r1 = resolveTableCell(def, { firstRow: true, bandRow: true }, 1, 1, 4, 3, COLORS);
    const r2 = resolveTableCell(def, { firstRow: true, bandRow: true }, 2, 1, 4, 3, COLORS);
    expect(r1.fill).not.toBe(r2.fill); // band1H (tint 40%) khác wholeTbl (tint 20%)
    expect(r1.borders.l?.color).toBe("FFFFFF");
  });
  it("Kiểu tối 2 – Nhấn 1: hàng tiêu đề dùng màu nhấn 2 (theo bảng chuẩn)", async () => {
    const { builtinTableStyle, resolveTableCell } = await import("../src/tablestyles");
    const def = builtinTableStyle("{0660B408-B3CF-4A94-85FC-2B1E0A45F4A2}")!;
    expect(resolveTableCell(def, { firstRow: true, bandRow: true }, 0, 0, 3, 3, COLORS).fill).toBe("ED7D31");
  });
  it("Không kiểu, lưới bảng: viền trong theo tx1, không tô hàng tiêu đề", async () => {
    const { builtinTableStyle, resolveTableCell } = await import("../src/tablestyles");
    const def = builtinTableStyle("{5940675A-B579-460E-94D1-54222C63F5DA}")!;
    const c = resolveTableCell(def, { firstRow: true, bandRow: false }, 1, 1, 3, 3, COLORS);
    expect(c.borders.l?.color).toBe("000000");
    expect(resolveTableCell(def, { firstRow: true, bandRow: false }, 0, 0, 3, 3, COLORS).fill).toBeUndefined();
  });
});

describe("Không kiểu (ECMA-376): chỉ wholeTbl, không xen kẽ/tiêu đề", () => {
  it("{2D5ABB26…} Không kiểu, không lưới và {5940675A…} Không kiểu, lưới bảng không bị họ Chủ đề 1/2 ghi đè", async () => {
    const { builtinTableStyle } = await import("../src/tablestyles");
    const none = builtinTableStyle("{2D5ABB26-0587-4C30-8999-92F81FD0307C}")!;
    const grid = builtinTableStyle("{5940675A-B579-460E-94D1-54222C63F5DA}")!;
    expect(Object.keys(none.parts)).toEqual(["wholeTbl"]);
    expect(Object.keys(grid.parts)).toEqual(["wholeTbl"]);
    expect(none.parts.wholeTbl?.borders).toBeUndefined();
    expect(grid.parts.wholeTbl?.borders).toBeDefined();
  });
});
