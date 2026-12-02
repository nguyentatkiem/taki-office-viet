import { execFileSync } from "node:child_process";
import { mkdtempSync, readdirSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import JSZip from "jszip";
import PptxGenJS from "pptxgenjs";
import { describe, expect, it } from "vitest";
import { deleteCols, deleteRows, insertCol, insertRow, loadPptx, mapCells, mergeCells, newTable, savePptx, splitCell, tableSize, type TableModel } from "../src/index";
import { newId, type Shape } from "../src/model";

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

function libreText(bytes: Uint8Array): string {
  const dir = mkdtempSync(path.join(os.tmpdir(), "pptbl-"));
  const f = path.join(dir, "in.pptx");
  writeFileSync(f, bytes);
  execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${dir}/prof`, "--convert-to", "pdf", "--outdir", dir, f], { stdio: "ignore", timeout: 120000 });
  const pdf = readdirSync(dir).find((n) => n.endsWith(".pdf"));
  if (!pdf) throw new Error("LibreOffice không chuyển được tệp");
  return execFileSync("pdftotext", [path.join(dir, pdf), "-"]).toString();
}

/** python-pptx (bộ đọc độc lập): trả JSON mô tả bảng đầu tiên của slide `si`. */
function pyTable(bytes: Uint8Array, si: number): { rows: { text: string; origin: boolean; spanned: boolean; span: [number, number] }[][] } {
  const dir = mkdtempSync(path.join(os.tmpdir(), "pptpy-"));
  const f = path.join(dir, "in.pptx");
  writeFileSync(f, bytes);
  const py = `
import json, sys
from pptx import Presentation
p = Presentation(sys.argv[1])
s = p.slides[int(sys.argv[2])]
t = [sh for sh in s.shapes if sh.has_table][0].table
print(json.dumps({"rows": [[{"text": c.text, "origin": c.is_merge_origin, "spanned": c.is_spanned, "span": [c.span_height, c.span_width]} for c in r.cells] for r in t.rows]}))
`;
  return JSON.parse(execFileSync("python3", ["-c", py, f, String(si)]).toString());
}

const EXT = `<a:extLst><a:ext uri="{7E1A3D9C-0000-4000-8000-TAKITEST0001}"><x:giu xmlns:x="urn:taki-test" v="1"/></a:ext></a:extLst>`;

/** Bảng 3×3 có ô gộp ngang ở hàng đầu; tiêm extLst lạ vào một ô để kiểm giữ nguyên. */
async function fixture(): Promise<Uint8Array> {
  const Ctor = ((PptxGenJS as unknown as { default?: typeof PptxGenJS }).default ?? PptxGenJS) as typeof PptxGenJS;
  const p = new Ctor();
  p.layout = "LAYOUT_WIDE";
  const s = p.addSlide();
  s.addTable(
    [
      [{ text: "Báo cáo quý", options: { colspan: 2, bold: true } }, { text: "Ghi chú" }],
      [{ text: "Hà Nội" }, { text: "1.250.000", options: { fill: { color: "FFF2CC" } } }, { text: "Ổn định" }],
      [{ text: "Đà Nẵng" }, { text: "980.000" }, { text: "Tăng" }],
    ],
    { x: 1, y: 1, w: 9, colW: [3, 3, 3], fontSize: 14 },
  );
  const raw = (await p.write({ outputType: "uint8array" })) as Uint8Array;
  const zip = await JSZip.loadAsync(raw);
  let xml = (await zip.file("ppt/slides/slide1.xml")!.async("string"))!;
  // extLst lạ trong tcPr của ô (2,2) "Tăng"
  let n = 0;
  xml = xml.replace(/<a:tcPr([^>]*)\/>|<a:tcPr([^>]*)>([\s\S]*?)<\/a:tcPr>/g, (m) => {
    n++;
    if (n !== 9) return m;
    if (m.endsWith("/>")) return m.replace("/>", `>${EXT}</a:tcPr>`);
    return m.replace("</a:tcPr>", `${EXT}</a:tcPr>`);
  });
  zip.file("ppt/slides/slide1.xml", xml);
  return new Uint8Array(await zip.generateAsync({ type: "uint8array" }));
}

const slideXml = async (b: Uint8Array) => (await JSZip.loadAsync(b)).file("ppt/slides/slide1.xml")!.async("string");
const tcs = (xml: string) => xml.match(/<a:tc[ >][\s\S]*?<\/a:tc>/g) ?? [];
const text = (t: TableModel, r: number, c: number) => t.rows[r].cells[c].paras.map((p) => p.runs.map((x) => x.text).join("")).join("\n");
const setText = (t: TableModel, r: number, c: number, s: string): TableModel => {
  const n: TableModel = JSON.parse(JSON.stringify(t));
  const cell = n.rows[r].cells[c];
  const first = cell.paras[0]?.runs[0];
  cell.paras = [{ ...(cell.paras[0] ?? {}), runs: [{ ...(first ?? {}), text: s }] }];
  return n;
};

async function loadTable() {
  const bytes = await fixture();
  const r = await loadPptx(bytes);
  const shape = r.deck.slides[0].shapes.find((s) => s.kind === "table")!;
  return { ...r, bytes, shape };
}

describe("Bảng — thao tác mô hình", () => {
  const base = (): TableModel => ({ cols: [100, 100, 100], rows: [0, 1, 2].map((r) => ({ h: 10, cells: [0, 1, 2].map((c) => ({ paras: [{ runs: [{ text: `${r}${c}` }] }] })) })) });

  it("gộp vùng: ô neo giữ nội dung nối theo thứ tự đọc, ô khác bị che", () => {
    const t = mergeCells(base(), { r0: 0, c0: 0, r1: 1, c1: 1 });
    expect(t.rows[0].cells[0].span).toBe(2);
    expect(t.rows[0].cells[0].rowSpan).toBe(2);
    expect(text(t, 0, 0)).toBe("00\n01\n10\n11");
    expect(t.rows[1].cells[1].merged).toBe(true);
    expect(t.rows[1].cells[2].merged).toBeUndefined();
  });

  it("gộp mở rộng vùng để chứa trọn ô gộp cắt qua", () => {
    const t1 = mergeCells(base(), { r0: 0, c0: 1, r1: 1, c1: 1 }); // gộp dọc cột 1
    const t2 = mergeCells(t1, { r0: 1, c0: 0, r1: 1, c1: 1 }); // chọn (1,0)-(1,1) chạm vào ô gộp → mở rộng lên hàng 0
    expect(t2.rows[0].cells[0].span).toBe(2);
    expect(t2.rows[0].cells[0].rowSpan).toBe(2);
  });

  it("tách ô trả lại các ô riêng", () => {
    const t = splitCell(mergeCells(base(), { r0: 0, c0: 0, r1: 0, c1: 2 }), 0, 1);
    expect(t.rows[0].cells.every((c) => !c.merged && !c.span)).toBe(true);
  });

  it("chèn hàng trong vùng gộp dọc nới rowSpan; chèn ngoài thì không", () => {
    const m = mergeCells(base(), { r0: 0, c0: 0, r1: 1, c1: 0 });
    const inside = insertRow(m, 0, true);
    expect(inside.rows.length).toBe(4);
    expect(inside.rows[0].cells[0].rowSpan).toBe(3);
    expect(inside.rows[1].cells[0].merged).toBe(true);
    const outside = insertRow(m, 1, true);
    expect(outside.rows[0].cells[0].rowSpan).toBe(2);
    expect(outside.rows[2].cells[0].merged).toBeUndefined();
  });

  it("chèn cột trong vùng gộp ngang nới span; bảng rộng thêm", () => {
    const m = mergeCells(base(), { r0: 0, c0: 0, r1: 0, c1: 1 });
    const t = insertCol(m, 0, true);
    expect(t.cols.length).toBe(4);
    expect(t.rows[0].cells[0].span).toBe(3);
    expect(t.rows[1].cells[1].merged).toBeUndefined();
    expect(tableSize(t).w).toBe(400);
  });

  it("xóa hàng chứa ô neo: ô kế thừa nội dung và phần gộp còn lại", () => {
    const m = mergeCells(base(), { r0: 0, c0: 0, r1: 2, c1: 0 });
    const t = deleteRows(m, 0, 0);
    expect(t.rows.length).toBe(2);
    expect(t.rows[0].cells[0].rowSpan).toBe(2);
    expect(text(t, 0, 0)).toContain("00");
    expect(t.rows[1].cells[0].merged).toBe(true);
  });

  it("xóa cột cắt qua ô gộp ngang: rút span", () => {
    const m = mergeCells(base(), { r0: 0, c0: 0, r1: 0, c1: 2 });
    const t = deleteCols(m, 1, 1);
    expect(t.cols.length).toBe(2);
    expect(t.rows[0].cells[0].span).toBe(2);
  });

  it("không xóa hết hàng/cột", () => {
    expect(deleteRows(base(), 0, 2).rows.length).toBe(3);
    expect(deleteCols(base(), 0, 2).cols.length).toBe(3);
  });
});

describe("Bảng — lưu không mất dữ liệu", () => {
  it("đọc ô gộp, khóa gốc, nền đặt trực tiếp", async () => {
    const { shape } = await loadTable();
    const t = shape.table!;
    expect(t.rows[0].cells[0].span).toBe(2);
    expect(t.rows[0].cells[1].merged).toBe(true);
    expect(t.rows[1].cells[1].fill).toBe("FFF2CC");
    expect(t.rows[2].cells[2].key).toBe("r2c2");
    expect(shape.editable).toBe(true);
  });

  it("sửa một ô: mọi ô khác giữ nguyên từng byte; ô sửa giữ extLst lạ", async () => {
    const { deck, handle, bytes, shape } = await loadTable();
    const before = tcs(await slideXml(bytes));
    shape.table = setText(shape.table!, 2, 2, "Giảm nhẹ");
    const out = await savePptx(deck, handle);
    const after = tcs(await slideXml(out));
    expect(after.length).toBe(before.length);
    const idx = 8; // ô (2,2)
    for (let i = 0; i < before.length; i++) if (i !== idx) expect(after[i]).toBe(before[i]);
    expect(after[idx]).toContain("Giảm nhẹ");
    expect(after[idx]).toContain("urn:taki-test");
    const re = await loadPptx(out);
    expect(text(re.deck.slides[0].shapes.find((s) => s.kind === "table")!.table!, 2, 2)).toBe("Giảm nhẹ");
  });

  it("không sửa gì → a:tbl không đổi", async () => {
    const { deck, handle, bytes } = await loadTable();
    const out = await savePptx(deck, handle);
    const tbl = (x: string) => x.match(/<a:tbl>[\s\S]*<\/a:tbl>/)![0];
    expect(tbl(await slideXml(out))).toBe(tbl(await slideXml(bytes)));
  });

  it("định dạng ô: nền, viền, neo dọc, chữ đậm/màu/cỡ được ghi và đọc lại", async () => {
    const { deck, handle, shape } = await loadTable();
    let t = mapCells(shape.table!, { r0: 2, c0: 0, r1: 2, c1: 0 }, (c) => ({ ...c, fill: "C6EFCE", anchor: "ctr", borders: { b: { color: "FF0000", width: 25400 }, t: null } }));
    t = mapCells(t, { r0: 2, c0: 0, r1: 2, c1: 0 }, (c) => ({ ...c, paras: c.paras.map((p) => ({ ...p, align: "r" as const, runs: p.runs.map((r) => ({ ...r, b: true, i: true, sz: 20, color: "1F4E79" })) })) }));
    shape.table = t;
    const out = await savePptx(deck, handle);
    const cell = (await loadPptx(out)).deck.slides[0].shapes.find((s) => s.kind === "table")!.table!.rows[2].cells[0];
    expect(cell.fill).toBe("C6EFCE");
    expect(cell.anchor).toBe("ctr");
    expect(cell.borders?.b).toEqual({ color: "FF0000", width: 25400 });
    expect(cell.borders?.t).toBeNull();
    expect(cell.paras[0].align).toBe("r");
    expect(cell.paras[0].runs[0]).toMatchObject({ b: true, i: true, sz: 20, color: "1F4E79" });
    // thứ tự con của tcPr đúng lược đồ: viền trước nền
    const xml = tcs(await slideXml(out))[6];
    expect(xml.indexOf("<a:lnT")).toBeLessThan(xml.indexOf("<a:lnB"));
    expect(xml.indexOf("<a:lnB")).toBeLessThan(xml.indexOf("C6EFCE"));
  });

  it("gộp/tách, thêm/xóa hàng cột: bộ đọc độc lập (python-pptx, LibreOffice) đọc đúng", async () => {
    const { deck, handle, shape } = await loadTable();
    let t = splitCell(shape.table!, 0, 0); // tách ô tiêu đề
    t = mergeCells(t, { r0: 1, c0: 2, r1: 2, c1: 2 }); // gộp dọc cột ghi chú
    t = insertRow(t, 2, true);
    t = setText(t, 3, 0, "Cần Thơ");
    t = insertCol(t, 0, false);
    t = setText(t, 1, 0, "Mã");
    t = deleteCols(t, 3, 3); // xóa cột ghi chú (đang gộp dọc)
    shape.table = t;
    const sz = tableSize(t);
    shape.w = sz.w;
    shape.h = sz.h;
    const out = await savePptx(deck, handle);
    const re = (await loadPptx(out)).deck.slides[0].shapes.find((s) => s.kind === "table")!.table!;
    expect(re.rows.length).toBe(4);
    expect(re.cols.length).toBe(3);
    expect(text(re, 3, 1)).toBe("Cần Thơ");
    expect(text(re, 1, 0)).toBe("Mã");
    expect(re.rows.every((r) => r.cells.length === 3)).toBe(true);
    if (PYPPTX) {
      const py = pyTable(out, 0);
      expect(py.rows.length).toBe(4);
      expect(py.rows[3][1].text).toBe("Cần Thơ");
      expect(py.rows.every((r) => r.length === 3)).toBe(true);
    }
    if (SOFFICE) {
      const txt = libreText(out);
      expect(txt).toContain("Cần Thơ");
      expect(txt).toContain("1.250.000");
    }
  }, 180000);

  it("ô gộp sau khi lưu: python-pptx thấy ô neo và vùng che", async () => {
    const { deck, handle, shape } = await loadTable();
    shape.table = mergeCells(shape.table!, { r0: 1, c0: 0, r1: 2, c1: 1 });
    const out = await savePptx(deck, handle);
    const re = (await loadPptx(out)).deck.slides[0].shapes.find((s) => s.kind === "table")!.table!;
    expect(re.rows[1].cells[0]).toMatchObject({ span: 2, rowSpan: 2 });
    expect(re.rows[2].cells[1].merged).toBe(true);
    if (PYPPTX) {
      const py = pyTable(out, 0);
      expect(py.rows[1][0]).toMatchObject({ origin: true, span: [2, 2] });
      expect(py.rows[2][1].spanned).toBe(true);
      expect(py.rows[1][0].text).toContain("1.250.000");
    }
  });

  it("bảng mới chèn vào slide được tạo đúng, mở được bằng python-pptx và LibreOffice", async () => {
    const { deck, handle } = await loadTable();
    const t = setText(setText(newTable(3, 2, 6 * 914400, 3 * 370840), 0, 0, "Sản phẩm"), 1, 1, "Hàng mới về");
    const shape: Shape = { id: newId("sh"), kind: "table", name: "Bảng", x: 914400, y: 4 * 914400, w: 6 * 914400, h: 3 * 370840, rot: 0, editable: true, table: t };
    deck.slides[0].shapes.push(shape);
    const out = await savePptx(deck, handle);
    const shapes = (await loadPptx(out)).deck.slides[0].shapes.filter((s) => s.kind === "table");
    expect(shapes.length).toBe(2);
    const nt = shapes[1].table!;
    expect(nt.rows.length).toBe(3);
    expect(text(nt, 0, 0)).toBe("Sản phẩm");
    // Kiểu mặc định ghi bằng tableStyleId (Kiểu vừa 2 – Nhấn 1): tiêu đề màu nhấn, chữ trắng đậm.
    expect(nt.styleInfo?.styleId).toBe("{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}");
    expect(nt.rows[0].cells[0].styleFill).toBe("4472C4");
    expect(nt.rows[0].cells[0]).toMatchObject({ styleColor: "FFFFFF", styleBold: true });
    expect(nt.rows[1].cells[0].styleFill).toBe("CFD5EA");
    expect(nt.rows[2].cells[0].styleFill).toBe("E9EBF5");
    if (SOFFICE) expect(libreText(out)).toContain("Hàng mới về");
  }, 180000);

  it("ký tự đặc biệt và tiếng Việt trong ô được thoát đúng", async () => {
    const { deck, handle, shape } = await loadTable();
    shape.table = setText(shape.table!, 2, 1, `<b>&"Tổng"</b> 5%`);
    const out = await savePptx(deck, handle);
    const re = (await loadPptx(out)).deck.slides[0].shapes.find((s) => s.kind === "table")!.table!;
    expect(text(re, 2, 1)).toBe(`<b>&"Tổng"</b> 5%`);
  });
});
