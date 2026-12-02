import { PDFDocument, PDFName, StandardFonts } from "pdf-lib";
import { describe, expect, it } from "vitest";
import { addAnnotations, applyPageOps, deletePages, extractPages, listAnnotations, mergePdfs, pdfInfo, removeAnnotations, reorderPages, rotatePages } from "../src/index";

async function makePdf(n: number, label = "P"): Promise<Uint8Array> {
  const d = await PDFDocument.create();
  const font = await d.embedFont(StandardFonts.Helvetica);
  for (let i = 0; i < n; i++) {
    const p = d.addPage([200 + i, 300]);
    p.drawText(`${label}${i}`, { x: 20, y: 250, font, size: 12 });
  }
  return d.save();
}
const widths = async (b: Uint8Array) => (await pdfInfo(b)).pages.map((p) => p.width);

describe("pdf-ops", () => {
  it("info", async () => {
    const i = await pdfInfo(await makePdf(3));
    expect(i.pageCount).toBe(3);
    expect(i.hasForm).toBe(false);
    expect(i.hasSignature).toBe(false);
  });
  it("rotate", async () => {
    const r = await rotatePages(await makePdf(3), [1], 90);
    expect((await pdfInfo(r.bytes)).pages.map((p) => p.rotation)).toEqual([0, 90, 0]);
    const r2 = await rotatePages(r.bytes, [1], -180);
    expect((await pdfInfo(r2.bytes)).pages[1].rotation).toBe(270);
  });
  it("delete / reorder / extract / merge", async () => {
    const src = await makePdf(4);
    expect(await widths((await deletePages(src, [0, 2])).bytes)).toEqual([201, 203]);
    expect(await widths((await reorderPages(src, [3, 2, 1, 0])).bytes)).toEqual([203, 202, 201, 200]);
    expect(await widths((await extractPages(src, [2, 0])).bytes)).toEqual([202, 200]);
    expect((await pdfInfo((await mergePdfs([src, await makePdf(2)])).bytes)).pageCount).toBe(6);
    await expect(deletePages(src, [0, 1, 2, 3])).rejects.toThrow();
    await expect(reorderPages(src, [0, 0, 1, 2])).rejects.toThrow();
  });
  it("applyPageOps chuỗi thao tác", async () => {
    const r = await applyPageOps(await makePdf(3), [
      { kind: "delete", pages: [0] },
      { kind: "reorder", order: [1, 0] },
      { kind: "append", bytes: await makePdf(1) },
    ]);
    expect(await widths(r.bytes)).toEqual([202, 201, 200]);
  });
  it("annotations thật, tiếng Việt", async () => {
    const r = await addAnnotations(await makePdf(2), [
      { type: "highlight", page: 0, rects: [{ x: 20, y: 248, width: 40, height: 14 }] },
      { type: "note", page: 1, x: 50, y: 200, contents: "Ghi chú: kiểm tra số liệu đơn hàng" },
      { type: "square", page: 1, rect: { x: 10, y: 10, width: 50, height: 30 } },
      { type: "ink", page: 0, strokes: [[{ x: 1, y: 1 }, { x: 30, y: 40 }]] },
      { type: "underline", page: 0, rects: [{ x: 20, y: 248, width: 40, height: 14 }], opacity: 0.5 },
    ]);
    const list = await listAnnotations(r.bytes);
    expect(list.map((a) => a.subtype).sort()).toEqual(["Highlight", "Ink", "Square", "Text", "Underline"]);
    expect(list.find((a) => a.subtype === "Text")?.contents).toBe("Ghi chú: kiểm tra số liệu đơn hàng");
    const doc = await PDFDocument.load(r.bytes);
    const hl = doc.getPage(0).node.Annots()!.lookup(0) as import("pdf-lib").PDFDict;
    expect(hl.get(PDFName.of("QuadPoints"))).toBeTruthy();
    expect(hl.get(PDFName.of("AP"))).toBeTruthy();
    const rm = await removeAnnotations(r.bytes, [{ page: 1, index: 0 }]);
    expect((await listAnnotations(rm.bytes)).length).toBe(4);
  });
  it("cảnh báo form/outline/chữ ký", async () => {
    const d = await PDFDocument.create();
    d.addPage();
    d.addPage();
    const form = d.getForm();
    form.createTextField("ten").addToPage(d.getPage(0), { x: 10, y: 10 });
    const bytes = await d.save();
    expect((await pdfInfo(bytes)).hasForm).toBe(true);
    expect((await deletePages(bytes, [1])).warnings).toContain("formMayBeLost");
  });
  it("PDF hỏng", async () => {
    await expect(pdfInfo(new TextEncoder().encode("not a pdf"))).rejects.toMatchObject({ code: "INVALID_FILE" });
  });
});
