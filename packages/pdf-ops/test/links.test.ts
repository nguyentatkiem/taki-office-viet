import { PDFArray, PDFDict, PDFDocument, PDFName, PDFRef, StandardFonts } from "pdf-lib";
import { describe, expect, it } from "vitest";
import { extractPages, mergePdfs, reorderPages } from "../src/index";

/** PDF n trang; trang 1 có liên kết nội bộ tới trang `to` (chỉ số 0). */
async function withLink(n: number, to: number): Promise<Uint8Array> {
  const doc = await PDFDocument.create();
  const font = await doc.embedFont(StandardFonts.Helvetica);
  for (let i = 0; i < n; i++) doc.addPage([300, 400]).drawText(`P${i + 1}`, { x: 20, y: 360, size: 20, font });
  const pages = doc.getPages();
  const link = doc.context.obj({ Type: "Annot", Subtype: "Link", Rect: [10, 10, 100, 40], Border: [0, 0, 0], Dest: [pages[to].ref, "Fit"] });
  pages[0].node.set(PDFName.of("Annots"), doc.context.obj([doc.context.register(link)]));
  return doc.save();
}

/** Trả về chỉ số trang (trong cây trang) mà liên kết đầu tiên trên trang `onPage` trỏ tới, hoặc null. */
async function linkTarget(bytes: Uint8Array, onPage: number): Promise<number | null | "orphan"> {
  const doc = await PDFDocument.load(bytes);
  const annots = doc.getPages()[onPage].node.lookupMaybe(PDFName.of("Annots"), PDFArray);
  if (!annots || annots.size() === 0) return null;
  const a = annots.lookup(0, PDFDict);
  const dest = a.lookup(PDFName.of("Dest"), PDFArray);
  const ref = dest.get(0) as PDFRef;
  const idx = doc.getPages().findIndex((p) => p.ref === ref || p.ref.toString() === ref.toString());
  return idx >= 0 ? idx : "orphan";
}

describe("liên kết nội bộ sau thao tác trang (#8)", () => {
  it("sắp xếp ngược giữ liên kết trỏ đúng trang trong cây", async () => {
    const src = await withLink(4, 3);
    const r = await reorderPages(src, [3, 2, 1, 0]);
    // trang 1 cũ giờ ở vị trí 3; đích (trang 4 cũ) giờ ở vị trí 0
    expect(await linkTarget(r.bytes, 3)).toBe(0);
  });
  it("trích trang giữ liên kết giữa các trang được trích", async () => {
    const r = await extractPages(await withLink(4, 2), [0, 2]);
    expect(await linkTarget(r.bytes, 0)).toBe(1);
    expect(r.warnings).not.toContain("linksRemoved");
  });
  it("liên kết tới trang không được trích bị gỡ kèm cảnh báo", async () => {
    const r = await extractPages(await withLink(4, 2), [0, 1]);
    expect(await linkTarget(r.bytes, 0)).toBeNull();
    expect(r.warnings).toContain("linksRemoved");
  });
  it("gộp hai tệp: liên kết của từng tệp trỏ đúng trang của chính nó", async () => {
    const r = await mergePdfs([await withLink(2, 1), await withLink(3, 2)]);
    expect(await linkTarget(r.bytes, 0)).toBe(1);
    expect(await linkTarget(r.bytes, 2)).toBe(4);
  });
});

describe("xóa ghi chú Text", () => {
  it("gỡ luôn Popup đi kèm", async () => {
    const { removeAnnotations } = await import("../src/index");
    const doc = await PDFDocument.create();
    const page = doc.addPage([300, 300]);
    const note = doc.context.register(doc.context.obj({ Type: "Annot", Subtype: "Text", Rect: [10, 10, 30, 30], Contents: "x" }));
    const popup = doc.context.register(doc.context.obj({ Type: "Annot", Subtype: "Popup", Rect: [40, 40, 200, 120], Parent: note }));
    doc.context.lookup(note, PDFDict).set(PDFName.of("Popup"), popup);
    page.node.set(PDFName.of("Annots"), doc.context.obj([note, popup]));
    const r = await removeAnnotations(await doc.save(), [{ page: 0, index: 0 }]);
    const re = await PDFDocument.load(r.bytes);
    expect(re.getPages()[0].node.lookupMaybe(PDFName.of("Annots"), PDFArray)?.size() ?? 0).toBe(0);
  });
});
