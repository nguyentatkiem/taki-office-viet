// Hồi quy tự kiểm tra 0.7: chữ RTL (Do Thái) thêm vào PDF phải được nhận lại là khối "đã thêm" sau khi lưu.
import { readFileSync } from "node:fs";
import path from "node:path";
import { PDFDocument, PDFName } from "pdf-lib";
import { describe, expect, it } from "vitest";
import { applyPdfEdits, listPageObjects } from "../src";

const fallbackFont = new Uint8Array(readFileSync(path.join(__dirname, "../assets/LiberationSans-Regular.ttf")));
const monoFont = new Uint8Array(readFileSync(path.join(__dirname, "../assets/JetBrainsMono-Regular.ttf")));
const latin1 = (s: string) => Uint8Array.from(s, (c) => c.charCodeAt(0));

async function blank() {
  const doc = await PDFDocument.create();
  const page = doc.addPage([400, 300]);
  page.node.set(PDFName.of("Contents"), doc.context.register(doc.context.flateStream(latin1("0 0 m"))));
  return doc.save();
}

describe("thêm chữ RTL", () => {
  for (const text of ["שלום עולם", "שלום abc 12"]) {
    it(`"${text}": đọc lại là khối đã thêm, xóa được`, async () => {
      const b = await blank();
      const o = await listPageObjects(b, 0);
      const r = await applyPdfEdits(b, 0, [{ kind: "addText", box: { x0: 20, y0: 100, x1: 380, y1: 140 }, text, font: "sans" }], { contentHash: o.contentHash, fallbackFont, monoFont });
      const l = await listPageObjects(r.bytes, 0);
      expect(l.added.map((a) => a.text)).toEqual([text]);
      const d = await applyPdfEdits(r.bytes, 0, [{ kind: "deleteAdded", id: l.added[0].id }], { contentHash: l.contentHash, fallbackFont, monoFont });
      expect((await listPageObjects(d.bytes, 0)).added).toEqual([]);
    });
  }
});
