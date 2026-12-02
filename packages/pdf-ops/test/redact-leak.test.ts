import { inflateSync } from "node:zlib";
import { PDFArray, PDFDict, PDFDocument, PDFName, PDFRawStream, PDFString, StandardFonts } from "pdf-lib";
import { describe, expect, it } from "vitest";
import { replacePagesWithImages } from "../src/redact";

const PNG = Uint8Array.from(atob("iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAYAAABytg0kAAAAEklEQVR4nGNgYGD4z8DAwMAAAAQAAa5DP5wAAAAASUVORK5CYII="), (c) => c.charCodeAt(0));
const hex = (s: string) => Buffer.from(s, "latin1").toString("hex").toUpperCase();

/** Toàn bộ nội dung tệp: byte thô + mọi stream giải nén bằng zlib của Node (độc lập với pdf-lib). */
function everything(bytes: Uint8Array): string {
  const raw = Buffer.from(bytes).toString("latin1");
  let s = raw;
  const re = /stream\r?\n/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(raw))) {
    const start = m.index + m[0].length;
    const end = raw.indexOf("endstream", start);
    if (end < 0) break;
    try {
      s += inflateSync(Buffer.from(raw.slice(start, end), "latin1")).toString("latin1");
    } catch {
      /* stream không nén */
    }
  }
  return s.toUpperCase();
}

async function orphanPages(bytes: Uint8Array): Promise<number> {
  const d = await PDFDocument.load(bytes);
  const tree = new Set(d.getPages().map((p) => p.ref.toString()));
  let n = 0;
  for (const [ref, obj] of d.context.enumerateIndirectObjects()) if (obj instanceof PDFDict && obj.get(PDFName.of("Type"))?.toString() === "/Page" && !tree.has(ref.toString())) n++;
  return n;
}

describe("che dữ liệu không rò rỉ trang bị che", () => {
  it("trường biểu mẫu có widget trên cả trang bị che và trang giữ", async () => {
    const doc = await PDFDocument.create();
    const f = await doc.embedFont(StandardFonts.Helvetica);
    const p0 = doc.addPage([400, 400]);
    p0.drawText("TOPSECRETP0", { x: 50, y: 300, font: f });
    const p1 = doc.addPage([400, 400]);
    p1.drawText("PUBLICP1", { x: 50, y: 300, font: f });
    const t = doc.getForm().createTextField("ten");
    t.setText("SECRETVALUE");
    t.addToPage(p0, { x: 50, y: 50, width: 100, height: 20 });
    t.addToPage(p1, { x: 50, y: 50, width: 100, height: 20 });
    for (const [w, p] of t.acroField.getWidgets().map((w, i) => [w, i === 0 ? p0 : p1] as const)) w.dict.set(PDFName.of("P"), p.ref);
    const r = await replacePagesWithImages(await doc.save({ useObjectStreams: false }), [{ index: 0, image: PNG, mime: "image/png" }]);
    const all = everything(r.bytes);
    expect(all).not.toContain(hex("TOPSECRETP0"));
    expect(all).not.toContain("TOPSECRETP0");
    expect(all).not.toContain("SECRETVALUE");
    expect(await orphanPages(r.bytes)).toBe(0);
    expect((await PDFDocument.load(r.bytes)).getPageCount()).toBe(2);
    expect(r.warnings).toContain("formMayBeLost");
  });

  it("chú thích trả lời (/IRT) trỏ tới chú thích trên trang bị che", async () => {
    const doc = await PDFDocument.create();
    const f = await doc.embedFont(StandardFonts.Helvetica);
    const p0 = doc.addPage([400, 400]);
    p0.drawText("TOPSECRETQ0", { x: 50, y: 300, font: f });
    const p1 = doc.addPage([400, 400]);
    const a0 = doc.context.register(doc.context.obj({ Type: "Annot", Subtype: "Text", Rect: [0, 0, 10, 10], Contents: PDFString.of("SECRETNOTE"), P: p0.ref }));
    p0.node.set(PDFName.of("Annots"), doc.context.obj([a0]));
    const a1 = doc.context.register(doc.context.obj({ Type: "Annot", Subtype: "Text", Rect: [0, 0, 10, 10], Contents: PDFString.of("reply"), IRT: a0, P: p1.ref }));
    p1.node.set(PDFName.of("Annots"), doc.context.obj([a1]));
    const r = await replacePagesWithImages(await doc.save({ useObjectStreams: false }), [{ index: 0, image: PNG, mime: "image/png" }]);
    const all = everything(r.bytes);
    expect(all).not.toContain(hex("TOPSECRETQ0"));
    expect(all).not.toContain("SECRETNOTE");
    expect(await orphanPages(r.bytes)).toBe(0);
    // Chú thích trả lời vẫn còn trên trang giữ (chỉ mất liên kết /IRT).
    expect(all).toContain("REPLY");
  });

  it("liên kết nội bộ tới trang bị che bị gỡ, liên kết URI được giữ", async () => {
    const doc = await PDFDocument.create();
    const f = await doc.embedFont(StandardFonts.Helvetica);
    const p0 = doc.addPage([400, 400]);
    p0.drawText("TOPSECRETL0", { x: 50, y: 300, font: f });
    const p1 = doc.addPage([400, 400]);
    const go = doc.context.register(doc.context.obj({ Type: "Annot", Subtype: "Link", Rect: [0, 0, 10, 10], Dest: [p0.ref, PDFName.of("Fit")] }));
    const uri = doc.context.register(doc.context.obj({ Type: "Annot", Subtype: "Link", Rect: [20, 0, 30, 10], A: { S: "URI", URI: PDFString.of("https://example.com/") } }));
    p1.node.set(PDFName.of("Annots"), doc.context.obj([go, uri]));
    const r = await replacePagesWithImages(await doc.save({ useObjectStreams: false }), [{ index: 0, image: PNG, mime: "image/png" }]);
    expect(everything(r.bytes)).not.toContain(hex("TOPSECRETL0"));
    const out = await PDFDocument.load(r.bytes);
    const annots = out.getPage(1).node.lookupMaybe(PDFName.of("Annots"), PDFArray);
    expect(annots?.size()).toBe(1);
    expect(everything(r.bytes)).toContain("HTTPS://EXAMPLE.COM/");
    expect(r.warnings).toContain("linksRemoved");
  });

  it("không chép tiêu đề tài liệu (có thể chứa nội dung bị che)", async () => {
    const doc = await PDFDocument.create();
    doc.setTitle("TIEUDEMAT");
    doc.addPage([200, 200]);
    const r = await replacePagesWithImages(await doc.save({ useObjectStreams: false }), [{ index: 0, image: PNG, mime: "image/png" }]);
    expect(everything(r.bytes)).not.toContain("TIEUDEMAT");
  });

  it("trang có CropBox khác MediaBox dùng kích thước CropBox", async () => {
    const doc = await PDFDocument.create();
    const p = doc.addPage([600, 800]);
    p.setCropBox(100, 100, 200, 200);
    const r = await replacePagesWithImages(await doc.save(), [{ index: 0, image: PNG, mime: "image/png" }]);
    expect((await PDFDocument.load(r.bytes)).getPage(0).getSize()).toEqual({ width: 200, height: 200 });
  });

  it("trang xoay 90° có CropBox: kích thước hiển thị đảo chiều", async () => {
    const doc = await PDFDocument.create();
    const p = doc.addPage([600, 800]);
    p.setCropBox(0, 0, 300, 500);
    p.setRotation({ type: "degrees", angle: 90 } as never);
    const r = await replacePagesWithImages(await doc.save(), [{ index: 0, image: PNG, mime: "image/png" }]);
    expect((await PDFDocument.load(r.bytes)).getPage(0).getSize()).toEqual({ width: 500, height: 300 });
  });

  it("không có stream nén nào còn chứa văn bản trang bị che", async () => {
    const doc = await PDFDocument.create();
    const f = await doc.embedFont(StandardFonts.Helvetica);
    const p0 = doc.addPage([400, 400]);
    p0.drawText("TOPSECRETZ0", { x: 50, y: 300, font: f });
    doc.addPage([400, 400]);
    const r = await replacePagesWithImages(await doc.save({ useObjectStreams: true }), [{ index: 0, image: PNG, mime: "image/png" }]);
    const out = await PDFDocument.load(r.bytes);
    let found = false;
    for (const [, obj] of out.context.enumerateIndirectObjects()) {
      if (obj instanceof PDFRawStream) {
        try {
          if (inflateSync(Buffer.from(obj.contents)).toString("latin1").includes(hex("TOPSECRETZ0"))) found = true;
        } catch {
          if (Buffer.from(obj.contents).toString("latin1").includes(hex("TOPSECRETZ0"))) found = true;
        }
      }
    }
    expect(found).toBe(false);
  });
});
