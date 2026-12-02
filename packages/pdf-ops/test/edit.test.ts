import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import fontkit from "@pdf-lib/fontkit";
import { PDFDocument, PDFName, StandardFonts, rgb } from "pdf-lib";
import { describe, expect, it } from "vitest";
import { applyPdfEdits, listPageObjects, parseContent, rebuildContent, serializeOp } from "../src";

/**
 * PDF-04 · sửa nội dung thật: kiểm bằng trình đọc độc lập (poppler pdftotext/pdfimages/pdffonts) rằng chữ/ảnh
 * thật sự đổi trong tệp (không phải lớp phủ) và phần còn lại của trang không đổi.
 */
const tmp = mkdtempSync(path.join(os.tmpdir(), "taki-pdfedit-"));
const fallbackFont = new Uint8Array(readFileSync(path.join(__dirname, "../assets/LiberationSans-Regular.ttf")));
const png = new Uint8Array(readFileSync(path.join(__dirname, "fixtures/ocr-vi.png")));

function tool(cmd: string, args: string[], bytes: Uint8Array): string {
  const f = path.join(tmp, `t-${Math.random().toString(36).slice(2)}.pdf`);
  writeFileSync(f, bytes);
  return execFileSync(cmd, [...args, f, ...(cmd === "pdftotext" ? ["-"] : [])], { encoding: "utf8" });
}
const text = (b: Uint8Array) => tool("pdftotext", ["-layout"], b);

async function sample(): Promise<Uint8Array> {
  const doc = await PDFDocument.create();
  doc.registerFontkit(fontkit);
  const page = doc.addPage([595, 842]);
  const helv = await doc.embedFont(StandardFonts.Helvetica);
  page.drawText("Hello Office", { x: 72, y: 760, size: 18, font: helv });
  page.drawText("Dong giu nguyen", { x: 72, y: 720, size: 12, font: helv, color: rgb(0.2, 0.2, 0.2) });
  const lib = await doc.embedFont(fallbackFont, { subset: true });
  page.drawText("Hà Nội tháng ba", { x: 72, y: 680, size: 14, font: lib });
  const img = await doc.embedPng(png);
  page.drawImage(img, { x: 300, y: 300, width: 200, height: 100 });
  return doc.save({ useObjectStreams: false });
}

describe("PDF-04 · liệt kê đối tượng trang", () => {
  it("tìm thấy từng dòng chữ (đúng chữ, vị trí, cỡ) và ảnh (khung đúng)", async () => {
    const b = await sample();
    const o = await listPageObjects(b, 0);
    const texts = o.runs.map((r) => r.text);
    expect(texts).toEqual(["Hello Office", "Dong giu nguyen", "Hà Nội tháng ba"]);
    const r0 = o.runs[0];
    expect(r0.decoded).toBe(true);
    expect(r0.box.x0).toBeCloseTo(72, 0);
    expect(r0.box.y0).toBeLessThan(760);
    expect(r0.box.y1).toBeGreaterThan(760 + 10);
    expect(r0.visualSize).toBeCloseTo(18, 1);
    // Bề rộng theo số đo Helvetica: "Hello Office" ở 18pt ≈ 100pt
    expect(r0.box.x1 - r0.box.x0).toBeGreaterThan(80);
    expect(r0.box.x1 - r0.box.x0).toBeLessThan(130);
    expect(o.images).toHaveLength(1);
    expect(o.images[0].box).toMatchObject({ x0: 300, y0: 300, x1: 500, y1: 400 });
    expect(o.contentHash).toMatch(/:/);
  });
});

describe("PDF-04 · sửa chữ", () => {
  it("sửa tại chỗ bằng phông gốc khi mã hóa được (Helvetica/WinAnsi) — dòng khác giữ nguyên", async () => {
    const b = await sample();
    const o = await listPageObjects(b, 0);
    const r = await applyPdfEdits(b, 0, [{ kind: "text", id: o.runs[0].id, text: "Chào Office" }], { contentHash: o.contentHash, fallbackFont });
    expect(r.inPlace).toBe(1);
    expect(r.substituted).toBe(0);
    const t = text(r.bytes);
    expect(t).toContain("Chào Office");
    expect(t).not.toContain("Hello Office");
    expect(t).toContain("Dong giu nguyen");
    expect(t).toContain("Hà Nội tháng ba");
    // Không thêm phông mới
    expect(tool("pdffonts", [], r.bytes)).not.toMatch(/LiberationSans.*\n.*LiberationSans/);
  });

  it("chữ tiếng Việt phông gốc không có → phông thay thế nhúng, đúng chỗ, xóa toán tử gốc", async () => {
    const b = await sample();
    const o = await listPageObjects(b, 0);
    const r = await applyPdfEdits(b, 0, [{ kind: "text", id: o.runs[0].id, text: "Xin chào Việt Nam — Độc lập" }], { contentHash: o.contentHash, fallbackFont });
    expect(r.substituted).toBe(1);
    const t = text(r.bytes);
    expect(t).toContain("Xin chào Việt Nam — Độc lập");
    expect(t).not.toContain("Hello");
    // Vị trí: đối tượng mới ở cùng chỗ, cùng cỡ
    const after = await listPageObjects(r.bytes, 0);
    const run = after.runs.find((x) => x.text.startsWith("Xin chào"))!;
    expect(run.box.x0).toBeCloseTo(72, 0);
    expect(run.visualSize).toBeCloseTo(18, 1);
    // Phông gốc được đặt lại sau chữ thay thế: các dòng sau vẫn dùng Helvetica
    expect(after.runs.find((x) => x.text === "Dong giu nguyen")?.baseFont).toBe("Helvetica");
  });

  it("phông nhúng subset: sửa bằng glyph có sẵn thì tại chỗ, thiếu glyph thì thay phông", async () => {
    const b = await sample();
    const o = await listPageObjects(b, 0);
    const id = o.runs[2].id;
    const same = await applyPdfEdits(b, 0, [{ kind: "text", id, text: "Nội Hà tháng" }], { contentHash: o.contentHash, fallbackFont });
    expect(same.inPlace).toBe(1);
    expect(text(same.bytes)).toContain("Nội Hà tháng");
    const missing = await applyPdfEdits(b, 0, [{ kind: "text", id, text: "Đà Nẵng" }], { contentHash: o.contentHash, fallbackFont });
    expect(missing.substituted).toBe(1);
    expect(text(missing.bytes)).toContain("Đà Nẵng");
  });

  it("xóa chữ: chữ biến mất thật khỏi tệp", async () => {
    const b = await sample();
    const o = await listPageObjects(b, 0);
    const r = await applyPdfEdits(b, 0, [{ kind: "deleteText", id: o.runs[1].id }], { contentHash: o.contentHash, fallbackFont });
    const t = text(r.bytes);
    expect(t).not.toContain("Dong giu nguyen");
    expect(t).toContain("Hello Office");
  });

  it("trang đã đổi (băm khác) → từ chối, không sửa nhầm toán tử", async () => {
    const b = await sample();
    await expect(applyPdfEdits(b, 0, [{ kind: "deleteText", id: 3 }], { contentHash: "deadbeef:1", fallbackFont })).rejects.toMatchObject({ code: "FILE_CHANGED" });
  });

  it("toán tử ' và \" giữ chuyển dòng khi xóa/thay", async () => {
    const doc = await PDFDocument.create();
    const page = doc.addPage([400, 400]);
    const f = doc.embedStandardFont(StandardFonts.Helvetica);
    const fk = page.node.newFontDictionary("F1", f.ref).asString();
    const cs = doc.context.stream("BT " + fk + " 12 Tf 14 TL 50 300 Td (Dong mot) Tj (Dong hai) ' 1 0 (Dong ba) \" ET");
    page.node.set(PDFName.of("Contents"), doc.context.register(cs));
    const b = await doc.save({ useObjectStreams: false });
    const o = await listPageObjects(b, 0);
    expect(o.runs.map((r) => r.text)).toEqual(["Dong mot", "Dong hai", "Dong ba"]);
    const yBefore = o.runs[2].box.y0;
    const r = await applyPdfEdits(b, 0, [{ kind: "deleteText", id: o.runs[1].id }], { contentHash: o.contentHash, fallbackFont });
    const after = await listPageObjects(r.bytes, 0);
    expect(after.runs.map((x) => x.text)).toEqual(["Dong mot", "Dong ba"]);
    expect(after.runs[1].box.y0).toBeCloseTo(yBefore, 3);
  });
});

describe("PDF-04 · sửa ảnh", () => {
  it("xóa ảnh: không còn ảnh trên trang", async () => {
    const b = await sample();
    const o = await listPageObjects(b, 0);
    expect(tool("pdfimages", ["-list"], b).trim().split("\n").length).toBe(3);
    const r = await applyPdfEdits(b, 0, [{ kind: "deleteImage", id: o.images[0].id }], { contentHash: o.contentHash, fallbackFont });
    expect(tool("pdfimages", ["-list"], r.bytes).trim().split("\n").length).toBe(2);
    expect(text(r.bytes)).toContain("Hello Office");
  });

  it("thay ảnh: giữ khung (tỉ lệ ảnh mới nằm gọn trong khung cũ)", async () => {
    const b = await sample();
    const o = await listPageObjects(b, 0);
    // Ảnh mới vuông 1 điểm ảnh.
    const tiny = Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGNgYGAAAAAEAAH2FzhVAAAAAElFTkSuQmCC", "base64");
    const r = await applyPdfEdits(b, 0, [{ kind: "replaceImage", id: o.images[0].id, bytes: new Uint8Array(tiny) }], { contentHash: o.contentHash, fallbackFont });
    const list = tool("pdfimages", ["-list"], r.bytes);
    expect(list).toMatch(/\s1\s+1\s+rgb/);
    const after = await listPageObjects(r.bytes, 0);
    const box = after.images[0].box;
    // khung cũ 200×100 → ảnh vuông 100×100 căn giữa
    expect(box.x1 - box.x0).toBeCloseTo(100, 3);
    expect(box.y1 - box.y0).toBeCloseTo(100, 3);
    expect(box.x0).toBeCloseTo(350, 3);
  });

  it("di chuyển/đổi kích thước ảnh tới khung mới", async () => {
    const b = await sample();
    const o = await listPageObjects(b, 0);
    const r = await applyPdfEdits(b, 0, [{ kind: "moveImage", id: o.images[0].id, box: { x0: 50, y0: 60, x1: 150, y1: 260 } }], { contentHash: o.contentHash, fallbackFont });
    const after = await listPageObjects(r.bytes, 0);
    const box = after.images[0].box;
    expect(box.x0).toBeCloseTo(50, 3);
    expect(box.y0).toBeCloseTo(60, 3);
    expect(box.x1).toBeCloseTo(150, 3);
    expect(box.y1).toBeCloseTo(260, 3);
  });
});

describe("PDF-04 · an toàn", () => {
  it("PDF mã hóa → yêu cầu mật khẩu, không sửa", async () => {
    const doc = await PDFDocument.create();
    doc.addPage();
    doc.context.trailerInfo.Encrypt = doc.context.register(doc.context.obj({ Filter: "Standard", V: 1, R: 2 }));
    const b = await doc.save({ useObjectStreams: false });
    await expect(listPageObjects(b, 0)).rejects.toMatchObject({ code: "PASSWORD_REQUIRED" });
  });

  it("luồng nội dung hỏng/ngẫu nhiên không làm treo hay ném lỗi lạ; ghi lại nguyên văn khi không sửa", () => {
    let seed = 7;
    const rnd = () => ((seed = (seed * 1103515245 + 12345) & 0x7fffffff) / 0x7fffffff);
    const alphabet = "()<>[]{}/%\\ \n\t0123456789.-+BTETTjTJcmqQDoBIIDEI abcdef";
    for (let k = 0; k < 400; k++) {
      const n = Math.floor(rnd() * 400);
      let s = "";
      for (let i = 0; i < n; i++) s += alphabet[Math.floor(rnd() * alphabet.length)];
      const b = new TextEncoder().encode(s);
      const ops = parseContent(b);
      // không sửa gì → byte y nguyên
      expect(rebuildContent(b, ops, new Map())).toEqual(b);
      for (const op of ops) serializeOp(op);
    }
  });

  it("chuỗi literal có thoát, mảng lồng, ảnh nội tuyến: đọc đúng và ghi lại đúng", () => {
    const src = new TextEncoder().encode("BT /F1 12 Tf (a\\(b\\)c\\101\\n) Tj [(x) -250 (y)] TJ ET BI /W 2 /H 1 /BPC 8 /CS /G ID \x01\x02 EI Q");
    const ops = parseContent(src);
    expect(ops.map((o) => o.op)).toEqual(["BT", "Tf", "Tj", "TJ", "ET", "BI", "Q"]);
    const tj = ops[2].operands[0];
    expect(tj.t === "str" && new TextDecoder().decode(tj.bytes)).toBe("a(b)cA\n");
    expect(ops[5].inlineData).toEqual(Uint8Array.of(1, 2));
  });
});
