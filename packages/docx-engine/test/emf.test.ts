/** EMF/WMF → SVG (tệp dựng tay, dữ liệu hư cấu). */
import { describe, expect, it } from "vitest";
import JSZip from "jszip";
import { XMLValidator } from "fast-xml-parser";
import { DEFAULT_VECTOR_BUDGET, dibToBmp, emfToSvg, importDocx, VectorSession, vectorToSvgUri, wmfToSvg } from "../src/index";
import { mkDocx, SECT } from "./mini-docx";

/** Bộ ghi bản ghi EMF. */
function emf(records: number[][]): Uint8Array {
  const recs: Uint8Array[] = [];
  const rec = (type: number, body: number[], kinds: ("i" | "u" | "h" | "f")[] = []) => {
    const size = 8 + body.reduce((a, _v, i) => a + ((kinds[i] ?? "i") === "h" ? 2 : 4), 0);
    const padded = Math.ceil(size / 4) * 4;
    const b = new Uint8Array(padded);
    const dv = new DataView(b.buffer);
    dv.setUint32(0, type, true);
    dv.setUint32(4, padded, true);
    let o = 8;
    body.forEach((v, i) => {
      const k = kinds[i] ?? "i";
      if (k === "h") {
        dv.setUint16(o, v, true);
        o += 2;
      } else if (k === "f") {
        dv.setFloat32(o, v, true);
        o += 4;
      } else {
        if (k === "u") dv.setUint32(o, v >>> 0, true);
        else dv.setInt32(o, v, true);
        o += 4;
      }
    });
    return b;
  };
  // Header: bounds 0,0-199,99; frame; signature " EMF"; version; bytes; records; handles; reserved; nDesc; offDesc; nPal; device; mm.
  const header = rec(1, [0, 0, 199, 99, 0, 0, 5000, 2500, 0x464d4520, 0x10000, 0, 0, 4, 0, 0, 0, 1024, 768, 320, 240], ["i", "i", "i", "i", "i", "i", "i", "i", "u", "u", "u", "u", "h", "h", "u", "u", "u", "i", "i", "i", "i"]);
  for (const r of records) recs.push(rec(r[0], r.slice(1)));
  recs.unshift(header);
  recs.push(rec(14, [0, 0, 0]));
  const total = recs.reduce((a, r) => a + r.length, 0);
  const out = new Uint8Array(total);
  let o = 0;
  for (const r of recs) {
    out.set(r, o);
    o += r.length;
  }
  return out;
}

/** EXTTEXTOUTW với chuỗi UTF-16. */
function textRec(x: number, y: number, s: string): number[] {
  // type 84: bounds(4) gm exScale eyScale | ref.x ref.y nChars offString options rect(4) offDx | chuỗi
  const head = 8 + 16 + 12 + 8 + 4 + 4 + 4 + 16 + 4; // 76
  const words = [...s].map((c) => c.charCodeAt(0));
  const ints: number[] = [];
  for (let i = 0; i < words.length; i += 2) ints.push((words[i] ?? 0) | ((words[i + 1] ?? 0) << 16));
  return [84, 0, 0, 200, 100, 1, 0, 0, x, y, s.length, head, 0, 0, 0, 0, 0, 0, ...ints];
}

describe("EMF → SVG", () => {
  it("bút, cọ, đường gấp khúc, hình chữ nhật, ellipse, chữ, ảnh DIB", () => {
    // 1x1 BMP 24-bit: BITMAPINFOHEADER(40) + 4 byte điểm ảnh.
    const bmi = [40, 1, 1, 1 | (24 << 16), 0, 4, 0, 0, 0, 0];
    const bits = [0x0000ff];
    const sdOff = 80; // đầu BITMAPINFO tính từ đầu bản ghi
    const stretch = [81, 0, 0, 10, 10, 20, 20, 0, 0, 1, 1, sdOff, 40, sdOff + 40, 4, 0, 0x00cc0020, 50, 30, ...bmi, ...bits];
    const bytes = emf([
      [38, 1, 0, 3, 0, 0x0000ff], // CREATEPEN #1 đỏ, rộng 3
      [37, 1],
      [39, 2, 0, 0x00ff00, 0], // CREATEBRUSHINDIRECT #2 xanh lá
      [37, 2],
      [4, 0, 0, 0, 0, 3, 0, 0, 100, 0, 100, 50], // POLYLINE 3 điểm
      [43, 10, 10, 60, 40], // RECTANGLE
      [42, 100, 10, 150, 60], // ELLIPSE
      [24, 0x000080], // SETTEXTCOLOR
      textRec(20, 80, "Xin chào"),
      stretch,
    ]);
    const r = emfToSvg(bytes)!;
    expect(r).not.toBeNull();
    expect(r.svg).toContain('viewBox="0 0 199 99"');
    expect(r.svg).toContain('<polyline points="0,0 100,0 100,50" fill="none" stroke="#ff0000" stroke-width="3"');
    expect(r.svg).toContain('<rect x="10" y="10" width="50" height="30" fill="#00ff00"');
    expect(r.svg).toContain("<ellipse");
    expect(r.svg).toMatch(/<text[^>]*fill="#800000"[^>]*>Xin chào<\/text>/);
    expect(r.svg).toMatch(/<image x="20" y="20" width="50" height="30"[^>]*href="data:image\/bmp;base64,/);
    expect(XMLValidator.validate(r.svg)).toBe(true);
  });

  it("biến đổi window/viewport và world transform", () => {
    const bytes = emf([
      [17, 8], // MM_ANISOTROPIC
      [9, 1000, 1000], // window ext
      [11, 100, 100], // viewport ext
      [35, ...[2, 0, 0, 2, 0, 0]], // world: ×2 (float bên dưới)
      [3, 0, 0, 0, 0, 3, 0, 0, 500, 0, 0, 500], // POLYGON
    ]);
    // Bản ghi 35 cần float: ghi lại 6 float.
    const dv = new DataView(bytes.buffer);
    let off = 0;
    while (off < bytes.length) {
      const t = dv.getUint32(off, true);
      if (t === 35) [2, 0, 0, 2, 0, 0].forEach((v, k) => dv.setFloat32(off + 8 + k * 4, v, true));
      off += dv.getUint32(off + 4, true);
    }
    const r = emfToSvg(bytes)!;
    expect(r.svg).toContain('<polygon points="0,0 100,0 0,100"');
  });

  it("ngân sách: quá nhiều bản ghi / không phải EMF → null", () => {
    const many = emf(Array.from({ length: 50 }, () => [43, 0, 0, 5, 5]));
    expect(emfToSvg(many, { maxBytes: 1e7, maxRecords: 10, maxElements: 1000, maxMs: 1000 })).toBeNull();
    expect(emfToSvg(new Uint8Array(200))).toBeNull();
    const capped = emfToSvg(many, { maxBytes: 1e7, maxRecords: 1000, maxElements: 5, maxMs: 1000 })!;
    expect((capped.svg.match(/<rect/g) ?? []).length).toBe(5);
  });
});

describe("WMF → SVG", () => {
  it("tệp placeable: khung, đa giác, chữ", () => {
    const words: number[] = [];
    const rec = (fn: number, params: number[]) => {
      words.push((3 + params.length) & 0xffff, (3 + params.length) >>> 16, fn, ...params);
    };
    // Header 9 từ: type=1, hdrSize=9, version=0x300, size(2), nObjects, maxRecord(2), nParams.
    words.push(1, 9, 0x300, 0, 0, 1, 0, 0, 0);
    rec(0x020c, [100, 200]); // SETWINDOWEXT y=100 x=200
    rec(0x020b, [0, 0]);
    rec(0x02fc, [0, 0x00ff, 0x0000, 0]); // brush đỏ (COLORREF 0x0000ff)
    rec(0x012d, [0]);
    rec(0x0324, [3, 0, 0, 200, 0, 100, 100]); // POLYGON
    const txt = [..."Hi"].map((c) => c.charCodeAt(0));
    rec(0x0521, [2, txt[0] | (txt[1] << 8), 50, 20]); // TEXTOUT "Hi" tại (20,50)
    rec(0x0000, []);
    const body = new Uint8Array(words.length * 2);
    const dv = new DataView(body.buffer);
    words.forEach((w, i) => dv.setUint16(i * 2, w, true));
    const place = new Uint8Array(22);
    const pv = new DataView(place.buffer);
    pv.setUint32(0, 0x9ac6cdd7, true);
    [0, 0, 200, 100].forEach((v, i) => pv.setInt16(6 + i * 2, v, true));
    pv.setUint16(14, 1440, true);
    const file = new Uint8Array(place.length + body.length);
    file.set(place);
    file.set(body, place.length);
    const r = wmfToSvg(file)!;
    expect(r.svg).toContain('viewBox="0 0 200 100"');
    expect(r.svg).toContain('<polygon points="0,0 200,0 100,100" fill="#ff0000"');
    expect(r.svg).toMatch(/<text[^>]*>Hi<\/text>/);
    expect(XMLValidator.validate(r.svg)).toBe(true);
  });
});

describe("mở DOCX có ảnh EMF", () => {
  it("ảnh EMF hiển thị dạng SVG; tệp hỏng → ô thay thế", async () => {
    const good = emf([[43, 10, 10, 60, 40]]);
    const NS = 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';
    const drawing = (rid: string) => `<w:r><w:drawing><wp:inline ${NS}><wp:extent cx="914400" cy="457200"/><wp:docPr id="1" name="Anh"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="a.emf"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rid}"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
    const src = await mkDocx(
      `<w:p>${drawing("rIdE")}</w:p><w:p>${drawing("rIdB")}</w:p>${SECT()}`,
      { "word/media/a.emf": good as unknown as string, "word/media/b.emf": new Uint8Array(100) as unknown as string },
      '<Relationship Id="rIdE" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/a.emf"/><Relationship Id="rIdB" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/b.emf"/>',
      '<Default Extension="emf" ContentType="image/x-emf"/>',
    );
    const zip = await JSZip.loadAsync(src);
    expect(zip.file("word/media/a.emf")).toBeTruthy();
    const r = await importDocx(src, { fidelity: true });
    const imgs = [...r.html.matchAll(/<img\b[^>]*>/g)].map((m) => m[0]);
    expect(imgs.length).toBe(2);
    expect(imgs[0]).toContain('data-tk-vector="1"');
    expect(imgs[0]).toContain("data:image/svg+xml;base64,");
    expect(imgs[1]).toContain('data-tk-vector="0"');
    expect(r.html).not.toContain("image/x-emf");
    expect(vectorToSvgUri(good, "emf")).toMatch(/^data:image\/svg\+xml;base64,/);
  });
});

// ---- Chống DoS (bản ghi độc hại, tệp dựng tay) ----

function wmfWrap(records: Uint8Array): Uint8Array {
  const out = new Uint8Array(40 + records.length);
  const dv = new DataView(out.buffer);
  dv.setUint32(0, 0x9ac6cdd7, true);
  dv.setInt16(10, 100, true);
  dv.setInt16(12, 100, true);
  dv.setUint16(22, 1, true);
  dv.setUint16(24, 9, true);
  out.set(records, 40);
  return out;
}

/** N bản ghi META_POLYPOLYGON 8 byte khai nPolys = 0xFFFF (đọc vượt bản ghi nếu không kiểm độ dài). */
function slowWmf(n: number): Uint8Array {
  const recs = new Uint8Array(n * 8);
  const dv = new DataView(recs.buffer);
  for (let k = 0; k < n; k++) {
    dv.setUint32(k * 8, 4, true);
    dv.setUint16(k * 8 + 4, 0x0538, true);
    dv.setUint16(k * 8 + 6, 0xffff, true);
  }
  return wmfWrap(recs);
}

function emfHead(): Uint8Array {
  const b = new Uint8Array(88);
  const dv = new DataView(b.buffer);
  dv.setUint32(0, 1, true);
  dv.setUint32(4, 88, true);
  dv.setInt32(16, 1000, true);
  dv.setInt32(20, 1000, true);
  dv.setUint32(40, 0x464d4520, true);
  return b;
}

/** Một EMR_POLYLINE16 với n điểm. */
function bigPolyEmf(n: number): Uint8Array {
  const h = emfHead();
  const size = 28 + n * 4;
  const out = new Uint8Array(h.length + size);
  out.set(h);
  const dv = new DataView(out.buffer, h.length);
  dv.setUint32(0, 87, true);
  dv.setUint32(4, size, true);
  dv.setUint32(24, n, true);
  for (let k = 0; k < n; k++) {
    dv.setInt16(28 + k * 4, (k % 2000) - 1000, true);
    dv.setInt16(30 + k * 4, ((k * 7) % 2000) - 1000, true);
  }
  return out;
}

describe("EMF/WMF chống DoS", () => {
  it("WMF POLYPOLYGON khai số đa giác vượt bản ghi: bỏ qua nhanh, không đọc tràn", () => {
    const t0 = Date.now();
    wmfToSvg(slowWmf(40000));
    expect(Date.now() - t0).toBeLessThan(1000);
  });

  it("một bản ghi POLYLINE16 3 triệu điểm: vượt trần điểm → null nhanh, không dựng SVG khổng lồ", () => {
    const bytes = bigPolyEmf(3_000_000);
    const t0 = Date.now();
    const uri = vectorToSvgUri(bytes, "emf", { maxBytes: 13 * 1024 * 1024, maxRecords: 200000, maxElements: 40000, maxMs: 50 });
    expect(uri).toBeNull();
    expect(Date.now() - t0).toBeLessThan(1500);
  });

  it("trần ký tự SVG: nhiều đoạn thẳng vượt maxSvgChars → null", () => {
    expect(vectorToSvgUri(bigPolyEmf(20000), "emf", { ...DEFAULT_VECTOR_BUDGET, maxSvgChars: 10_000 })).toBeNull();
    expect(vectorToSvgUri(bigPolyEmf(20000), "emf")).toMatch(/^data:image\/svg\+xml/);
  });

  it("phiên tài liệu: 8 tham chiếu cùng một WMF độc → chuyển một lần (bộ nhớ đệm theo băm), nhập nhanh", async () => {
    const slow = slowWmf(40000);
    const NS = 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';
    const drawing = `<w:r><w:drawing><wp:inline ${NS}><wp:extent cx="914400" cy="457200"/><wp:docPr id="1" name="Anh"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="a.wmf"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdE"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
    const body = Array.from({ length: 8 }, () => `<w:p>${drawing}</w:p>`).join("") + SECT();
    const src = await mkDocx(body, { "word/media/a.wmf": slow as unknown as string }, '<Relationship Id="rIdE" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/a.wmf"/>', '<Default Extension="wmf" ContentType="image/x-wmf"/>');
    const t0 = Date.now();
    const r = await importDocx(src, { fidelity: true });
    expect(Date.now() - t0).toBeLessThan(8000);
    expect(r.html).toContain("data-tk-vector");
  }, 60000);

  it("VectorSession: hạn chót chung cho cả tài liệu; kết quả lặp lấy từ bộ nhớ đệm", () => {
    const s = new VectorSession(-1);
    expect(s.uri(bigPolyEmf(10), "emf")).toBeNull(); // hết giờ ngay
    const s2 = new VectorSession(4000);
    const a = s2.uri(bigPolyEmf(10), "emf");
    expect(a).toMatch(/^data:image\/svg\+xml/);
    expect(s2.uri(bigPolyEmf(10), "emf")).toBe(a);
  });

  it("ảnh DIB khai kích thước khổng lồ bị từ chối (không cấp phát)", () => {
    const dib = new Uint8Array(40);
    const dv = new DataView(dib.buffer);
    dv.setUint32(0, 40, true);
    dv.setInt32(4, 100000, true);
    dv.setInt32(8, 100000, true);
    dv.setUint16(12, 1, true);
    dv.setUint16(14, 32, true);
    expect(dibToBmp(dib, new Uint8Array(16))).toBeNull();
  });

  it("phông/chữ chứa ký tự HTML được thoát; SVG hợp lệ", () => {
    const h = emfHead();
    const font = new Uint8Array(108);
    const fv = new DataView(font.buffer);
    fv.setUint32(0, 82, true);
    fv.setUint32(4, font.length, true);
    fv.setUint32(8, 1, true);
    fv.setInt32(12, -20, true);
    const face = '"><script>x</script>';
    for (let k = 0; k < face.length; k++) fv.setUint16(40 + k * 2, face.charCodeAt(k), true);
    const sel = new Uint8Array(12);
    const sv = new DataView(sel.buffer);
    sv.setUint32(0, 37, true);
    sv.setUint32(4, 12, true);
    sv.setUint32(8, 1, true);
    const txt = '<img src=x onerror=alert(1)>&"';
    const tr = new Uint8Array(Math.ceil((76 + txt.length * 2 + 4) / 4) * 4);
    const tv = new DataView(tr.buffer);
    tv.setUint32(0, 84, true);
    tv.setUint32(4, tr.length, true);
    tv.setInt32(36, 10, true);
    tv.setInt32(40, 10, true);
    tv.setUint32(44, txt.length, true);
    tv.setUint32(48, 76, true);
    for (let k = 0; k < txt.length; k++) tv.setUint16(76 + k * 2, txt.charCodeAt(k), true);
    const all = new Uint8Array(h.length + font.length + sel.length + tr.length);
    all.set(h);
    all.set(font, h.length);
    all.set(sel, h.length + font.length);
    all.set(tr, h.length + font.length + sel.length);
    const r = emfToSvg(all)!;
    expect(XMLValidator.validate(r.svg)).toBe(true);
    expect(r.svg).not.toContain("<script");
    expect(r.svg).not.toContain("<img");
  });
});
