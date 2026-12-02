import JSZip from "jszip";
import { resolver, type FillImages, type FillOptions, type FillValues } from "./fields";
import { fitBox, imageSize } from "./image";
import { addImagePart, readXml, writeXml } from "./opc";
import { collectOwn, replaceInTextNodes, setTextNodeValue, walk } from "./text";
import { attr, el, find, findAll, setAttr, type XEl } from "./xml";

/** Các part có nội dung văn bản trong DOCX. */
export function docxTextParts(zip: JSZip): string[] {
  return Object.keys(zip.files).filter((n) => /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/.test(n));
}

/** Đặt văn bản vào w:t; xuống dòng (\n) thành <w:br/> trong cùng run. */
function setRunText(t: XEl, value: string, parentOf: Map<XEl, XEl>) {
  if (!value.includes("\n")) return setTextNodeValue(t, value);
  const run = parentOf.get(t);
  if (!run) return setTextNodeValue(t, value.replace(/\n/g, " "));
  const lines = value.split("\n");
  const idx = run.children.indexOf(t);
  const seq: XEl[] = [];
  lines.forEach((line, i) => {
    if (i > 0) seq.push(el("w:br"));
    const nt = el("w:t", { "xml:space": "preserve" });
    setTextNodeValue(nt, line);
    seq.push(nt);
  });
  run.children.splice(idx, 1, ...seq);
}

const LOGO_RE = /\{\{\s*([\w.]+)\s*\}\}/;

/**
 * Điền placeholder vào DOCX. Luôn trả về gói mới — bytes đầu vào (mẫu gốc) không bị đổi.
 * Ảnh: drawing có mô tả/tiêu đề "{{khóa}}" (ví dụ {{company.logo}}) được thay ảnh, giữ tỉ lệ trong khung;
 * không có ảnh thì xóa drawing giữ chỗ.
 */
export async function fillDocx(bytes: Uint8Array, values: FillValues, images: FillImages = {}, opts: FillOptions = {}): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes.slice());
  const resolve = resolver(values, opts);
  for (const part of docxTextParts(zip)) {
    const doc = await readXml(zip, part);
    if (!doc) continue;
    const parentOf = new Map<XEl, XEl>();
    walk(doc.root, (n, p) => {
      if (p) parentOf.set(n, p);
    });
    for (const p of findAll(doc.root, "w:p")) {
      const ts = collectOwn(p, "w:t", "w:p");
      replaceInTextNodes(ts, resolve, (t, v) => setRunText(t, v, parentOf));
    }
    // Ảnh giữ chỗ
    for (const drawing of findAll(doc.root, "w:drawing")) {
      const docPr = find(drawing, "wp:docPr");
      const label = `${attr(docPr, "descr") ?? ""} ${attr(docPr, "title") ?? ""}`;
      const m = LOGO_RE.exec(label);
      if (!m || !docPr) continue;
      const img = images[m[1]];
      if (!img) {
        if (opts.missing === "keep") continue;
        // Xóa run chứa drawing (không để lại khung “LOGO” trong tài liệu thật).
        const run = parentOf.get(drawing);
        const runParent = run ? parentOf.get(run) : undefined;
        if (run && runParent) runParent.children.splice(runParent.children.indexOf(run), 1);
        continue;
      }
      const rId = await addImagePart(zip, part, "word/media", img.bytes, img.mime);
      const blip = find(drawing, "a:blip");
      if (blip) setAttr(blip, "r:embed", rId);
      const extent = find(drawing, "wp:extent");
      const cx = Number(attr(extent, "cx") ?? 0);
      const cy = Number(attr(extent, "cy") ?? 0);
      const fit = fitBox(cx, cy, imageSize(img.bytes));
      if (extent) {
        setAttr(extent, "cx", fit.w);
        setAttr(extent, "cy", fit.h);
      }
      const ext = find(find(drawing, "pic:spPr") ?? drawing, "a:ext");
      if (ext) {
        setAttr(ext, "cx", fit.w);
        setAttr(ext, "cy", fit.h);
      }
      setAttr(docPr, "descr", "Logo");
      if (attr(docPr, "title")) setAttr(docPr, "title", "Logo");
    }
    writeXml(zip, part, doc);
  }
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

/** Liệt kê khóa placeholder trong DOCX (chữ và ảnh). */
export async function listDocxPlaceholders(bytes: Uint8Array): Promise<string[]> {
  const zip = await JSZip.loadAsync(bytes.slice());
  const keys = new Set<string>();
  for (const part of docxTextParts(zip)) {
    const doc = await readXml(zip, part);
    if (!doc) continue;
    for (const p of findAll(doc.root, "w:p")) {
      const text = collectOwn(p, "w:t", "w:p").map((t) => t.children.map((c) => (c.type === "text" ? c.raw : "")).join("")).join("");
      for (const m of text.matchAll(/\{\{\s*([\w.]+)\s*\}\}/g)) keys.add(m[1]);
    }
    for (const docPr of findAll(doc.root, "wp:docPr")) {
      const m = LOGO_RE.exec(`${attr(docPr, "descr") ?? ""} ${attr(docPr, "title") ?? ""}`);
      if (m) keys.add(m[1]);
    }
  }
  return [...keys];
}
