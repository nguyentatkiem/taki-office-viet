import JSZip from "jszip";
import { resolver, type FillImages, type FillOptions, type FillValues } from "./fields";
import { fitBox, imageSize } from "./image";
import { addImagePart, readXml, writeXml } from "./opc";
import { collectOwn, replaceInTextNodes, setTextNodeValue, walk } from "./text";
import { attr, find, findAll, setAttr, type XEl } from "./xml";

const KEY_RE = /\{\{\s*([\w.]+)\s*\}\}/;

export function pptxSlideParts(zip: JSZip): string[] {
  return Object.keys(zip.files)
    .filter((n) => /^ppt\/(slides\/slide\d+|notesSlides\/notesSlide\d+)\.xml$/.test(n))
    .sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
}

/** Điền placeholder trong các slide (chữ và ảnh tên/mô tả "{{khóa}}"). Mẫu gốc không đổi. */
export async function fillPptx(bytes: Uint8Array, values: FillValues, images: FillImages = {}, opts: FillOptions = {}): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes.slice());
  const resolve = resolver(values, opts);
  for (const part of pptxSlideParts(zip)) {
    const doc = await readXml(zip, part);
    if (!doc) continue;
    for (const p of findAll(doc.root, "a:p")) {
      const ts = collectOwn(p, "a:t", "a:p");
      // Trong slide, xuống dòng trong giá trị thành khoảng trắng (a:br là cấp đoạn).
      replaceInTextNodes(ts, (k) => resolve(k)?.replace(/\r?\n/g, " "), (t, v) => setTextNodeValue(t, v, ""));
    }
    const parentOf = new Map<XEl, XEl>();
    walk(doc.root, (n, pp) => {
      if (pp) parentOf.set(n, pp);
    });
    for (const pic of findAll(doc.root, "p:pic")) {
      const c = find(pic, "p:cNvPr");
      const m = KEY_RE.exec(`${attr(c, "name") ?? ""} ${attr(c, "descr") ?? ""}`);
      if (!m || !c) continue;
      const img = images[m[1]];
      if (!img) {
        if (opts.missing === "keep") continue;
        const parent = parentOf.get(pic);
        if (parent) parent.children.splice(parent.children.indexOf(pic), 1);
        continue;
      }
      const rId = await addImagePart(zip, part, "ppt/media", img.bytes, img.mime);
      const blip = find(pic, "a:blip");
      if (blip) setAttr(blip, "r:embed", rId);
      const xfrm = find(find(pic, "p:spPr"), "a:xfrm");
      const off = find(xfrm, "a:off");
      const ext = find(xfrm, "a:ext");
      if (off && ext) {
        const fit = fitBox(Number(attr(ext, "cx") ?? 0), Number(attr(ext, "cy") ?? 0), imageSize(img.bytes));
        setAttr(off, "x", Number(attr(off, "x") ?? 0) + fit.dx);
        setAttr(off, "y", Number(attr(off, "y") ?? 0) + fit.dy);
        setAttr(ext, "cx", fit.w);
        setAttr(ext, "cy", fit.h);
      }
      setAttr(c, "name", "Logo");
      setAttr(c, "descr", "Logo");
    }
    writeXml(zip, part, doc);
  }
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

export async function listPptxPlaceholders(bytes: Uint8Array): Promise<string[]> {
  const zip = await JSZip.loadAsync(bytes.slice());
  const keys = new Set<string>();
  for (const part of pptxSlideParts(zip)) {
    const doc = await readXml(zip, part);
    if (!doc) continue;
    for (const p of findAll(doc.root, "a:p")) {
      const text = collectOwn(p, "a:t", "a:p").map((t) => t.children.map((c) => (c.type === "text" ? c.raw : "")).join("")).join("");
      for (const m of text.matchAll(/\{\{\s*([\w.]+)\s*\}\}/g)) keys.add(m[1]);
    }
    for (const c of findAll(doc.root, "p:cNvPr")) {
      const m = KEY_RE.exec(`${attr(c, "name") ?? ""} ${attr(c, "descr") ?? ""}`);
      if (m) keys.add(m[1]);
    }
  }
  return [...keys];
}
