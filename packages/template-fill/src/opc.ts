import JSZip from "jszip";
import { attr, childrenNamed, el, parseXml, serializeXml, type XDoc } from "./xml";

export async function readXml(zip: JSZip, part: string): Promise<XDoc | null> {
  const f = zip.file(part);
  return f ? parseXml(await f.async("string")) : null;
}
export function writeXml(zip: JSZip, part: string, doc: XDoc) {
  zip.file(part, serializeXml(doc));
}
export function relsPathOf(part: string): string {
  const i = part.lastIndexOf("/");
  return `${part.slice(0, i)}/_rels/${part.slice(i + 1)}.rels`;
}

export const REL_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";

/** Thêm ảnh mới vào gói và quan hệ từ `part`; trả về rId. Không ghi đè media cũ (có thể dùng chung). */
export async function addImagePart(zip: JSZip, part: string, mediaDir: string, bytes: Uint8Array, mime: string): Promise<string> {
  const ext = mime === "image/jpeg" ? "jpeg" : "png";
  let n = 1;
  while (zip.file(`${mediaDir}/taki-logo-${n}.${ext}`)) n++;
  const mediaPath = `${mediaDir}/taki-logo-${n}.${ext}`;
  zip.file(mediaPath, bytes);
  const relsPath = relsPathOf(part);
  const rels = (await readXml(zip, relsPath)) ?? parseXml('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>');
  const ids = new Set(childrenNamed(rels.root, "Relationship").map((r) => attr(r, "Id")));
  let k = 1;
  while (ids.has(`rIdTaki${k}`)) k++;
  const id = `rIdTaki${k}`;
  const partDir = part.slice(0, part.lastIndexOf("/"));
  const target = relative(partDir, mediaPath);
  rels.root.children.push(el("Relationship", { Id: id, Type: REL_IMAGE, Target: target }));
  writeXml(zip, relsPath, rels);
  await ensureDefaultContentType(zip, ext, mime);
  return id;
}

function relative(fromDir: string, to: string): string {
  const a = fromDir.split("/");
  const b = to.split("/");
  while (a.length && b.length && a[0] === b[0]) {
    a.shift();
    b.shift();
  }
  return [...a.map(() => ".."), ...b].join("/");
}

export async function ensureDefaultContentType(zip: JSZip, ext: string, mime: string) {
  const ct = await readXml(zip, "[Content_Types].xml");
  if (!ct) return;
  const has = childrenNamed(ct.root, "Default").some((d) => (attr(d, "Extension") ?? "").toLowerCase() === ext);
  if (has) return;
  ct.root.children.unshift(el("Default", { Extension: ext, ContentType: mime }));
  writeXml(zip, "[Content_Types].xml", ct);
}
