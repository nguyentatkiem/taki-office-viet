import type JSZip from "jszip";
import { attr, childrenNamed, parseXml, type XDoc } from "./xml";

export const REL_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide";
export const REL_LAYOUT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout";
export const REL_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster";
export const REL_THEME = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme";
export const REL_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
export const REL_NOTES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide";
export const CT_SLIDE = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml";

export interface Rel {
  id: string;
  type: string;
  target: string;
  /** Đường dẫn part đã giải (không có "/" đầu). */
  resolved: string;
  external: boolean;
}

export function dirOf(p: string): string {
  const i = p.lastIndexOf("/");
  return i >= 0 ? p.slice(0, i) : "";
}
export function relsPathOf(p: string): string {
  const d = dirOf(p);
  const f = p.slice(d.length + (d ? 1 : 0));
  return `${d ? d + "/" : ""}_rels/${f}.rels`;
}
export function resolvePath(base: string, target: string): string {
  if (target.startsWith("/")) return target.slice(1);
  const parts = (dirOf(base) ? dirOf(base).split("/") : []).concat(target.split("/"));
  const out: string[] = [];
  for (const p of parts) {
    if (p === "..") out.pop();
    else if (p !== "." && p !== "") out.push(p);
  }
  return out.join("/");
}
/** Đường dẫn tương đối từ part `from` tới `to`. */
export function relativePath(from: string, to: string): string {
  const a = dirOf(from).split("/").filter(Boolean);
  const b = to.split("/");
  let i = 0;
  while (i < a.length && i < b.length - 1 && a[i] === b[i]) i++;
  return [...a.slice(i).map(() => ".."), ...b.slice(i)].join("/");
}

export async function readXml(zip: JSZip, p: string): Promise<XDoc | null> {
  const f = zip.file(p);
  if (!f) return null;
  return parseXml(await f.async("string"));
}

export async function readRels(zip: JSZip, part: string): Promise<{ doc: XDoc | null; rels: Rel[] }> {
  const doc = await readXml(zip, relsPathOf(part));
  if (!doc) return { doc: null, rels: [] };
  const rels = childrenNamed(doc.root, "Relationship").map((r) => {
    const target = attr(r, "Target") ?? "";
    const external = attr(r, "TargetMode") === "External";
    return { id: attr(r, "Id") ?? "", type: attr(r, "Type") ?? "", target, resolved: external ? target : resolvePath(part, target), external };
  });
  return { doc, rels };
}

export function toBase64(bytes: Uint8Array): string {
  if (typeof Buffer !== "undefined") return Buffer.from(bytes).toString("base64");
  let s = "";
  for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(s);
}
export function fromBase64(b64: string): Uint8Array {
  if (typeof Buffer !== "undefined") return new Uint8Array(Buffer.from(b64, "base64"));
  const s = atob(b64);
  const out = new Uint8Array(s.length);
  for (let i = 0; i < s.length; i++) out[i] = s.charCodeAt(i);
  return out;
}

export const IMAGE_MIME: Record<string, string> = {
  png: "image/png",
  jpg: "image/jpeg",
  jpeg: "image/jpeg",
  gif: "image/gif",
  bmp: "image/bmp",
  svg: "image/svg+xml",
  webp: "image/webp",
  emf: "image/x-emf",
  wmf: "image/x-wmf",
  tif: "image/tiff",
  tiff: "image/tiff",
};
