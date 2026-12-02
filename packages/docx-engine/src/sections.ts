/**
 * Section của tài liệu Word cho xuất PDF / in (DOC-05): thiết lập trang từng section và tách nội dung trình soạn
 * theo đoạn mang ngắt section (mã khối `data-tk-id` do lớp giữ định dạng gắn lúc mở).
 */
import { parse, NodeType, type HTMLElement, type Node } from "node-html-parser";
import { attr, children, kids, startTag } from "./xmlscan";

import type { PageNumberFormat } from "./pagenum";
export { formatPageNumber, type PageNumberFormat } from "./pagenum";
export type SectionStart = "nextPage" | "continuous" | "evenPage" | "oddPage" | "nextColumn";

/** Thiết lập trang của một section (đơn vị twips). */
export interface SectionPage {
  wTw: number;
  hTw: number;
  landscape: boolean;
  margins: { top: number; right: number; bottom: number; left: number; header: number; footer: number };
  /** Đánh số lại từ (w:pgNumType w:start). */
  numStart?: number;
  numFmt?: PageNumberFormat;
  start: SectionStart;
  /** Mã khối (B<n>) của đoạn mang ngắt section; section cuối (sectPr của body) không có. */
  endBlock?: string;
}

const A4 = { w: 11906, h: 16838 };
const FMTS: Record<string, PageNumberFormat> = { decimal: "decimal", lowerRoman: "lowerRoman", upperRoman: "upperRoman", lowerLetter: "lowerLetter", upperLetter: "upperLetter" };
const STARTS: Record<string, SectionStart> = { nextPage: "nextPage", continuous: "continuous", evenPage: "evenPage", oddPage: "oddPage", nextColumn: "nextColumn" };

function num(v: string | undefined, def: number): number {
  const n = Number(v);
  return Number.isFinite(n) ? n : def;
}

/** Đọc pgSz/pgMar/pgNumType/type của một w:sectPr. */
export function sectionPage(sectXml: string): SectionPage {
  const k = kids(sectXml);
  const pg = k.find((x) => x.name === "w:pgSz")?.xml ?? "";
  const mar = k.find((x) => x.name === "w:pgMar")?.xml ?? "";
  const nt = k.find((x) => x.name === "w:pgNumType")?.xml ?? "";
  const ty = k.find((x) => x.name === "w:type")?.xml ?? "";
  let w = Math.abs(num(attr(pg, "w:w"), A4.w)) || A4.w;
  let h = Math.abs(num(attr(pg, "w:h"), A4.h)) || A4.h;
  // Kích thước vô lý (tệp hỏng) → A4 để không dựng trang khổng lồ.
  if (w < 1440 || w > 31680 || h < 1440 || h > 31680) ({ w, h } = A4);
  const landscape = attr(pg, "w:orient") === "landscape" || w > h;
  const start = attr(nt, "w:start");
  const clamp = (v: number) => Math.max(0, Math.min(Math.abs(v), 15840));
  return {
    wTw: w,
    hTw: h,
    landscape,
    margins: {
      top: clamp(num(attr(mar, "w:top"), 1440)),
      right: clamp(num(attr(mar, "w:right"), 1440)),
      bottom: clamp(num(attr(mar, "w:bottom"), 1440)),
      left: clamp(num(attr(mar, "w:left"), 1440)),
      header: clamp(num(attr(mar, "w:header"), 709)),
      footer: clamp(num(attr(mar, "w:footer"), 709)),
    },
    numStart: start !== undefined && /^\d{1,6}$/.test(start) ? Number(start) : undefined,
    numFmt: FMTS[attr(nt, "w:fmt") ?? ""],
    start: STARTS[attr(ty, "w:val") ?? ""] ?? "nextPage",
  };
}

/** Mã khối (B<n>) của đoạn cấp thân mang w:sectPr, theo thứ tự tài liệu. */
export function sectionEndBlocks(docXml: string): string[] {
  const open = /<w:body\b[^>]*>/.exec(docXml);
  if (!open) return [];
  const out: string[] = [];
  let index = 0;
  for (const el of children(docXml, open.index + open[0].length)) {
    if (el.name !== "w:p" && el.name !== "w:tbl" && el.name !== "w:sdt") continue;
    const id = `B${index++}`;
    if (el.name !== "w:p") continue;
    const pPr = children(el.xml, startTag(el.xml).length).find((x) => x.name === "w:pPr");
    if (pPr && kids(pPr.xml).some((x) => x.name === "w:sectPr")) out.push(id);
  }
  return out;
}

export interface SectionChunk {
  /** Chỉ số section (trong danh sách section của tài liệu) mà phần nội dung này thuộc về. */
  section: number;
  html: string;
}

function idsIn(node: Node): string[] {
  if (node.nodeType !== NodeType.ELEMENT_NODE) return [];
  const el = node as HTMLElement;
  const out: string[] = [];
  const own = el.getAttribute("data-tk-id");
  if (own) out.push(...own.split(","));
  for (const d of el.querySelectorAll("[data-tk-id]")) out.push(...(d.getAttribute("data-tk-id") ?? "").split(","));
  return out;
}

const CONTAINERS = new Set(["ul", "ol", "blockquote"]);

function wrapPart(tag: string, rawAttrs: string, start: number, inner: string): string {
  let attrs = rawAttrs.trim();
  if (tag === "ol") {
    attrs = attrs.replace(/(^|\s)start\s*=\s*("[^"]*"|'[^']*'|\S+)/i, "").trim();
    if (start !== 1) attrs = `${attrs} start="${start}"`.trim();
  }
  return `<${tag}${attrs ? " " + attrs : ""}>${inner}</${tag}>`;
}

/**
 * Tách HTML trình soạn thành phần nội dung của từng section. `ends[i]` là mã khối kết thúc section i
 * (section cuối: undefined). Đoạn ngắt section bị xóa → nội dung của nó gộp vào section kế tiếp.
 * Ngắt section nằm trong một mục danh sách / trích dẫn: danh sách được tách tại mục đó (danh sách số tiếp
 * tục đánh số ở phần sau). Một khối kết thúc nhiều section → các section sau là section rỗng.
 */
export function splitSections(html: string, ends: (string | undefined)[], prefix: string | undefined): SectionChunk[] {
  const last = Math.max(0, ends.length - 1);
  if (!prefix || ends.length <= 1) return [{ section: last, html }];
  const root = parse(html, { comment: false });
  const chunks: SectionChunk[] = [];
  let buf = "";
  let next = 0; // section kế tiếp có thể kết thúc
  const matchEnds = (ids: string[]): number[] => {
    const hits: number[] = [];
    if (!ids.length) return hits;
    for (let s = next; s < last; s++) {
      const end = ends[s];
      if (end && ids.includes(`${prefix}_${end}`)) hits.push(s);
    }
    return hits;
  };
  const close = (hits: number[]) => {
    chunks.push({ section: hits[0], html: buf });
    buf = "";
    for (const h of hits.slice(1)) chunks.push({ section: h, html: "" });
    next = hits[hits.length - 1] + 1;
  };
  for (const node of root.childNodes) {
    const hits = matchEnds(idsIn(node));
    if (!hits.length) {
      buf += node.toString();
      continue;
    }
    const el = node as HTMLElement;
    const tag = (el.rawTagName || "").toLowerCase();
    const own = (el.getAttribute?.("data-tk-id") ?? "").split(",");
    if (CONTAINERS.has(tag) && !matchEnds(own).length) {
      const first = tag === "ol" ? Number(el.getAttribute("start") ?? "1") || 1 : 1;
      let part = "";
      let partStart = first;
      let items = 0;
      for (const child of el.childNodes) {
        part += child.toString();
        if (child.nodeType === NodeType.ELEMENT_NODE && ((child as HTMLElement).rawTagName || "").toLowerCase() === "li") items++;
        const ch = matchEnds(idsIn(child));
        if (!ch.length) continue;
        buf += wrapPart(tag, el.rawAttrs, partStart, part);
        close(ch);
        part = "";
        partStart = first + items;
      }
      if (part.trim()) buf += wrapPart(tag, el.rawAttrs, partStart, part);
      continue;
    }
    buf += node.toString();
    close(hits);
  }
  chunks.push({ section: last, html: buf });
  return chunks;
}
