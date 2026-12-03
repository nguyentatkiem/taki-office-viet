/**
 * Giữ nguyên định dạng gốc khi lưu đè DOCX (round-trip).
 *
 * Luồng: trước khi đưa document.xml cho mammoth, mỗi đoạn được gắn một bookmark mang mã khối
 * (`<prefix>_B3`, `<prefix>_B7.2` cho đoạn trong bảng…), mỗi bảng (kể cả bảng lồng) một bookmark `T…`.
 * Mammoth biến bookmark thành `<a id>`; `annotateHtml` chuyển chúng thành `data-tk-id` / `data-tk-table`.
 * Trình soạn giữ thuộc tính này và chụp HTML từng khối kèm ngữ cảnh (danh sách, trích dẫn) ngay sau
 * khi mở (`snapshotBlocks`). Khi lưu, `exportDocx` đánh dấu khối; `mergeIntoSource` dựng document.xml
 * mới TRONG gói gốc:
 * - khối chưa đổi: chép nguyên XML gốc;
 * - đoạn đã đổi: giữ pPr gốc và rPr gốc của run mà từng đoạn chữ xuất phát (căn theo ký tự); bookmark,
 *   đối tượng (hộp văn bản, biểu đồ, OLE…) của đoạn gốc được đặt lại theo vị trí ký tự;
 * - bảng (kể cả lồng) đã đổi nhưng cùng số hàng/ô: giữ tblPr/tblGrid/trPr/tcPr gốc;
 * - phần khác của gói (styles, theme, numbering, header/footer, footnotes, settings, phần lạ) giữ nguyên.
 */
import { inlineObjectMap, opaqueKey, scanParagraph, type InlineObj } from "./inlineobj";
import { applyOpaqueEdit, type OpaqueEdits } from "./edits";
import JSZip from "jszip";
import { diffChars } from "diff";
import { parse, NodeType, type HTMLElement } from "node-html-parser";
import { attr, children, innerOf, kids, PPR_ORDER, rebuild, RPR_ORDER, SECTPR_ORDER, setChild, startTag, unescapeXml, type XmlEl } from "./xmlscan";

/* ------------------------------------------------------------------ */
/* Nguồn                                                               */
/* ------------------------------------------------------------------ */

/** Thông tin gói gốc mà trình soạn giữ lại để lưu đè có độ trung thực cao. */
export interface DocxSource {
  bytes: Uint8Array;
  prefix: string;
  /** Thiết lập trang lúc mở (twips) — chỉ ghi lại pgSz/pgMar khi người dùng đổi. */
  page?: { pageSize?: "A4" | "Letter"; landscape?: boolean; margins?: { top: number; right: number; bottom: number; left: number } };
}

/** Ảnh HTML từng khối sau khi trình soạn chuẩn hóa nội dung (dùng để biết khối nào chưa đổi). */
export type BlockSnapshot = Record<string, { html: string; tag: string; ctx?: string; prev?: string }>;

interface SrcBlock {
  /** Mã khối (không gồm tiền tố). */
  id: string;
  index: number;
  kind: "p" | "tbl" | "sdt";
  xml: string;
  /** Phần tử cấp thân đứng trước (bookmark, customXml…) — luôn được giữ. */
  lead: string;
  /** Mã các đoạn con (bảng/sdt). */
  members: string[];
}

interface SourceModel {
  head: string;
  tail: string;
  blocks: SrcBlock[];
  /** Mã đoạn → XML gốc của đoạn. */
  paras: Map<string, string>;
  /** Mã đoạn/bảng → chỉ số khối cấp thân chứa nó. */
  owner: Map<string, number>;
  /** Mã bảng (cấp thân và lồng) → XML gốc. */
  tables: Map<string, string>;
  /** Mã đoạn trong ô bảng → tcPr gốc của ô (giữ định dạng ô khi bảng đổi cấu trúc). */
  cellPr: Map<string, string>;
  /** Phần tử cấp thân sau khối cuối (trước sectPr). */
  trailing: string;
  sectPr: string;
  marked: string;
}

const SKIP_CONTAINERS = new Set(["w:txbxContent", "v:textbox", "wps:txbx", "w:pict", "w:object", "mc:Fallback"]);
const BM_BASE = 950000;

/** Tiền tố ngẫu nhiên cho mỗi lần mở: dán khối từ tài liệu khác không khớp nhầm mã. */
export function newPrefix(): string {
  return "tk" + Math.random().toString(36).slice(2, 8);
}

function bookmark(name: string, n: number): string {
  return `<w:bookmarkStart w:id="${BM_BASE + n}" w:name="${name}"/><w:bookmarkEnd w:id="${BM_BASE + n}"/>`;
}

/** Thẻ mở đã chuẩn hóa (`<w:p/>` → `<w:p>`) để ghép nội dung + thẻ đóng an toàn. */
function openOf(el: string): string {
  return startTag(el).replace(/\s*\/>$/, ">");
}

function isSelfClosing(el: string): boolean {
  return /\/>$/.test(startTag(el));
}

/** Vị trí chèn bookmark trong đoạn: sau w:pPr (nếu có), ngược lại ngay sau thẻ mở. */
function insertPoint(xml: string, afterStart: number): number {
  const rest = xml.slice(afterStart);
  const ws = /^\s*/.exec(rest)![0].length;
  if (/^<w:pPr[\s/>]/.test(rest.slice(ws))) {
    const first = children(xml, afterStart + ws)[0];
    if (first && first.name === "w:pPr") return first.end;
  }
  return afterStart;
}

interface ScannedPara {
  open: number;
  afterStart: number;
  selfClosing: boolean;
  skip: boolean;
  /** Thứ tự (trong phần tử) của các bảng chứa đoạn, ngoài cùng trước. */
  tables: number[];
  /** Vị trí thẻ mở của ô (w:tc) trong cùng chứa đoạn. */
  cell?: number;
}

/** Đoạn và bảng trong một phần tử, theo thứ tự tài liệu. */
function scanBlock(xml: string): { paras: ScannedPara[]; tables: { ord: number; start: number }[] } {
  const paras: ScannedPara[] = [];
  const tables: { ord: number; start: number }[] = [];
  // Thuộc tính có thể chứa ">" trong giá trị (vd. w:instr của fldSimple) — so khớp theo dấu nháy.
  const re = /<(\/?)([A-Za-z_][\w.:-]*)((?:\s+[^\s=/>]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|<!--[\s\S]*?-->|<\?[\s\S]*?\?>/g;
  const stack: { name: string; tbl?: number; tc?: number }[] = [];
  let skipDepth = 0;
  const tblStack: number[] = [];
  const tcStack: number[] = [];
  for (let m = re.exec(xml); m; m = re.exec(xml)) {
    if (!m[2]) continue;
    const name = m[2];
    if (m[1] === "/") {
      const top = stack.pop();
      if (top && SKIP_CONTAINERS.has(top.name)) skipDepth--;
      if (top && top.tbl !== undefined) tblStack.pop();
      if (top && top.tc !== undefined) tcStack.pop();
      continue;
    }
    const self = m[4] === "/";
    if (name === "w:p") paras.push({ open: m.index, afterStart: m.index + m[0].length, selfClosing: self, skip: skipDepth > 0, tables: [...tblStack], cell: tcStack[tcStack.length - 1] });
    if (self) continue;
    const entry: { name: string; tbl?: number; tc?: number } = { name };
    if (name === "w:tc" && skipDepth === 0) {
      entry.tc = m.index;
      tcStack.push(m.index);
    }
    if (name === "w:tbl" && skipDepth === 0) {
      entry.tbl = tables.length;
      tables.push({ ord: tables.length, start: m.index });
      tblStack.push(entry.tbl);
    }
    stack.push(entry);
    if (SKIP_CONTAINERS.has(name)) skipDepth++;
  }
  return { paras, tables };
}

/** Tách thân document.xml thành khối; nếu `prefix` có, trả thêm XML đã gắn bookmark cho mammoth. */
export function modelSource(docXml: string, prefix = ""): SourceModel | null {
  const bodyOpen = /<w:body\b[^>]*>/.exec(docXml);
  const bodyClose = docXml.lastIndexOf("</w:body>");
  if (!bodyOpen || bodyClose < 0) return null;
  const head = docXml.slice(0, bodyOpen.index + bodyOpen[0].length);
  const tail = docXml.slice(bodyClose);
  const body = docXml.slice(bodyOpen.index + bodyOpen[0].length, bodyClose);
  const els = children(body);
  const blocks: SrcBlock[] = [];
  const paras = new Map<string, string>();
  const owner = new Map<string, number>();
  const tables = new Map<string, string>();
  const cellPr = new Map<string, string>();
  let lead = "";
  let sectPr = "";
  let marked = "";
  let bm = 0;
  let skipN = 0;
  let cursor = 0;
  for (const el of els) {
    const between = body.slice(cursor, el.start);
    cursor = el.end;
    if (el.name === "w:sectPr") {
      sectPr = el.xml;
      marked += between + el.xml;
      continue;
    }
    if (el.name !== "w:p" && el.name !== "w:tbl" && el.name !== "w:sdt") {
      lead += el.xml;
      marked += between + el.xml;
      continue;
    }
    const index = blocks.length;
    const id = `B${index}`;
    const kind = el.name === "w:p" ? "p" : el.name === "w:tbl" ? "tbl" : "sdt";
    const members: string[] = [];
    const scan = scanBlock(el.xml);
    const tableId = (ord: number) => (kind === "tbl" && ord === 0 ? id : `${id}.t${ord}`);
    for (const t of scan.tables) {
      const tEl = children(el.xml, t.start)[0];
      if (tEl) {
        tables.set(tableId(t.ord), tEl.xml);
        owner.set(tableId(t.ord), index);
      }
    }
    const tableMarked = new Set<number>();
    const inserts: { at: number; text: string }[] = [];
    let j = 0;
    let firstOwn = true;
    for (const p of scan.paras) {
      if (p.selfClosing) {
        // `<w:p/>`: không chèn được bookmark — vẫn giữ mã để đoạn trống không bị coi là xóa.
        const pid = kind === "p" && firstOwn ? id : `${id}.${j++}`;
        firstOwn = false;
        paras.set(pid, "<w:p/>");
        owner.set(pid, index);
        if (kind !== "p") members.push(pid);
        continue;
      }
      const at = insertPoint(el.xml, p.afterStart);
      if (p.skip) {
        if (prefix) inserts.push({ at, text: bookmark(`${prefix}_X${skipN++}`, bm++) });
        continue;
      }
      const pid = kind === "p" && firstOwn ? id : `${id}.${j++}`;
      firstOwn = false;
      const pEl = children(el.xml, p.open)[0];
      if (pEl) paras.set(pid, pEl.xml);
      if (p.cell !== undefined) {
        const tcEl = children(el.xml, p.cell)[0];
        const tcPr = tcEl ? kids(tcEl.xml).find((x) => x.name === "w:tcPr")?.xml : undefined;
        cellPr.set(pid, tcPr ?? "");
      }
      owner.set(pid, index);
      if (kind !== "p") members.push(pid);
      if (prefix) {
        let text = bookmark(`${prefix}_${pid}`, bm++);
        const innermost = p.tables[p.tables.length - 1];
        if (innermost !== undefined && !tableMarked.has(innermost)) {
          tableMarked.add(innermost);
          text += bookmark(`${prefix}_T${tableId(innermost)}`, bm++);
        }
        inserts.push({ at, text });
      }
    }
    let mx = el.xml;
    for (const ins of inserts.sort((a, b) => b.at - a.at)) mx = mx.slice(0, ins.at) + ins.text + mx.slice(ins.at);
    marked += between + mx;
    blocks.push({ id, index, kind, xml: el.xml, lead, members });
    lead = "";
  }
  marked += body.slice(cursor);
  return { head, tail, blocks, paras, owner, tables, cellPr, trailing: lead, sectPr, marked: head + marked + tail };
}

/** document.xml đã gắn bookmark để mammoth giữ mã khối. */
export function markDocumentXml(docXml: string, prefix: string): string | null {
  return modelSource(docXml, prefix)?.marked ?? null;
}

/** Căn lề trực tiếp (w:jc trong pPr) của từng đoạn — CSS text-align. */
export function directAlignments(docXml: string): Map<string, string> {
  const out = new Map<string, string>();
  const model = modelSource(docXml);
  if (!model) return out;
  const css: Record<string, string> = { center: "center", right: "right", end: "right", both: "justify", distribute: "justify", left: "left", start: "left" };
  for (const [id, p] of model.paras) {
    const pPr = kids(p).find((k) => k.name === "w:pPr")?.xml;
    const jc = pPr ? kids(pPr).find((k) => k.name === "w:jc")?.xml : undefined;
    const v = jc ? css[attr(jc, "w:val") ?? ""] : undefined;
    if (v && v !== "left") out.set(id, v);
  }
  return out;
}

/* ------------------------------------------------------------------ */
/* HTML                                                                */
/* ------------------------------------------------------------------ */

const ANCHOR_BLOCKS = new Set(["p", "h1", "h2", "h3", "h4", "h5", "h6", "li", "pre", "td", "th"]);
/** Phân tích HTML: <pre> phải được phân tích thành phần tử (bookmark nằm trong khối mã). */
const parseHtml = (html: string) => parse(html, { comment: false, blockTextElements: { script: true, style: true } });

const escAttr = (s: string) => s.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;");

/**
 * Chuyển `<a id="prefix_…">` của mammoth thành `data-tk-id` trên khối; đổi tham chiếu chú thích
 * cuối trang thành phần tử giữ chỗ `data-tk-opaque`; bỏ danh sách chú thích mammoth thêm ở cuối;
 * khối chữ hộp văn bản thành khối khóa `data-tk-locked` (chỉ đọc, giữ nguyên trong tệp).
 */
export function annotateHtml(html: string, prefix: string, align?: Map<string, string>): string {
  const root = parseHtml(html);
  for (const a of root.querySelectorAll("a[id]")) {
    const id = a.getAttribute("id") ?? "";
    if (!id.startsWith(prefix + "_")) continue;
    const code = id.slice(prefix.length + 1);
    let el: HTMLElement | null = a.parentNode as HTMLElement | null;
    if (code.startsWith("T")) {
      while (el && (el.rawTagName || "").toLowerCase() !== "table") el = el.parentNode as HTMLElement | null;
    } else {
      while (el && !ANCHOR_BLOCKS.has((el.rawTagName || "").toLowerCase())) el = el.parentNode as HTMLElement | null;
    }
    if (el && el.rawTagName) {
      const val = code.startsWith("T") ? `${prefix}_${code.slice(1)}` : `${prefix}_${code}`;
      const key = code.startsWith("T") ? "data-tk-table" : "data-tk-id";
      const prev = el.getAttribute(key);
      el.setAttribute(key, prev ? `${prev},${val}` : val);
      // Căn lề trực tiếp của đoạn gốc (mammoth bỏ qua) — hiển thị đúng trong trình soạn.
      const jc = !code.startsWith("T") ? align?.get(code) : undefined;
      if (jc && /^(p|h[1-6])$/i.test(el.rawTagName) && !/text-align/.test(el.getAttribute("style") ?? "")) {
        el.setAttribute("style", `${el.getAttribute("style") ? el.getAttribute("style") + ";" : ""}text-align: ${jc}`);
      }
    }
    a.remove();
  }
  // Chữ trong hộp văn bản: khối riêng chỉ chứa mã X → khối khóa (sửa ở đây sẽ không vào được hộp văn bản).
  for (const el of root.querySelectorAll("[data-tk-id]")) {
    const ids = (el.getAttribute("data-tk-id") ?? "").split(",");
    if (!ids.every((x) => x.startsWith(`${prefix}_X`))) continue;
    if (!/^(p|h[1-6]|li)$/i.test(el.rawTagName)) continue;
    el.replaceWith(`<div data-tk-locked="textbox" data-tk-id="${escAttr(ids.join(","))}" data-text="${escAttr(el.text)}"></div>`);
  }
  // Tham chiếu chú thích → phần tử giữ chỗ (giữ nguyên run gốc khi lưu).
  for (const a of root.querySelectorAll("a[href]")) {
    const m = /^#(footnote|endnote)-(-?\d+)$/.exec(a.getAttribute("href") ?? "");
    if (!m || !/^(footnote|endnote)-ref-/.test(a.getAttribute("id") ?? "")) continue;
    const host = a.parentNode && (a.parentNode as HTMLElement).rawTagName?.toLowerCase() === "sup" ? (a.parentNode as HTMLElement) : a;
    const label = a.text.replace(/[[\]]/g, "") || "*";
    const span = `<span data-tk-opaque="${m[1] === "footnote" ? "fn" : "en"}:${m[2]}" data-label="${label}">${label}</span>`;
    // Tham chiếu nằm trong vùng bị xóa (theo dõi thay đổi): giữ dấu xóa quanh ô (bản cuối không in, không chiếm số).
    const del = a.querySelector("del") ?? a.querySelector("ins");
    host.replaceWith(del ? `<${del.rawTagName}${del.rawAttrs ? " " + del.rawAttrs : ""}>${span}</${del.rawTagName}>` : span);
  }
  // Trường / công thức (chỗ giữ do placeholderInlineObjects tạo) → ô chỉ đọc, giữ XML gốc khi lưu.
  for (const a of root.querySelectorAll("a[href]")) {
    const m = /^#tkop-(\d+)$/.exec(a.getAttribute("href") ?? "");
    if (!m) continue;
    const label = a.text || " ";
    a.replaceWith(`<span data-tk-opaque="${opaqueKey(prefix, Number(m[1]))}" data-label="${escAttr(label)}">${label.replace(/&/g, "&amp;").replace(/</g, "&lt;")}</span>`);
  }
  // Danh sách chú thích mammoth nối cuối tài liệu: nội dung nằm ở footnotes.xml, giữ nguyên ở đó.
  for (const ol of root.querySelectorAll("ol")) {
    const lis = ol.childNodes.filter((c) => c.nodeType === NodeType.ELEMENT_NODE) as HTMLElement[];
    if (lis.length && lis.every((li) => /^(footnote|endnote)-/.test(li.getAttribute("id") ?? ""))) ol.remove();
  }
  return root.toString();
}

/** Ngữ cảnh cấu trúc của khối: số lớp trích dẫn, loại và độ sâu danh sách. */
function contextOf(el: HTMLElement): string {
  let bq = 0;
  let depth = 0;
  let kind = "";
  for (let p = el.parentNode as HTMLElement | null; p && p.rawTagName; p = p.parentNode as HTMLElement | null) {
    const t = p.rawTagName.toLowerCase();
    if (t === "blockquote") bq++;
    if (t === "li") depth++;
    if ((t === "ul" || t === "ol") && !kind) kind = t;
  }
  return `${bq}|${kind}${depth}`;
}

/** Khóa so sánh của một khối: li so phần chữ của chính nó (không gồm danh sách con). */
function canonical(el: HTMLElement): string {
  const tag = (el.rawTagName || "").toLowerCase();
  if (tag === "li") {
    const own = el.childNodes.filter((c) => !(c.nodeType === NodeType.ELEMENT_NODE && /^(ul|ol)$/i.test((c as HTMLElement).rawTagName || "")));
    return own.map((c) => c.toString()).join("");
  }
  return el.toString();
}

export function blockTag(el: HTMLElement): string {
  const tag = (el.rawTagName || "").toLowerCase();
  const ds = el.getAttribute("data-style");
  return ds ? `${tag}.${ds}` : tag;
}

/** Chụp HTML từng khối có mã (lần xuất hiện đầu tiên), kèm ngữ cảnh danh sách/trích dẫn. */
export function snapshotBlocks(html: string): BlockSnapshot {
  const root = parseHtml(html);
  const out: BlockSnapshot = {};
  let prev = "";
  for (const el of root.querySelectorAll("[data-tk-id],[data-tk-table]")) {
    for (const key of ["data-tk-id", "data-tk-table"]) {
      const v = el.getAttribute(key);
      if (!v) continue;
      const k = key === "data-tk-table" ? `T:${v}` : v;
      if (!(k in out)) out[k] = { html: canonical(el), tag: blockTag(el), ctx: contextOf(el), prev };
      prev = k;
    }
  }
  return out;
}

/* ------------------------------------------------------------------ */
/* Dấu trong DOCX sinh ra                                              */
/* ------------------------------------------------------------------ */

export const MARK_OPEN = "\uE002";
export const MARK_CLOSE = "\uE003";
export const OPAQUE_OPEN = "\uE006";
export const OPAQUE_CLOSE = "\uE007";

/** Quyết định cho một phần tử HTML có mã khối, mã hóa thành chuỗi đặt trong run dấu. */
export interface BlockDecision {
  ids: string[];
  /** XML gốc được chép nguyên. */
  unchanged: boolean;
  /** Lần xuất hiện chính (giữ thuộc tính đoạn gốc, bookmark, đối tượng). */
  first: boolean;
  tagMatch: boolean;
  align: boolean;
  indent: boolean;
  drop?: boolean;
  table?: boolean;
  /** Giữ ngắt section của đoạn gốc (thuộc đoạn cuối cùng của section). */
  sect?: boolean;
  /** Ngữ cảnh danh sách/trích dẫn đã đổi. */
  ctxChanged?: boolean;
  /** Chỉ đổi cấp trong cùng loại danh sách (thụt/lùi mục): độ chênh cấp. */
  levelDelta?: number;
}

export function encodeDecision(d: BlockDecision): string {
  const flags = [
    d.unchanged ? "u" : "",
    d.first ? "f" : "",
    d.tagMatch ? "m" : "",
    d.align ? "a" : "",
    d.indent ? "i" : "",
    d.drop ? "x" : "",
    d.table ? "t" : "",
    d.sect ? "s" : "",
    d.ctxChanged ? "k" : "",
  ].join("");
  return `${MARK_OPEN}${d.ids.join(",")}|${flags}${d.levelDelta ? `|${d.levelDelta}` : ""}${MARK_CLOSE}`;
}

function decodeDecision(s: string): BlockDecision {
  const [ids, flags = "", delta = ""] = s.split("|");
  return {
    ids: ids ? ids.split(",") : [],
    unchanged: flags.includes("u"),
    first: flags.includes("f"),
    tagMatch: flags.includes("m"),
    align: flags.includes("a"),
    indent: flags.includes("i"),
    drop: flags.includes("x"),
    table: flags.includes("t"),
    sect: flags.includes("s"),
    ctxChanged: flags.includes("k"),
    levelDelta: delta ? Number(delta) || undefined : undefined,
  };
}

/** Ngữ cảnh "bq|kindDepth" → thành phần. */
function parseCtx(c: string | undefined): { bq: number; kind: string; depth: number } | null {
  const m = c ? /^(\d+)\|(ul|ol|)(\d+)$/.exec(c) : null;
  return m ? { bq: Number(m[1]), kind: m[2], depth: Number(m[3]) } : null;
}

/**
 * Tính quyết định cho mọi phần tử có mã trong HTML sắp xuất.
 * Một mã có thể xuất hiện nhiều lần (tách đoạn, dán): lần "chính" là lần còn khớp ảnh gốc (nếu có),
 * ngược lại lần đầu; ngắt section thuộc lần khớp ảnh gốc, ngược lại lần cuối (đoạn cuối section).
 */
export function decideBlocks(body: HTMLElement, prefix: string, snap: BlockSnapshot): Map<HTMLElement, BlockDecision> {
  const out = new Map<HTMLElement, BlockDecision>();
  const strip = (v: string) => v.split(",").filter((x) => x.startsWith(prefix + "_")).map((x) => x.slice(prefix.length + 1));
  const groups = new Map<string, { el: HTMLElement; html: string; ctx: string; prev: string }[]>();
  let prev = "";
  const add = (k: string, el: HTMLElement) => {
    const list = groups.get(k) ?? [];
    list.push({ el, html: canonical(el), ctx: contextOf(el), prev });
    groups.set(k, list);
    prev = k;
  };
  for (const el of body.querySelectorAll("[data-tk-id],[data-tk-table]")) {
    const tv = el.getAttribute("data-tk-table");
    if (tv && strip(tv).length) add(`T:${tv}`, el);
    const v = el.getAttribute("data-tk-id");
    if (v) add(v, el);
  }
  for (const [k, list] of groups) {
    const s = snap[k];
    const same = (o: { html: string; ctx: string }) => !!s && o.html === s.html && (s.ctx === undefined || o.ctx === s.ctx);
    // Nhiều bản khớp (dán một bản sao chưa sửa): ưu tiên bản nằm đúng vị trí cũ (cùng khối đứng trước).
    const exacts = list.filter(same);
    const exact = exacts.find((o) => s?.prev !== undefined && o.prev === s.prev) ?? exacts[exacts.length > 1 && s?.prev !== undefined ? exacts.length - 1 : 0];
    const primary = exact ?? list[0];
    const holder = exact ?? list[list.length - 1];
    const isTable = k.startsWith("T:");
    for (const o of list) {
      const st = (o.el.getAttribute("style") ?? "").toLowerCase();
      const base = {
        unchanged: o === exact,
        first: o === primary,
        sect: o === holder,
        tagMatch: !!s && s.tag === blockTag(o.el),
        ctxChanged: !!s && s.ctx !== undefined && s.ctx !== o.ctx,
        levelDelta: (() => {
          const a = parseCtx(s?.ctx);
          const b = parseCtx(o.ctx);
          // Cùng loại danh sách, cùng lớp trích dẫn, chỉ khác cấp: thụt/lùi mục.
          return a && b && a.kind && a.kind === b.kind && a.bq === b.bq && a.depth !== b.depth ? b.depth - a.depth : undefined;
        })(),
        align: /text-align\s*:/.test(st),
        indent: /(margin-left|padding-left|text-indent)\s*:/.test(st),
      };
      if (isTable) {
        out.set(o.el, { ...base, ids: strip(k.slice(2)), tagMatch: true, table: true });
        continue;
      }
      const all = strip(k);
      const ids = all.filter((x) => !x.startsWith("X"));
      if (!ids.length) {
        if (all.length && !out.has(o.el)) out.set(o.el, { ...base, ids: [], unchanged: false, drop: true });
        continue;
      }
      // Bảng có cả mã bảng lẫn mã đoạn không xảy ra (mã đoạn nằm ở <p> trong ô); ưu tiên giữ mã bảng.
      if (!out.has(o.el)) out.set(o.el, { ...base, ids });
    }
  }
  return out;
}

/* ------------------------------------------------------------------ */
/* Ghép vào gói gốc                                                    */
/* ------------------------------------------------------------------ */

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships";
const IMAGE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
const HYPERLINK_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";

interface MergeCtx {
  src: JSZip;
  gen: JSZip;
  model: SourceModel;
  genRels: Map<string, { type: string; target: string; mode?: string }>;
  srcRels: Map<string, { type: string; target: string; mode?: string }>;
  relIds: Set<string>;
  relMap: Map<string, string>;
  newRels: string[];
  numMap: Map<string, string> | null;
  /** numId của phần sinh ra thật sự được dùng (đoạn chép nguyên không tính). */
  numUsed: Set<string>;
  numAdds: { abs: string[]; nums: string[] };
  genStyleIds: Set<string>;
  docPrNext: number;
  /** Khối nguồn có mặt trong tài liệu mới (tính trước khi ghép). */
  willUse: Set<number>;
  used: Set<number>;
  flushed: Set<number>;
  /** Phần tử giữ chỗ (chú thích) → run gốc. */
  opaque: Map<string, string>;
  /** Khóa ô trường/công thức đã ghi (bản sao thứ hai trở đi bỏ bookmark). */
  opaqueUsed: Set<string>;
  ctDefaults: Set<string>;
  /** Nhận xét trình soạn quản lý (để không đặt lại phạm vi của nhận xét đã xóa). */
  knownComments: Set<string>;
  mediaCache: Map<number, { path: string; data: Uint8Array }[]> | null;
}

/** Mã quan hệ mới không trùng mã nào đã có. */
function newRelId(ctx: MergeCtx): string {
  let n = ctx.relIds.size + 1;
  let id = `rIdTk${n}`;
  while (ctx.relIds.has(id)) id = `rIdTk${++n}`;
  ctx.relIds.add(id);
  return id;
}

const EDITOR_CTRL = ["w:b", "w:bCs", "w:i", "w:iCs", "w:u", "w:strike", "w:dstrike", "w:vertAlign"];
const OVERRIDABLE = ["w:rFonts", "w:sz", "w:szCs", "w:color", "w:shd", "w:highlight", "w:rStyle"];

function isOff(el: string): boolean {
  const v = attr(el, "w:val");
  return v === "0" || v === "false" || v === "none";
}

/** rPr gộp: thuộc tính trình soạn biểu diễn được lấy từ bản mới; phần còn lại giữ của run gốc. */
export function mergeRPr(origRPr: string, genRPr: string): string {
  const o = origRPr ? kids(origRPr) : [];
  const g = genRPr ? kids(genRPr) : [];
  const gMap = new Map(g.map((k) => [k.name, k.xml]));
  const list: { name: string; xml: string }[] = [];
  for (const k of o) {
    if (EDITOR_CTRL.includes(k.name)) {
      if (gMap.has(k.name)) list.push(isOff(k.xml) ? { name: k.name, xml: gMap.get(k.name)! } : { name: k.name, xml: k.xml });
      else if (isOff(k.xml)) list.push(k);
      continue;
    }
    if (OVERRIDABLE.includes(k.name) && gMap.has(k.name)) continue;
    list.push(k);
  }
  for (const k of g) {
    if (list.some((x) => x.name === k.name)) continue;
    if (EDITOR_CTRL.includes(k.name) || OVERRIDABLE.includes(k.name)) list.push(k);
  }
  return rebuild(origRPr && !isSelfClosing(origRPr) ? origRPr : "", list, RPR_ORDER, "w:rPr");
}

interface OrigRun {
  rPr: string;
  text: string;
}

/** Phần tử của đoạn gốc cần đặt lại theo vị trí ký tự khi đoạn bị sửa. */
interface Keeper {
  xml: string;
  offset: number;
  order: number;
}

/** Run chứa đối tượng mà trình soạn không biểu diễn (hộp văn bản, biểu đồ, OLE, SmartArt…). */
function isObjectRun(rXml: string): boolean {
  if (/<w:object\b|<w:pict\b|<mc:AlternateContent\b|<c:chart\b|<wps:wsp\b|<dgm:|<wpg:wgp\b|<w:control\b/.test(rXml)) return true;
  if (/<w:drawing\b/.test(rXml) && !/<pic:pic\b/.test(rXml)) return true;
  return false;
}

/** Run gốc của đoạn theo thứ tự (kể cả trong hyperlink/ins/del/smartTag/fldSimple) + phần tử cần giữ. */
function origRuns(pXml: string, known: Set<string>): { runs: OrigRun[]; keepers: Keeper[] } {
  const runs: OrigRun[] = [];
  const keepers: Keeper[] = [];
  let offset = 0;
  const keep = (xml: string) => keepers.push({ xml, offset, order: keepers.length });
  // Trường / công thức được gộp thành ô (cùng tiêu chí với lúc mở): một ký tự giữ chỗ, khớp \uFFFC của chỗ giữ op:
  // bản mới. Mọi thứ nằm trong đối tượng (kể cả bookmark, quyền sửa) đi cùng XML gốc của ô, không giữ riêng.
  const objs: InlineObj[] = [];
  scanParagraph(pXml, 0, objs);
  const pOpen = /^<w:p\b[^>]*>/.exec(pXml)?.[0].length ?? 0;
  const objAt = new Map(objs.map((o) => [o.start - pOpen, o]));
  let skipTo = -1;
  const walk = (xml: string, top: boolean) => {
    for (const k of children(xml)) {
      if (k.name === "w:pPr") continue;
      if (top && k.start < skipTo) continue;
      const obj = top ? objAt.get(k.start) : undefined;
      if (obj) {
        const firstRun = obj.xml.startsWith("<w:r") ? obj.xml : (kids(obj.xml).find((x) => x.name === "w:r")?.xml ?? "");
        runs.push({ rPr: firstRun ? (kids(firstRun).find((x) => x.name === "w:rPr")?.xml ?? "") : "", text: "\uFFFC" });
        offset += 1;
        skipTo = obj.end - pOpen;
        continue;
      }
      if (k.name === "w:r") {
        if (top && isObjectRun(k.xml)) {
          keep(k.xml);
          continue;
        }
        const cref = /<w:commentReference\b[^>]*w:id="([^"]+)"/.exec(k.xml);
        if (top && cref && !known.has(cref[1])) {
          keep(k.xml);
          continue;
        }
        const rk = kids(k.xml);
        const rPr = rk.find((x) => x.name === "w:rPr")?.xml ?? "";
        let text = "";
        for (const x of rk) {
          if (x.name === "w:t" || x.name === "w:delText") text += unescapeXml(innerOf(x.xml));
          else if (x.name === "w:tab") text += "\t";
          else if (x.name === "w:br" || x.name === "w:cr") text += "\n";
          else if (x.name === "w:footnoteReference" || x.name === "w:endnoteReference") text += "\uFFFC";
        }
        runs.push({ rPr, text });
        offset += text.length;
      } else if (top && /^(w:bookmarkStart|w:bookmarkEnd|w:permStart|w:permEnd)$/.test(k.name)) {
        keep(k.xml);
      } else if (top && /^(w:commentRangeStart|w:commentRangeEnd)$/.test(k.name)) {
        if (!known.has(attr(k.xml, "w:id") ?? "")) keep(k.xml);
      } else if (/^(w:hyperlink|w:ins|w:del|w:smartTag|w:fldSimple|w:customXml|w:moveTo|w:moveFrom|w:sdt|w:sdtContent|w:dir|w:bdo)$/.test(k.name)) {
        walk(innerOf(k.xml), false);
      }
    }
  };
  walk(innerOf(pXml), true);
  return { runs, keepers };
}

/** Ánh xạ vị trí ký tự bản mới → chỉ số run gốc, và vị trí gốc → vị trí mới. */
function alignText(orig: OrigRun[], newText: string): { runOf: number[]; origToNew: number[] } {
  const runAt: number[] = [];
  orig.forEach((r, i) => {
    for (let k = 0; k < r.text.length; k++) runAt.push(i);
  });
  const origText = orig.map((r) => r.text).join("");
  const runOf: number[] = new Array(newText.length).fill(-1);
  const origToNew: number[] = new Array(origText.length + 1).fill(0);
  let oi = 0;
  let ni = 0;
  const lastRun = () => (oi > 0 ? runAt[oi - 1] : runAt[0] ?? -1);
  for (const part of diffChars(origText, newText)) {
    const n = part.value.length;
    if (part.added) {
      for (let k = 0; k < n; k++) runOf[ni++] = oi === 0 ? runAt[0] ?? -1 : lastRun();
    } else if (part.removed) {
      for (let k = 0; k < n; k++) origToNew[oi++] = ni;
    } else {
      for (let k = 0; k < n; k++) {
        origToNew[oi] = ni;
        runOf[ni++] = runAt[oi++] ?? lastRun();
      }
    }
  }
  origToNew[origText.length] = ni;
  return { runOf, origToNew };
}

function escText(s: string): string {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

/** Nội dung chữ của run sinh ra (để căn ký tự). */
function genRunText(rXml: string): string {
  let t = "";
  for (const x of kids(rXml)) {
    if (x.name === "w:t" || x.name === "w:delText") t += unescapeXml(innerOf(x.xml));
    else if (x.name === "w:tab") t += "\t";
    else if (x.name === "w:br" || x.name === "w:cr") t += "\n";
  }
  return t.replace(new RegExp(`${OPAQUE_OPEN}[^${OPAQUE_CLOSE}]*${OPAQUE_CLOSE}`, "g"), "\uFFFC");
}

function isMarkerRun(rXml: string): string | null {
  const t = kids(rXml).filter((x) => x.name === "w:t");
  if (t.length !== 1) return null;
  const s = unescapeXml(innerOf(t[0].xml));
  if (s.startsWith(MARK_OPEN) && s.endsWith(MARK_CLOSE)) return s.slice(1, -1);
  return null;
}

/** Bỏ run dấu khỏi đoạn sinh ra, trả về quyết định (nếu có). */
function takeMarker(pXml: string): { p: string; dec: BlockDecision | null; tableDec: BlockDecision | null } {
  if (isSelfClosing(pXml)) return { p: pXml, dec: null, tableDec: null };
  let dec: BlockDecision | null = null;
  let tableDec: BlockDecision | null = null;
  const body = innerOf(pXml);
  let out = "";
  let cursor = 0;
  for (const k of children(body)) {
    if (k.name !== "w:r") continue;
    const m = isMarkerRun(k.xml);
    if (m === null) continue;
    const d = decodeDecision(m);
    if (d.table) tableDec = d;
    else dec = d;
    out += body.slice(cursor, k.start);
    cursor = k.end;
  }
  out += body.slice(cursor);
  return { p: `${openOf(pXml)}${out}</w:p>`, dec, tableDec };
}

/**
 * XML gốc của chỗ giữ. Ô trường/công thức dùng lần thứ hai trở đi (người dùng sao chép ô trong cùng tài liệu): bỏ
 * bookmark và vùng quyền sửa bên trong để không trùng tên/mã.
 */
function opaqueXml(ctx: MergeCtx, key: string): string {
  const xml = ctx.opaque.get(key) ?? "";
  if (!key.startsWith("op:")) return xml;
  if (!ctx.opaqueUsed.has(key)) {
    ctx.opaqueUsed.add(key);
    return xml;
  }
  return xml.replace(/<w:(bookmarkStart|bookmarkEnd|permStart|permEnd)\b[^>]*\/>/g, "");
}

/** Viết lại các run của đoạn sinh ra theo run gốc; đặt lại phần tử giữ (bookmark, đối tượng) theo vị trí. */
function remapRuns(content: string, orig: OrigRun[], ctx: MergeCtx, keepers: Keeper[] = []): string {
  const runs: { el: XmlEl; text: string; scope: string }[] = [];
  const collect = (xml: string, scope: string) => {
    for (const k of children(xml)) {
      if (k.name === "w:r") runs.push({ el: k, text: genRunText(k.xml), scope });
      else if (k.name === "w:hyperlink" || k.name === "w:ins" || k.name === "w:del") collect(innerOf(k.xml), scope + "/" + k.name);
    }
  };
  collect(content, "");
  const newText = runs.map((r) => r.text).join("");
  const origText = orig.map((r) => r.text).join("");
  const { runOf, origToNew } = orig.length || keepers.length ? alignText(orig, newText) : { runOf: [], origToNew: [] };
  const pending = keepers
    .map((k) => ({ ...k, at: origToNew[Math.min(k.offset, origText.length)] ?? newText.length }))
    .sort((a, b) => a.at - b.at || a.order - b.order);
  let kp = 0;
  const keepersBefore = (pos: number) => {
    let s = "";
    while (kp < pending.length && pending[kp].at <= pos) s += pending[kp++].xml;
    return s;
  };
  let pos = 0;
  const rewrite = new Map<string, string>();
  for (const r of runs) {
    const startPos = pos;
    pos += r.text.length;
    const key = `${r.el.start}:${r.el.xml.length}:${r.scope}`;
    const op = new RegExp(`${OPAQUE_OPEN}([^${OPAQUE_CLOSE}]*)${OPAQUE_CLOSE}`).exec(kids(r.el.xml).filter((x) => x.name === "w:t" || x.name === "w:delText").map((x) => unescapeXml(innerOf(x.xml))).join(""));
    if (op) {
      rewrite.set(key, keepersBefore(startPos) + opaqueXml(ctx, op[1]));
      continue;
    }
    if (!orig.length) {
      const lead = keepersBefore(startPos);
      if (lead) rewrite.set(key, lead + r.el.xml);
      continue;
    }
    const rk = kids(r.el.xml);
    const genRPr = rk.find((x) => x.name === "w:rPr")?.xml ?? "";
    const rest = rk.filter((x) => x.name !== "w:rPr");
    const runOpen = openOf(r.el.xml);
    const textEl = rest.length === 1 && (rest[0].name === "w:t" || rest[0].name === "w:delText") ? rest[0] : null;
    if (!textEl || !r.text.length) {
      const oi = runOf[startPos] ?? runOf[Math.max(0, startPos - 1)] ?? 0;
      const rPr = mergeRPr(orig[oi]?.rPr ?? "", genRPr);
      rewrite.set(key, `${keepersBefore(startPos)}${runOpen}${rPr}${rest.map((x) => x.xml).join("")}</w:r>`);
      continue;
    }
    // Tách run theo ranh giới run gốc; phần tử giữ chèn đúng vị trí ký tự.
    const pieces: { oi: number; text: string; at: number }[] = [];
    for (let k = 0; k < r.text.length; k++) {
      const oi = runOf[startPos + k] ?? 0;
      const last = pieces[pieces.length - 1];
      const brk = kp < pending.length && pending[kp].at === startPos + k && k > 0;
      if (last && last.oi === oi && !brk) last.text += r.text[k];
      else pieces.push({ oi, text: r.text[k], at: startPos + k });
    }
    const tName = textEl.name;
    const xml = pieces
      .map((pc) => `${keepersBefore(pc.at)}${runOpen}${mergeRPr(orig[pc.oi]?.rPr ?? "", genRPr)}<${tName} xml:space="preserve">${escText(pc.text)}</${tName}></w:r>`)
      .join("");
    rewrite.set(key, xml);
  }
  const apply = (xml: string, scope: string): string => {
    let out = "";
    let cursor = 0;
    for (const k of children(xml)) {
      out += xml.slice(cursor, k.start);
      cursor = k.end;
      if (k.name === "w:r") {
        const key = `${k.start}:${k.xml.length}:${scope}`;
        out += rewrite.has(key) ? rewrite.get(key)! : k.xml;
      } else if ((k.name === "w:hyperlink" || k.name === "w:ins" || k.name === "w:del") && !isSelfClosing(k.xml)) {
        out += `${openOf(k.xml)}${apply(innerOf(k.xml), scope + "/" + k.name)}</${k.name}>`;
      } else out += k.xml;
    }
    return out + xml.slice(cursor);
  };
  return apply(content, "") + keepersBefore(Number.MAX_SAFE_INTEGER);
}

/** Gộp đoạn đã đổi với đoạn gốc. */
function mergeParagraph(genP: string, origP: string, dec: BlockDecision, ctx: MergeCtx): string {
  if (isSelfClosing(genP)) genP = "<w:p></w:p>";
  const genKids = kids(genP);
  const genPPr = genKids.find((k) => k.name === "w:pPr")?.xml ?? "";
  const origPPr = isSelfClosing(origP) ? "" : (kids(origP).find((k) => k.name === "w:pPr")?.xml ?? "");
  let pPr: string;
  const origSect = origPPr ? (kids(origPPr).find((k) => k.name === "w:sectPr")?.xml ?? "") : "";
  const gk = genPPr ? kids(genPPr) : [];
  const get = (n: string) => gk.find((k) => k.name === n)?.xml ?? null;
  if (dec.tagMatch) {
    pPr = origPPr && !isSelfClosing(origPPr) ? origPPr : "";
    if (dec.align && get("w:jc")) pPr = setChild(pPr, "w:jc", get("w:jc"), PPR_ORDER, "w:pPr");
    if (dec.indent && get("w:ind")) pPr = setChild(pPr, "w:ind", get("w:ind"), PPR_ORDER, "w:pPr");
    const gNum = get("w:numPr");
    const oNum = pPr ? kids(pPr).find((k) => k.name === "w:numPr") : undefined;
    if (dec.ctxChanged && dec.levelDelta && oNum) {
      // Thụt/lùi mục trong cùng danh sách: giữ numId gốc (đánh số liên tục, đúng định dạng cấp), chỉ đổi ilvl.
      const oIlvl = Number(attr(kids(oNum.xml).find((k) => k.name === "w:ilvl")?.xml ?? "<x/>", "w:val") ?? 0) || 0;
      const lvl = Math.max(0, Math.min(8, oIlvl + dec.levelDelta));
      const numId = kids(oNum.xml).find((k) => k.name === "w:numId")?.xml ?? "";
      pPr = setChild(pPr, "w:numPr", `<w:numPr><w:ilvl w:val="${lvl}"/>${numId}</w:numPr>`, PPR_ORDER, "w:pPr");
    } else if (dec.ctxChanged) {
      // Đổi loại/cấp danh sách hoặc bật/tắt trích dẫn: lấy đánh số, thụt lề, viền theo bản mới.
      pPr = setChild(pPr, "w:numPr", gNum, PPR_ORDER, "w:pPr");
      pPr = setChild(pPr, "w:ind", get("w:ind"), PPR_ORDER, "w:pPr");
      pPr = setChild(pPr, "w:pBdr", get("w:pBdr"), PPR_ORDER, "w:pPr");
      const style = pPr ? kids(pPr).find((k) => k.name === "w:pStyle") : undefined;
      if (style && /quote/i.test(attr(style.xml, "w:val") ?? "") && !get("w:pBdr")) pPr = setChild(pPr, "w:pStyle", null, PPR_ORDER, "w:pPr");
    } else if (gNum && !oNum) pPr = setChild(pPr, "w:numPr", gNum, PPR_ORDER, "w:pPr");
    pPr = setChild(pPr, "w:sectPr", dec.sect && origSect ? origSect : null, PPR_ORDER, "w:pPr");
  } else {
    pPr = setChild(genPPr, "w:sectPr", dec.sect && origSect ? origSect : null, PPR_ORDER, "w:pPr");
  }
  const contentStart = genKids.length && genKids[0].name === "w:pPr" ? genKids[0].end : 0;
  const content = innerOf(genP).slice(contentStart);
  const { runs, keepers } = isSelfClosing(origP) ? { runs: [], keepers: [] } : origRuns(origP, ctx.knownComments);
  const merged = remapRuns(content, runs, ctx, dec.first ? keepers : []);
  let open = isSelfClosing(origP) ? "<w:p>" : openOf(origP);
  if (!dec.first) open = open.replace(/\s(w14:paraId|w14:textId)="[^"]*"/g, "");
  return `${open}${pPr}${merged}</w:p>`;
}

/** Đoạn mới (không có nguồn): bỏ run dấu, chuyển tham chiếu chú thích. */
function plainGenParagraph(genP: string, ctx: MergeCtx): string {
  if (isSelfClosing(genP)) return genP;
  return `${openOf(genP)}${remapRuns(innerOf(genP), [], ctx)}</w:p>`;
}

/* -------------------- quan hệ, ảnh, đánh số, style -------------------- */

/** Bỏ thuộc tính có tiền tố namespace mà phần đích không khai báo (w14/w15… của docx khi chép sang gói LibreOffice). */
function stripUndeclared(fragment: string, targetPart: string): string {
  const declared = new Set([...targetPart.matchAll(/\sxmlns:(\w+)=/g)].map((m) => m[1]));
  declared.add("xml");
  return fragment.replace(/\s(\w+):[\w.-]+="[^"]*"/g, (m, pfx: string) => (declared.has(pfx) ? m : ""));
}

async function readRels(zip: JSZip, path: string): Promise<Map<string, { type: string; target: string; mode?: string }>> {
  const xml = (await zip.file(path)?.async("string")) ?? "";
  const out = new Map<string, { type: string; target: string; mode?: string }>();
  for (const m of xml.matchAll(/<Relationship\b([^>]*)\/?>/g)) {
    const id = attr(`<x${m[1]}>`, "Id");
    if (id) out.set(id, { type: attr(`<x${m[1]}>`, "Type") ?? "", target: attr(`<x${m[1]}>`, "Target") ?? "", mode: attr(`<x${m[1]}>`, "TargetMode") });
  }
  return out;
}

const relPath = (target: string) => "word/" + target.replace(/^\/?word\//, "").replace(/^\.\//, "");

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i++) if (a[i] !== b[i]) return false;
  return true;
}

/** Ảnh đã có trong gói gốc (cùng nội dung) → dùng lại quan hệ thay vì nhúng thêm bản sao. */
async function existingImageRel(ctx: MergeCtx, data: Uint8Array): Promise<string | null> {
  if (!ctx.mediaCache) {
    ctx.mediaCache = new Map();
    for (const [, r] of ctx.srcRels) {
      if (r.type !== IMAGE_REL || r.mode === "External") continue;
      const p = relPath(r.target);
      const d = await ctx.src.file(p)?.async("uint8array");
      if (!d) continue;
      const list = ctx.mediaCache.get(d.length) ?? [];
      list.push({ path: p, data: d });
      ctx.mediaCache.set(d.length, list);
    }
  }
  const hit = (ctx.mediaCache.get(data.length) ?? []).find((x) => sameBytes(x.data, data));
  if (!hit) return null;
  for (const [id, r] of ctx.srcRels) if (r.type === IMAGE_REL && relPath(r.target) === hit.path) return id;
  return null;
}

async function mapRel(ctx: MergeCtx, genId: string): Promise<string> {
  const hit = ctx.relMap.get(genId);
  if (hit) return hit;
  const r = ctx.genRels.get(genId);
  if (!r) return genId;
  // Liên kết ngoài trùng đích với quan hệ sẵn có → dùng lại (không thêm quan hệ mới mỗi lần sửa đoạn có liên kết).
  if (r.mode === "External") {
    for (const [id, x] of ctx.srcRels)
      if (x.type === r.type && x.target === r.target && x.mode === "External") {
        ctx.relMap.set(genId, id);
        return id;
      }
  }
  let target = r.target;
  if (r.mode !== "External" && r.type === IMAGE_REL) {
    const data = await ctx.gen.file(relPath(r.target))?.async("uint8array");
    if (data) {
      const reuse = await existingImageRel(ctx, data);
      if (reuse) {
        ctx.relMap.set(genId, reuse);
        return reuse;
      }
    }
    const ext = (/\.(\w+)$/.exec(r.target)?.[1] ?? "png").toLowerCase();
    let n = ctx.relIds.size;
    let name: string;
    do name = `media/taki-${++n}.${ext}`;
    while (ctx.src.file(`word/${name}`));
    if (data) {
      ctx.src.file(`word/${name}`, data);
      const list = ctx.mediaCache?.get(data.length) ?? [];
      list.push({ path: `word/${name}`, data });
      ctx.mediaCache?.set(data.length, list);
    }
    target = name;
    ctx.ctDefaults.add(ext);
  }
  const newId = newRelId(ctx);
  ctx.newRels.push(`<Relationship Id="${newId}" Type="${escAttr(r.type)}" Target="${escAttr(target)}"${r.mode ? ` TargetMode="${r.mode}"` : ""}/>`);
  if (r.type === IMAGE_REL || r.mode === "External") ctx.srcRels.set(newId, { type: r.type, target, mode: r.mode });
  ctx.relMap.set(genId, newId);
  return newId;
}

/** Đổi r:id/r:embed, numId, docPr id trong XML sinh ra cho khớp gói gốc. */
async function fixGenRefs(xml: string, ctx: MergeCtx): Promise<string> {
  const ids = new Set<string>();
  for (const m of xml.matchAll(/\br:(?:id|embed|link)="([^"]+)"/g)) ids.add(m[1]);
  for (const id of ids) await mapRel(ctx, id);
  let out = xml.replace(/\b(r:(?:id|embed|link))="([^"]+)"/g, (_, a: string, id: string) => `${a}="${ctx.relMap.get(id) ?? id}"`);
  out = out.replace(/<w:numId w:val="(\d+)"\/>/g, (_m, n: string) => {
    ctx.numUsed.add(n);
    return `<w:numId w:val="\uE010${n}\uE011"/>`;
  });
  out = out.replace(/(<wp:docPr\b[^>]*\bid=")(\d+)(")/g, (_, a: string, _n: string, c: string) => `${a}${ctx.docPrNext++}${c}`);
  return out;
}

async function prepareNumbering(ctx: MergeCtx, body: string): Promise<void> {
  // Chỉ numId sinh ra còn nằm trong thân cuối (đoạn gộp có thể giữ numId gốc thay cho numId sinh ra).
  const used = new Set([...ctx.numUsed].filter((n) => body.includes(`\uE010${n}\uE011`)));
  ctx.numMap = new Map();
  if (!used.size) return;
  const genNum = (await ctx.gen.file("word/numbering.xml")?.async("string")) ?? "";
  const srcNum = (await ctx.src.file("word/numbering.xml")?.async("string")) ?? "";
  const maxOf = (xml: string, re: RegExp) => Math.max(0, ...[...xml.matchAll(re)].map((m) => Number(m[1])));
  let absNext = maxOf(srcNum, /w:abstractNumId="(\d+)"/g) + 1;
  let numNext = maxOf(srcNum, /<w:num w:numId="(\d+)"/g) + 1;
  const absMap = new Map<string, string>();
  for (const n of used) {
    const numEl = new RegExp(`<w:num w:numId="${n}"[^>]*>[\\s\\S]*?</w:num>`).exec(genNum)?.[0];
    if (!numEl) continue;
    const absId = /<w:abstractNumId w:val="(\d+)"\/>/.exec(numEl)?.[1];
    if (!absId) continue;
    if (!absMap.has(absId)) {
      const absEl = new RegExp(`<w:abstractNum\\b[^>]*w:abstractNumId="${absId}"[^>]*>[\\s\\S]*?</w:abstractNum>`).exec(genNum)?.[0];
      if (!absEl) continue;
      const nid = String(absNext++);
      absMap.set(absId, nid);
      ctx.numAdds.abs.push(absEl.replace(/w:abstractNumId="\d+"/, () => `w:abstractNumId="${nid}"`));
    }
    const newNum = String(numNext++);
    ctx.numMap.set(n, newNum);
    ctx.numAdds.nums.push(numEl.replace(/<w:num w:numId="\d+"/, `<w:num w:numId="${newNum}"`).replace(/<w:abstractNumId w:val="\d+"\/>/, `<w:abstractNumId w:val="${absMap.get(absId)}"/>`));
  }
}

async function addPartRel(ctx: MergeCtx, type: string, target: string, partName: string, contentType: string): Promise<void> {
  ctx.newRels.push(`<Relationship Id="${newRelId(ctx)}" Type="${type}" Target="${target}"/>`);
  let ct = (await ctx.src.file("[Content_Types].xml")?.async("string")) ?? "";
  if (!ct.includes(`PartName="${partName}"`)) ct = ct.replace("</Types>", `<Override PartName="${partName}" ContentType="${contentType}"/></Types>`);
  ctx.src.file("[Content_Types].xml", ct);
}

async function writeNumbering(ctx: MergeCtx): Promise<void> {
  if (!ctx.numAdds.nums.length) return;
  const path = "word/numbering.xml";
  let xml = (await ctx.src.file(path)?.async("string")) ?? "";
  if (!xml) {
    xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:numbering xmlns:w="${W_NS}"></w:numbering>`;
    await addPartRel(ctx, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering", "numbering.xml", "/word/numbering.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml");
  }
  ctx.numAdds.abs = ctx.numAdds.abs.map((x) => stripUndeclared(x, xml));
  ctx.numAdds.nums = ctx.numAdds.nums.map((x) => stripUndeclared(x, xml));
  // abstractNum phải đứng trước mọi w:num.
  const firstNum = xml.search(/<w:num\b/);
  const absXml = ctx.numAdds.abs.join("");
  xml = firstNum >= 0 ? xml.slice(0, firstNum) + absXml + xml.slice(firstNum) : xml.replace(/(<w:numIdMacAtCleanup\b|<\/w:numbering>)/, (m) => `${absXml}${m}`);
  xml = xml.replace(/(<w:numIdMacAtCleanup\b|<\/w:numbering>)/, (m) => `${ctx.numAdds.nums.join("")}${m}`);
  ctx.src.file(path, xml);
}

/** Style mà phần sinh ra dùng nhưng gói gốc thiếu: ánh xạ theo tên, không có thì chép sang. */
async function mergeStyles(ctx: MergeCtx, body: string): Promise<string> {
  for (const m of body.matchAll(/<w:(?:pStyle|rStyle) w:val="([^"]+)"\/>/g)) ctx.genStyleIds.add(m[1]);
  if (!ctx.genStyleIds.size) return body;
  const srcStyles = (await ctx.src.file("word/styles.xml")?.async("string")) ?? "";
  const genStyles = (await ctx.gen.file("word/styles.xml")?.async("string")) ?? "";
  if (!srcStyles) return body;
  const styleEls = (xml: string) => [...xml.matchAll(/<w:style\b[^>]*>[\s\S]*?<\/w:style>/g)].map((m) => m[0]);
  const srcList = styleEls(srcStyles);
  const idOf = (s: string) => attr(s, "w:styleId") ?? "";
  const nameOf = (s: string) => (/<w:name w:val="([^"]*)"/.exec(s)?.[1] ?? "").toLowerCase();
  const srcIds = new Set(srcList.map(idOf));
  const rename = new Map<string, string>();
  const add: string[] = [];
  for (const id of ctx.genStyleIds) {
    if (srcIds.has(id)) continue;
    const g = styleEls(genStyles).find((s) => idOf(s) === id);
    const gName = g ? nameOf(g) : id.toLowerCase();
    const byName = srcList.find((s) => nameOf(s) === gName || nameOf(s).replace(/\s/g, "") === gName.replace(/\s/g, ""));
    if (byName) rename.set(id, idOf(byName));
    else if (g) add.push(g);
  }
  if (add.length) ctx.src.file("word/styles.xml", srcStyles.replace("</w:styles>", () => `${add.map((x) => stripUndeclared(x, srcStyles)).join("")}</w:styles>`));
  if (!rename.size) return body;
  return body.replace(/<w:(pStyle|rStyle) w:val="([^"]+)"\/>/g, (m, k: string, id: string) => (rename.has(id) ? `<w:${k} w:val="${rename.get(id)}"/>` : m));
}

/**
 * Nhận xét: phần thân do trình soạn quản lý → thay bằng bản sinh ra; nhận xét gắn trong header/footer/
 * chú thích (trình soạn không thấy) được giữ lại. Không còn nhận xét nào → gỡ phần nhận xét.
 */
async function mergeComments(ctx: MergeCtx): Promise<void> {
  const parts = ["comments.xml", "commentsExtended.xml", "commentsIds.xml", "commentsExtensible.xml"];
  const relsPath = "word/_rels/document.xml.rels";
  const srcComments = (await ctx.src.file("word/comments.xml")?.async("string")) ?? "";
  // Mã nhận xét được tham chiếu ngoài thân (header, footer, footnotes, endnotes).
  const outside = new Set<string>();
  for (const name of Object.keys(ctx.src.files).filter((n) => /^word\/(header\d*|footer\d*|footnotes|endnotes)\.xml$/.test(n))) {
    const x = (await ctx.src.file(name)!.async("string")) as string;
    for (const m of x.matchAll(/<w:comment(?:Reference|RangeStart)\b[^>]*w:id="([^"]+)"/g)) outside.add(m[1]);
  }
  const kept = outside.size ? [...srcComments.matchAll(/<w:comment\b[^>]*>[\s\S]*?<\/w:comment>/g)].map((m) => m[0]).filter((c) => outside.has(attr(c, "w:id") ?? "")) : [];
  const genComments = (await ctx.gen.file("word/comments.xml")?.async("string")) ?? "";
  const genHas = /<w:comment\b/.test(genComments);
  if (!srcComments && !genHas) return;
  let rels = (await ctx.src.file(relsPath)?.async("string")) ?? "";
  let ct = (await ctx.src.file("[Content_Types].xml")?.async("string")) ?? "";
  for (const p of parts) {
    rels = rels.replace(new RegExp(`<Relationship\\b[^>]*Target="(?:/word/)?${p.replace(".", "\\.")}"[^>]*/>`, "g"), "");
    ct = ct.replace(new RegExp(`<Override\\b[^>]*PartName="/word/${p.replace(".", "\\.")}"[^>]*/>`, "g"), "");
    ctx.src.remove(`word/${p}`);
  }
  let comments = genHas ? genComments : kept.length ? srcComments.replace(/(<w:comments\b[^>]*>)[\s\S]*(<\/w:comments>)/, "$1$2") : "";
  if (kept.length) comments = comments.replace("</w:comments>", () => `${kept.map((c) => stripUndeclared(c, comments)).join("")}</w:comments>`);
  const genCt = (await ctx.gen.file("[Content_Types].xml")?.async("string")) ?? "";
  const write = (p: string, data: string, type: string, fallbackCt: string) => {
    ctx.src.file(`word/${p}`, data);
    const ctype = new RegExp(`PartName="/word/${p.replace(".", "\\.")}" ContentType="([^"]+)"`).exec(genCt)?.[1] ?? fallbackCt;
    rels = rels.replace("</Relationships>", `<Relationship Id="${newRelId(ctx)}" Type="${type}" Target="${p}"/></Relationships>`);
    ct = ct.replace("</Types>", `<Override PartName="/word/${p}" ContentType="${ctype}"/></Types>`);
  };
  if (comments) write("comments.xml", comments, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments", "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml");
  const ext = genHas ? await ctx.gen.file("word/commentsExtended.xml")?.async("string") : undefined;
  if (ext) write("commentsExtended.xml", ext, "http://schemas.microsoft.com/office/2011/relationships/commentsExtended", "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml");
  ctx.src.file(relsPath, rels);
  ctx.src.file("[Content_Types].xml", ct);
}

/** Gỡ quan hệ ảnh không còn được thân tham chiếu, và tệp ảnh không còn quan hệ nào trỏ tới. */
async function removeOrphanImages(src: JSZip, docXml: string): Promise<void> {
  const relsPath = "word/_rels/document.xml.rels";
  let rels = (await src.file(relsPath)?.async("string")) ?? "";
  const used = new Set([...docXml.matchAll(/\br:(?:id|embed|link|pict)="([^"]+)"/g)].map((m) => m[1]));
  const removed: string[] = [];
  let changed = false;
  rels = rels.replace(/<Relationship\b[^>]*\/>/g, (m) => {
    const id = attr(m, "Id") ?? "";
    if (used.has(id)) return m;
    // Liên kết ngoài không còn đoạn nào dùng (đoạn chứa nó đã sửa/xóa) → gỡ quan hệ thừa.
    if (attr(m, "Type") === HYPERLINK_REL && attr(m, "TargetMode") === "External") {
      changed = true;
      return "";
    }
    if (attr(m, "Type") !== IMAGE_REL || attr(m, "TargetMode") === "External") return m;
    removed.push(relPath(attr(m, "Target") ?? ""));
    changed = true;
    return "";
  });
  if (!changed) return;
  src.file(relsPath, rels);
  if (!removed.length) return;
  // Tệp ảnh còn được phần khác (header…) dùng thì giữ.
  const allRels = await Promise.all(Object.keys(src.files).filter((n) => n.endsWith(".rels")).map(async (n) => (await src.file(n)!.async("string")) as string));
  for (const p of removed) {
    const base = p.replace(/^word\//, "");
    if (!allRels.some((x) => x.includes(`Target="${base}"`) || x.includes(`Target="/${p}"`) || x.includes(`Target="../${base}"`))) src.remove(p);
  }
}

/* -------------------- bảng -------------------- */

const cellsOf = (tr: string) => kids(tr).filter((k) => k.name === "w:tc");

/** Đoạn dấu bảng: đoạn đầu tiên của ô đầu tiên của hàng đầu tiên (chỉ chứa dấu). */
function tableMarker(tbl: string): { dec: BlockDecision | null; tbl: string } {
  const tr = kids(tbl).find((k) => k.name === "w:tr");
  const tc = tr ? cellsOf(tr.xml)[0] : undefined;
  const p = tc ? kids(tc.xml).find((k) => k.name === "w:p") : undefined;
  if (!tr || !tc || !p) return { dec: null, tbl };
  const { tableDec, dec } = takeMarker(p.xml);
  if (!tableDec || dec) return { dec: null, tbl };
  // Bỏ đoạn dấu khỏi ô (vị trí tuyệt đối trong chuỗi bảng).
  const trStart = startTag(tbl).length + tr.start;
  const tcStart = trStart + startTag(tr.xml).length + tc.start;
  const pStart = tcStart + startTag(tc.xml).length + p.start;
  return { dec: tableDec, tbl: tbl.slice(0, pStart) + tbl.slice(pStart + p.xml.length) };
}

async function mergeTable(genTbl: string, origTbl: string, ctx: MergeCtx): Promise<string> {
  const g = kids(genTbl);
  const o = kids(origTbl);
  const gRows = g.filter((k) => k.name === "w:tr");
  const oRows = o.filter((k) => k.name === "w:tr");
  const sameShape = gRows.length === oRows.length && gRows.every((r, i) => cellsOf(r.xml).length === cellsOf(oRows[i].xml).length);
  const oTblPr = o.find((k) => k.name === "w:tblPr")?.xml ?? "";
  const oGrid = o.find((k) => k.name === "w:tblGrid")?.xml ?? "";
  if (!sameShape) {
    // Đổi cấu trúc (thêm/xóa hàng/cột, gộp/tách ô): dựng lại từ bảng sinh ra nhưng
    // - lưới cột = tổng gridSpan lớn nhất của các hàng (độ rộng gốc khi cùng số cột, ngược lại chia lại tổng gốc);
    // - ô còn lại giữ tcPr gốc (nền, viền, căn dọc, lề) — chỉ cấu trúc (gridSpan, vMerge, tcW) theo bản mới;
    // - thuộc tính bảng (tblPr: viền, độ rộng, style) giữ gốc.
    const span = (tc: string) => Number(attr(kids(kids(tc).find((x) => x.name === "w:tcPr")?.xml ?? "<x/>").find((x) => x.name === "w:gridSpan")?.xml ?? "<x/>", "w:val") ?? 1) || 1;
    const cols = Math.max(1, ...gRows.map((r) => cellsOf(r.xml).reduce((a, c) => a + span(c.xml), 0)));
    const oWidths = oGrid ? kids(oGrid).filter((k) => k.name === "w:gridCol").map((k) => Number(attr(k.xml, "w:w") ?? 0)) : [];
    const total = oWidths.reduce((a, b) => a + b, 0) || Number(attr(kids(oTblPr || "<x/>").find((x) => x.name === "w:tblW")?.xml ?? "<x/>", "w:w") ?? 0) || 9000;
    let widths: number[];
    if (oWidths.length === cols) widths = oWidths;
    else {
      const avg = Math.round(total / cols);
      widths = Array.from({ length: cols }, () => avg);
    }
    const grid = `<w:tblGrid>${widths.map((w) => `<w:gridCol w:w="${w}"/>`).join("")}</w:tblGrid>`;
    const rows: string[] = [];
    for (const r of gRows) {
      const cells: string[] = [];
      let col = 0;
      for (const k of kids(r.xml)) {
        if (k.name !== "w:tc") {
          cells.push(k.xml);
          continue;
        }
        const genPr = kids(k.xml).find((x) => x.name === "w:tcPr")?.xml ?? "";
        const n = span(k.xml);
        const w = widths.slice(col, col + n).reduce((a, b) => a + b, 0);
        col += n;
        cells.push(await cellXml(k.xml, cellPrFor(k.xml, genPr, w, ctx), ctx));
      }
      rows.push(`${openOf(r.xml)}${cells.join("")}</w:tr>`);
    }
    return `${openOf(origTbl)}${oTblPr || (g.find((k) => k.name === "w:tblPr")?.xml ?? "")}${grid}${rows.join("")}</w:tbl>`;
  }
  let out = "";
  let cursor = 0;
  const oInner = innerOf(origTbl);
  let ri = 0;
  for (const k of children(oInner)) {
    out += oInner.slice(cursor, k.start);
    cursor = k.end;
    if (k.name !== "w:tr") {
      out += k.xml;
      continue;
    }
    const gCells = cellsOf(gRows[ri].xml);
    ri++;
    let rowOut = "";
    let rc = 0;
    const rInner = innerOf(k.xml);
    let ci = 0;
    for (const c of children(rInner)) {
      rowOut += rInner.slice(rc, c.start);
      rc = c.end;
      if (c.name !== "w:tc") {
        rowOut += c.xml;
        continue;
      }
      const tcPr = kids(c.xml).find((x) => x.name === "w:tcPr")?.xml ?? "";
      rowOut += await cellXml(gCells[ci++].xml, tcPr, ctx, openOf(c.xml));
    }
    rowOut += rInner.slice(rc);
    out += `${openOf(k.xml)}${rowOut}</w:tr>`;
  }
  out += oInner.slice(cursor);
  return `${openOf(origTbl)}${out}</w:tbl>`;
}

const TCPR_ORDER = ["w:cnfStyle", "w:tcW", "w:gridSpan", "w:hMerge", "w:vMerge", "w:tcBorders", "w:shd", "w:noWrap", "w:tcMar", "w:textDirection", "w:tcFitText", "w:vAlign", "w:hideMark", "w:headers", "w:cellIns", "w:cellDel", "w:cellMerge", "w:tcPrChange"];

/** tcPr cho ô sau khi bảng đổi cấu trúc: tcPr gốc của ô chứa đoạn đầu tiên, cấu trúc theo bản sinh ra. */
function cellPrFor(genTc: string, genPr: string, width: number, ctx: MergeCtx): string {
  let origPr: string | undefined;
  for (const p of kids(genTc).filter((x) => x.name === "w:p")) {
    const dec = takeMarker(p.xml).dec;
    const id = dec?.ids[0];
    if (id && ctx.model.cellPr.has(id)) {
      origPr = ctx.model.cellPr.get(id);
      break;
    }
  }
  if (origPr === undefined) return genPr;
  const g = genPr ? kids(genPr) : [];
  const get = (n: string) => g.find((k) => k.name === n)?.xml ?? null;
  let pr = origPr && !isSelfClosing(origPr) ? origPr : "<w:tcPr></w:tcPr>";
  pr = setChild(pr, "w:gridSpan", get("w:gridSpan"), TCPR_ORDER, "w:tcPr");
  pr = setChild(pr, "w:hMerge", null, TCPR_ORDER, "w:tcPr");
  pr = setChild(pr, "w:vMerge", get("w:vMerge"), TCPR_ORDER, "w:tcPr");
  pr = setChild(pr, "w:tcW", `<w:tcW w:w="${width}" w:type="dxa"/>`, TCPR_ORDER, "w:tcPr");
  return pr;
}

async function cellXml(genTc: string, tcPr: string, ctx: MergeCtx, open?: string): Promise<string> {
  const content = isSelfClosing(genTc) ? "" : innerOf(genTc);
  return `${open ?? openOf(genTc)}${tcPr}${await mergeCellContent(content, ctx)}</w:tc>`;
}

async function mergeCellContent(content: string, ctx: MergeCtx): Promise<string> {
  const parts: string[] = [];
  for (const k of children(content)) {
    if (k.name === "w:tcPr") continue;
    if (k.name === "w:p") {
      const r = await emitParagraph(k.xml, ctx, false);
      if (r !== null) parts.push(r);
    } else if (k.name === "w:tbl") parts.push(await emitTable(k.xml, ctx));
    else parts.push(await fixGenRefs(k.xml, ctx));
  }
  // Ô bảng phải kết thúc bằng đoạn.
  if (!parts.length || !/(<\/w:p>|<w:p\/>|<w:p\s[^>]*\/>)$/.test(parts[parts.length - 1])) parts.push("<w:p/>");
  return parts.join("");
}

/* -------------------- thân tài liệu -------------------- */

function flushDeletedBefore(index: number, ctx: MergeCtx, out: string[]): void {
  const usedIdx = [...ctx.willUse];
  for (const b of ctx.model.blocks) {
    if (b.index >= index) break;
    if (ctx.willUse.has(b.index) || ctx.flushed.has(b.index)) continue;
    ctx.flushed.add(b.index);
    if (b.lead) out.push(b.lead);
    if (b.kind === "p" && !isSelfClosing(b.xml)) {
      const pPr = kids(b.xml).find((k) => k.name === "w:pPr")?.xml ?? "";
      const sect = pPr && !isSelfClosing(pPr) ? kids(pPr).find((k) => k.name === "w:sectPr")?.xml : undefined;
      // Ngắt section của đoạn đã xóa chỉ giữ khi cả hai phía còn nội dung (không để lại trang trống).
      if (sect && usedIdx.some((i) => i < b.index) && usedIdx.some((i) => i > b.index)) out.push(`<w:p><w:pPr>${sect}</w:pPr></w:p>`);
    }
  }
}

function useBlock(index: number, ctx: MergeCtx, out: string[]): void {
  flushDeletedBefore(index, ctx, out);
  if (ctx.used.has(index)) return;
  ctx.used.add(index);
  const b = ctx.model.blocks[index];
  if (b?.lead && !ctx.flushed.has(index)) out.push(b.lead);
  ctx.flushed.add(index);
}

/** Một đoạn sinh ra → XML cuối (null = bỏ). `top` = đoạn cấp thân (theo dõi khối gốc). */
async function emitParagraph(genP: string, ctx: MergeCtx, top: boolean, out?: string[]): Promise<string | null> {
  const { p, dec } = takeMarker(genP);
  if (!dec) return plainGenParagraph(await fixGenRefs(p, ctx), ctx);
  if (dec.drop) return null;
  const id = dec.ids[0];
  const origP = ctx.model.paras.get(id);
  const owner = ctx.model.owner.get(id);
  if (top && out && owner !== undefined && dec.first) useBlock(owner, ctx, out);
  if (dec.unchanged && origP) {
    if (dec.ids.length > 1) return dec.ids.map((x) => ctx.model.paras.get(x) ?? "").join("");
    return origP;
  }
  if (!origP) return plainGenParagraph(await fixGenRefs(p, ctx), ctx);
  // Đổi tham chiếu (rId, numId, docPr) trên phần SINH RA trước khi gộp — XML gốc giữ nguyên số của nó.
  return mergeParagraph(await fixGenRefs(p, ctx), origP, dec, ctx);
}

async function emitTable(genTbl: string, ctx: MergeCtx, out?: string[]): Promise<string> {
  const { dec, tbl } = tableMarker(genTbl);
  const tid = dec?.ids[0];
  const orig = tid ? ctx.model.tables.get(tid) : undefined;
  if (!dec || !orig || !tid) return rebuildGenTable(tbl, ctx);
  const owner = ctx.model.owner.get(tid);
  const isTop = !tid.includes(".");
  if (out && isTop && dec.first && owner !== undefined) useBlock(owner, ctx, out);
  if (dec.unchanged) return orig;
  return mergeTable(tbl, orig, ctx);
}

async function rebuildGenTable(tbl: string, ctx: MergeCtx): Promise<string> {
  const rows: string[] = [];
  for (const k of kids(tbl)) {
    if (k.name !== "w:tr") {
      rows.push(await fixGenRefs(k.xml, ctx));
      continue;
    }
    const cells: string[] = [];
    for (const c of kids(k.xml)) cells.push(c.name === "w:tc" ? await cellXml(c.xml, kids(c.xml).find((x) => x.name === "w:tcPr")?.xml ?? "", ctx) : c.xml);
    rows.push(`${openOf(k.xml)}${cells.join("")}</w:tr>`);
  }
  return `${openOf(tbl)}${rows.join("")}</w:tbl>`;
}

/** Khối nguồn sẽ có mặt trong tài liệu mới — tính trước để không chép thừa ngắt section khi khối bị dời. */
function plannedUse(els: XmlEl[], model: SourceModel): Set<number> {
  const out = new Set<number>();
  const visitP = (xml: string) => {
    const { dec } = takeMarker(xml);
    if (!dec || dec.drop || !dec.first) return;
    for (const id of dec.unchanged ? dec.ids : dec.ids.slice(0, 1)) {
      const o = model.owner.get(id);
      if (o !== undefined && (!id.includes(".") || model.blocks[o]?.kind === "sdt")) out.add(o);
    }
  };
  for (const el of els) {
    if (el.name === "w:p") visitP(el.xml);
    else if (el.name === "w:tbl") {
      const { dec } = tableMarker(el.xml);
      const id = dec?.ids[0];
      if (dec?.first && id && !id.includes(".")) {
        const o = model.owner.get(id);
        if (o !== undefined) out.add(o);
      }
    }
  }
  return out;
}

function patchPage(sectPr: string, page: DocxSource["page"], now: DocxSource["page"]): string {
  if (!sectPr || !now) return sectPr;
  const m0 = page?.margins;
  const m1 = now.margins;
  const sameMargins = !m1 || (!!m0 && m0.top === m1.top && m0.right === m1.right && m0.bottom === m1.bottom && m0.left === m1.left);
  const sameSize = (page?.pageSize ?? "A4") === (now.pageSize ?? "A4");
  const sameOrient = !!page?.landscape === !!now.landscape;
  if (sameSize && sameOrient && sameMargins) return sectPr;
  let out = sectPr;
  const oldPg = kids(sectPr).find((k) => k.name === "w:pgSz")?.xml;
  // Chỉ ghi lại khổ giấy khi khổ/hướng thật sự đổi — đổi lề trên tài liệu A5/Legal/khổ riêng giữ nguyên pgSz gốc.
  if (!sameSize || !sameOrient) {
    let w: number;
    let h: number;
    const ow = Number(attr(oldPg ?? "<x/>", "w:w") ?? 0);
    const oh = Number(attr(oldPg ?? "<x/>", "w:h") ?? 0);
    if (sameSize && ow > 0 && oh > 0) {
      // Chỉ đổi hướng: giữ kích thước gốc (kể cả khổ riêng), đổi chiều.
      const short = Math.min(ow, oh);
      const long = Math.max(ow, oh);
      w = now.landscape ? long : short;
      h = now.landscape ? short : long;
    } else {
      const sizes = { A4: { w: 11906, h: 16838 }, Letter: { w: 12240, h: 15840 } } as const;
      const sz = sizes[now.pageSize ?? "A4"] ?? sizes.A4;
      w = now.landscape ? sz.h : sz.w;
      h = now.landscape ? sz.w : sz.h;
    }
    let pg = oldPg ? oldPg.replace(/\sw:(w|h|orient)="[^"]*"/g, "") : "<w:pgSz/>";
    pg = pg.replace(/^<w:pgSz/, `<w:pgSz w:w="${w}" w:h="${h}"${now.landscape ? ' w:orient="landscape"' : ""}`);
    out = setChild(out, "w:pgSz", pg, SECTPR_ORDER, "w:sectPr");
  }
  if (now.margins && !sameMargins) {
    const m = now.margins;
    const oldMar = kids(out).find((k) => k.name === "w:pgMar")?.xml;
    let mar = oldMar ? oldMar.replace(/\sw:(top|right|bottom|left)="[^"]*"/g, "") : '<w:pgMar w:header="709" w:footer="709" w:gutter="0"/>';
    mar = mar.replace(/^<w:pgMar/, `<w:pgMar w:top="${m.top}" w:right="${m.right}" w:bottom="${m.bottom}" w:left="${m.left}"`);
    out = setChild(out, "w:pgMar", mar, SECTPR_ORDER, "w:sectPr");
  }
  return out;
}

/**
 * Tham chiếu chỉ được xuất hiện một lần: mỗi nhận xét một commentRangeStart/End/Reference, mỗi chú thích một
 * footnote/endnoteReference. Dán bản sao (kể cả trước bản gốc được chép nguyên) tạo bản trùng → giữ lần đầu.
 */
export function dedupeReferences(body: string): string {
  const seen = new Set<string>();
  const once = (key: string) => {
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  };
  let out = body.replace(/<w:(commentRangeStart|commentRangeEnd)\b[^>]*\bw:id="([^"]+)"[^>]*\/>/g, (m, k: string, id: string) => (once(`${k}:${id}`) ? m : ""));
  out = out.replace(/<w:r\b[^>]*>(?:(?!<\/w:r>)[\s\S])*?<w:(commentReference|footnoteReference|endnoteReference)\b[^>]*\bw:id="([^"]+)"[^>]*\/>(?:(?!<\/w:r>)[\s\S])*?<\/w:r>/g, (m, k: string, id: string) =>
    once(`${k}:${id}`) ? m : "",
  );
  return out;
}

export interface MergeOptions {
  /** Thiết lập trang hiện tại trong trình soạn. */
  page?: DocxSource["page"];
  /** Mã nhận xét trình soạn đang quản lý (mã gốc). */
  comments?: string[];
  /** Ô trường/công thức đã sửa trong trình soạn (khóa → mã trường mới / OMML mới). */
  opaqueEdits?: OpaqueEdits;
}

/** Ghép DOCX do exportDocx sinh ra (có dấu khối) vào gói gốc. */
export async function mergeIntoSource(genBytes: Uint8Array, source: DocxSource, opts: MergeOptions = {}): Promise<Uint8Array> {
  const src = await JSZip.loadAsync(source.bytes);
  const gen = await JSZip.loadAsync(genBytes);
  const srcDoc = (await src.file("word/document.xml")?.async("string")) ?? "";
  const model = modelSource(srcDoc);
  const genDoc = (await gen.file("word/document.xml")?.async("string")) ?? "";
  if (!model) return genBytes;
  const srcRels = await readRels(src, "word/_rels/document.xml.rels");
  const genBodyOpen = /<w:body\b[^>]*>/.exec(genDoc)!;
  const genBody = genDoc.slice(genBodyOpen.index + genBodyOpen[0].length, genDoc.lastIndexOf("</w:body>"));
  const els = children(genBody);
  const ctx: MergeCtx = {
    src,
    gen,
    model,
    genRels: await readRels(gen, "word/_rels/document.xml.rels"),
    srcRels,
    relIds: new Set(srcRels.keys()),
    relMap: new Map(),
    newRels: [],
    numMap: null,
    numUsed: new Set(),
    numAdds: { abs: [], nums: [] },
    genStyleIds: new Set(),
    docPrNext: Math.max(0, ...[...srcDoc.matchAll(/<wp:docPr\b[^>]*\bid="(\d+)"/g)].map((m) => Number(m[1]))) + 1,
    willUse: plannedUse(els, model),
    used: new Set(),
    flushed: new Set(),
    opaque: new Map(),
    opaqueUsed: new Set(),
    ctDefaults: new Set(),
    knownComments: new Set(opts.comments ?? []),
    mediaCache: null,
  };
  // Trường / công thức trong đoạn: chỗ giữ op:<n> → XML gốc (cùng thứ tự quét với lúc mở).
  for (const [k, v] of inlineObjectMap(srcDoc, source.prefix)) ctx.opaque.set(k, opts.opaqueEdits?.[k] ? applyOpaqueEdit(v, opts.opaqueEdits[k]) : v);
  // Run gốc chứa tham chiếu chú thích.
  for (const m of srcDoc.matchAll(/<w:r\b(?:(?!<\/w:r>)[\s\S])*?<w:(footnote|endnote)Reference\b[^>]*w:id="(-?\d+)"[\s\S]*?<\/w:r>/g)) {
    ctx.opaque.set(`${m[1] === "footnote" ? "fn" : "en"}:${m[2]}`, m[0]);
  }
  const out: string[] = [];
  for (let i = 0; i < els.length; i++) {
    const el = els[i];
    if (el.name === "w:sectPr") continue;
    if (el.name === "w:tbl") {
      out.push(await emitTable(el.xml, ctx, out));
      continue;
    }
    if (el.name !== "w:p") {
      out.push(await fixGenRefs(el.xml, ctx));
      continue;
    }
    // Điều khiển nội dung cấp thân (w:sdt): các đoạn thành viên liền nhau →
    // - mọi đoạn chưa đổi: chép nguyên sdt gốc;
    // - có đoạn đã sửa/tách: gộp từng đoạn rồi bọc lại trong sdtPr/sdtContent gốc (không mất điều khiển).
    const { dec } = takeMarker(el.xml);
    if (dec && dec.first && dec.ids.length >= 1) {
      const owner = ctx.model.owner.get(dec.ids[0]);
      const block = owner !== undefined ? ctx.model.blocks[owner] : undefined;
      if (block && block.kind === "sdt" && block.members[0] === dec.ids[0]) {
        const group: number[] = [];
        for (let k = i; k < els.length; k++) {
          const e2 = els[k];
          const d2 = e2.name === "w:p" ? takeMarker(e2.xml).dec : null;
          if (!d2 || !d2.ids.length || !d2.ids.every((x) => block.members.includes(x))) break;
          group.push(k);
        }
        const allSame = group.length === block.members.length && group.every((k, n) => {
          const d2 = takeMarker(els[k].xml).dec!;
          return d2.unchanged && d2.ids.length === 1 && d2.ids[0] === block.members[n];
        });
        if (allSame) {
          useBlock(block.index, ctx, out);
          out.push(block.xml);
          i += group.length - 1;
          continue;
        }
        const sk = kids(block.xml);
        const content = sk.find((x) => x.name === "w:sdtContent")?.xml ?? "";
        const onlyParas = !!content && kids(content).every((x) => /^(w:p|w:bookmarkStart|w:bookmarkEnd|w:commentRangeStart|w:commentRangeEnd|w:permStart|w:permEnd)$/.test(x.name));
        if (onlyParas) {
          useBlock(block.index, ctx, out);
          const inner: string[] = [];
          for (const k of group) {
            const r = await emitParagraph(els[k].xml, ctx, false);
            if (r !== null) inner.push(r);
          }
          if (!inner.length) inner.push("<w:p/>");
          const pr = sk.filter((x) => x.name === "w:sdtPr" || x.name === "w:sdtEndPr").map((x) => x.xml).join("");
          out.push(`${openOf(block.xml)}${pr}<w:sdtContent>${inner.join("")}</w:sdtContent></w:sdt>`);
          i += group.length - 1;
          continue;
        }
      }
    }
    const r = await emitParagraph(el.xml, ctx, true, out);
    if (r !== null) out.push(r);
  }
  flushDeletedBefore(Number.MAX_SAFE_INTEGER, ctx, out);
  await prepareNumbering(ctx, out.join(""));
  const genSect = children(genBody).find((k) => k.name === "w:sectPr")?.xml ?? "";
  const sectPr = model.sectPr ? patchPage(model.sectPr, source.page, opts.page) : genSect;
  let body = (out.join("") + model.trailing + sectPr).replace(/\uE010(\d+)\uE011/g, (_m, n: string) => ctx.numMap?.get(n) ?? n);
  body = await mergeStyles(ctx, body);
  body = dedupeReferences(body);

  // Khai báo namespace mà phần sinh ra dùng nhưng gốc thiếu.
  let head = model.head;
  const rootOpen = /<w:document\b[^>]*>/.exec(head);
  const genRoot = /<w:document\b[^>]*>/.exec(genDoc)?.[0] ?? "";
  if (rootOpen) {
    let root = rootOpen[0];
    for (const m of genRoot.matchAll(/\sxmlns:(\w+)="([^"]*)"/g)) if (!new RegExp(`\\sxmlns:${m[1]}=`).test(root)) root = root.replace(/>$/, () => ` xmlns:${m[1]}="${m[2]}">`);
    head = head.replace(rootOpen[0], root);
  }
  const finalDoc = head + body + model.tail;
  src.file("word/document.xml", finalDoc);

  await writeNumbering(ctx);
  await mergeComments(ctx);
  if (ctx.newRels.length) {
    const relsPathDoc = "word/_rels/document.xml.rels";
    const rels = (await src.file(relsPathDoc)?.async("string")) ?? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${REL_NS}"></Relationships>`;
    src.file(relsPathDoc, rels.replace("</Relationships>", () => `${ctx.newRels.join("")}</Relationships>`));
  }
  await removeOrphanImages(src, finalDoc);
  if (ctx.ctDefaults.size) {
    let ct = (await src.file("[Content_Types].xml")?.async("string")) ?? "";
    const types: Record<string, string> = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", bmp: "image/bmp", emf: "image/x-emf", wmf: "image/x-wmf" };
    for (const ext of ctx.ctDefaults) ct = addContentTypeDefault(ct, ext, types[ext] ?? "application/octet-stream");
    src.file("[Content_Types].xml", ct);
  }
  return src.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

/**
 * Thêm `<Default Extension=… ContentType=…/>` nếu chưa có Default cho đuôi đó. Gói gốc chỉ khai báo bằng Override
 * (không có Default nào) vẫn được: chèn ngay sau thẻ mở `<Types>`.
 */
export function addContentTypeDefault(ct: string, ext: string, type: string): string {
  if (new RegExp(`<Default\\b[^>]*\\bExtension="${ext}"`, "i").test(ct)) return ct;
  const def = `<Default Extension="${ext}" ContentType="${type}"/>`;
  if (ct.includes("<Default ")) return ct.replace("<Default ", () => `${def}<Default `);
  const open = /<Types\b[^>]*>/.exec(ct);
  return open ? ct.replace(open[0], () => open[0] + def) : ct;
}

/** Lớn nhất của các w:id chú thích/thay đổi trong gói gốc — để mã mới không trùng. */
export function maxAnnotationId(docXml: string): number {
  return Math.max(0, ...[...docXml.matchAll(/<w:(?:ins|del|commentRangeStart|moveFrom|moveTo|rPrChange|pPrChange)\b[^>]*\bw:id="(\d+)"/g)].map((m) => Number(m[1])));
}

/** Kiểm tra mọi phần XML của gói là XML hợp lệ — không ghi tệp hỏng. */
export async function assertWellFormedPackage(bytes: Uint8Array): Promise<void> {
  const { XMLValidator } = await import("fast-xml-parser");
  const zip = await JSZip.loadAsync(bytes);
  for (const name of Object.keys(zip.files)) {
    if (!/\.(xml|rels)$/i.test(name) || zip.files[name].dir) continue;
    const xml = (await zip.file(name)!.async("string")) as string;
    const v = XMLValidator.validate(xml);
    if (v !== true) throw new Error(`DOCX_INVALID_OUTPUT: ${name}: ${v.err.msg} (dòng ${v.err.line})`);
  }
}
