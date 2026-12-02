import { diffArrays } from "diff";
import { parse, NodeType, type HTMLElement } from "node-html-parser";
import { exportDocx, type ExportOptions } from "./html-to-docx";
import { importDocx } from "./import";

/**
 * So sánh hai tài liệu (DOC-07 · Compare): kết quả là tài liệu MỚI có đánh dấu chèn/xóa;
 * hai tệp nguồn không bị thay đổi. So theo khối; khối bị sửa thì so tiếp ở mức nội dòng (giữ đậm/nghiêng/
 * liên kết/ảnh của phần không đổi), đi sâu vào bảng (từng ô) và danh sách (từng mục).
 */
export interface CompareResult {
  html: string;
  stats: { inserted: number; deleted: number; modified: number; unchanged: number };
}

interface Block {
  html: string;
  tag: string;
  text: string;
  /** Chữ ký ảnh/trường trong khối (để khối chỉ khác ảnh không bị coi là giống). */
  sig: string;
  el?: HTMLElement;
}

function esc(s: string): string {
  return s.replace(/[&<>]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" })[c]!);
}

function attr(s: string): string {
  return s.replace(/[&"<>]/g, (c) => ({ "&": "&amp;", '"': "&quot;", "<": "&lt;", ">": "&gt;" })[c]!);
}

function blocksOf(html: string): Block[] {
  const root = parse(html, { comment: false });
  const out: Block[] = [];
  for (const n of root.childNodes) {
    if (n.nodeType === NodeType.TEXT_NODE) {
      const t = n.text.trim();
      if (t) out.push({ html: `<p>${esc(t)}</p>`, tag: "p", text: t, sig: "", el: parse(`<p>${esc(t)}</p>`).firstChild as HTMLElement });
      continue;
    }
    if (n.nodeType !== NodeType.ELEMENT_NODE) continue;
    const el = n as HTMLElement;
    const tag = el.rawTagName.toLowerCase();
    const sig = el
      .querySelectorAll("img,span[data-merge]")
      .map((x) => (x.rawTagName.toLowerCase() === "img" ? `i${(x.getAttribute("src") ?? "").length}:${(x.getAttribute("src") ?? "").slice(-64)}` : `m${x.getAttribute("data-merge")}`))
      .join("|");
    out.push({ html: el.outerHTML, tag, text: el.text.replace(/\s+/g, " ").trim(), sig, el });
  }
  return out;
}

/** Bọc mọi đoạn chữ (và ảnh/trường) trong một khối HTML bằng thẻ chèn/xóa (giữ định dạng của khối). */
function markAll(html: string, kind: "ins" | "del", author: string, date: string): string {
  const open = `<${kind} data-author="${attr(author)}" data-date="${attr(date)}">`;
  return html
    .replace(/>([^<]+)</g, (m, t: string) => (t.trim() ? `>${open}${t}</${kind}><` : m))
    .replace(/<(img|span)\b([^>]*?)(\/?)>/gi, (m, tag: string, rest: string, slash: string) =>
      tag.toLowerCase() === "img" || /\bdata-merge=/.test(rest) ? `<${tag}${rest} data-tracked-${kind}="${attr(author)}" data-tracked-date="${attr(date)}"${slash}>` : m,
    );
}

const TEXT_TAGS = new Set(["p", "h1", "h2", "h3", "h4", "h5", "h6"]);
/** Khối chứa khối con, so khớp theo dãy con (thêm/bớt mục được). */
const SEQ_CONTAINERS = new Set(["ul", "ol", "blockquote", "li", "td", "th"]);
/** Khối cấu trúc bảng: chỉ đi sâu khi số con bằng nhau (cùng hình dạng). */
const GRID_CONTAINERS = new Set(["table", "thead", "tbody", "tfoot", "tr"]);
const BLOCKISH = new Set([...TEXT_TAGS, ...SEQ_CONTAINERS, ...GRID_CONTAINERS, "div", "pre", "hr", "figure"]);

/* ---------------- So sánh nội dòng (giữ định dạng) ---------------- */

interface Wrap {
  open: string;
  name: string;
}
interface Tok {
  key: string;
  html: string;
  chain: Wrap[];
  atom: boolean;
}

/** Tách nội dung nội dòng thành dãy token (từ / khoảng trắng / ảnh / trường) kèm chuỗi thẻ bao. */
function inlineTokens(el: HTMLElement): Tok[] {
  const out: Tok[] = [];
  const walk = (node: HTMLElement, chain: Wrap[]) => {
    for (const n of node.childNodes) {
      if (n.nodeType === NodeType.TEXT_NODE) {
        // Từ / khoảng trắng / từng dấu câu (để "đồng." và "đồng" khớp phần "đồng"); thoát lại khi ghi.
        for (const m of n.text.matchAll(/\s+|[\p{L}\p{M}\p{N}_]+|[^\s\p{L}\p{M}\p{N}_]/gu)) out.push({ key: m[0].replace(/\s+/g, " "), html: esc(m[0]), chain, atom: false });
        continue;
      }
      if (n.nodeType !== NodeType.ELEMENT_NODE) continue;
      const c = n as HTMLElement;
      const tag = c.rawTagName.toLowerCase();
      if (tag === "img" || tag === "br" || (tag === "span" && c.getAttribute("data-merge") !== undefined)) {
        const html = c.outerHTML;
        out.push({ key: `\u0000${tag}:${tag === "img" ? (c.getAttribute("src") ?? "").slice(0, 2000) : tag === "span" ? c.getAttribute("data-merge") : ""}`, html, chain, atom: true });
        continue;
      }
      if (tag === "ins" || tag === "del") {
        walk(c, chain); // dấu thay đổi cũ trong nguồn: không giữ lại lớp bọc
        continue;
      }
      walk(c, [...chain, { open: `<${c.rawTagName}${c.rawAttrs ? ` ${c.rawAttrs}` : ""}>`, name: c.rawTagName }]);
    }
  };
  walk(el, []);
  return out;
}

type Kind = "eq" | "ins" | "del";

function serializeInline(items: { tok: Tok; kind: Kind }[], author: string, date: string): string {
  let out = "";
  let i = 0;
  const sameChain = (a: Wrap[], b: Wrap[]) => a.length === b.length && a.every((w, k) => w.open === b[k].open);
  while (i < items.length) {
    const { tok, kind } = items[i];
    let j = i + 1;
    while (j < items.length && items[j].kind === kind && sameChain(items[j].tok.chain, tok.chain)) j++;
    let body = "";
    for (let k = i; k < j; k++) {
      const t = items[k].tok;
      if (t.atom && kind !== "eq" && /^<(img|span)/i.test(t.html)) {
        // Ảnh/trường bị thêm/xóa: gắn thuộc tính theo dõi (Word: w:ins/w:del quanh run chứa ảnh).
        body += t.html.replace(/^<(img|span)\b/i, (m) => `${m} data-tracked-${kind}="${attr(author)}" data-tracked-date="${attr(date)}"`);
      } else body += t.html;
    }
    if (kind !== "eq") {
      const hasText = items.slice(i, j).some((x) => !x.tok.atom);
      if (hasText) body = `<${kind} data-author="${attr(author)}" data-date="${attr(date)}">${body}</${kind}>`;
    }
    out += tok.chain.map((w) => w.open).join("") + body + [...tok.chain].reverse().map((w) => `</${w.name}>`).join("");
    i = j;
  }
  return out;
}

function compareInline(ob: HTMLElement, nb: HTMLElement, author: string, date: string): { html: string; changed: boolean } {
  const a = inlineTokens(ob);
  const b = inlineTokens(nb);
  const parts = diffArrays(a, b, { comparator: (x, y) => x.key === y.key });
  const items: { tok: Tok; kind: Kind }[] = [];
  let changed = false;
  let bi = 0;
  for (const p of parts) {
    if (p.removed) {
      changed = true;
      for (const t of p.value) items.push({ tok: t, kind: "del" });
    } else if (p.added) {
      changed = true;
      for (const t of p.value) items.push({ tok: t, kind: "ins" });
      bi += p.value.length;
    } else {
      // Phần giống nhau: lấy token của bản mới (định dạng mới).
      for (let k = 0; k < p.value.length; k++) items.push({ tok: b[bi + k], kind: "eq" });
      bi += p.value.length;
    }
  }
  return { html: serializeInline(items, author, date), changed };
}

/* ---------------- So sánh khối (đệ quy vào bảng, danh sách) ---------------- */

function elementBlocks(el: HTMLElement): Block[] {
  return blocksOf(el.innerHTML);
}

function hasBlockChildren(el: HTMLElement): boolean {
  return el.childNodes.some((n) => n.nodeType === NodeType.ELEMENT_NODE && BLOCKISH.has((n as HTMLElement).rawTagName.toLowerCase()));
}

type Stats = CompareResult["stats"];

function compareBlocks(a: Block[], b: Block[], author: string, date: string, stats: Stats): string {
  const parts = diffArrays(a, b, { comparator: (x, y) => x.text === y.text && x.tag === y.tag && x.sig === y.sig });
  let out = "";
  let bi = 0;
  for (let i = 0; i < parts.length; i++) {
    const p = parts[i];
    const next = parts[i + 1];
    if (!p.added && !p.removed) {
      stats.unchanged += p.value.length;
      out += b.slice(bi, bi + p.value.length).map((blk) => blk.html).join("");
      bi += p.value.length;
      continue;
    }
    if (p.removed && next?.added) {
      const n = Math.min(p.value.length, next.value.length);
      for (let k = 0; k < n; k++) out += comparePair(p.value[k], next.value[k], author, date, stats);
      for (const ob of p.value.slice(n)) {
        stats.deleted++;
        out += markAll(ob.html, "del", author, date);
      }
      for (const nb of next.value.slice(n)) {
        stats.inserted++;
        out += markAll(nb.html, "ins", author, date);
      }
      bi += next.value.length;
      i++;
      continue;
    }
    if (p.removed) {
      stats.deleted += p.value.length;
      out += p.value.map((blk) => markAll(blk.html, "del", author, date)).join("");
    } else {
      stats.inserted += p.value.length;
      out += p.value.map((blk) => markAll(blk.html, "ins", author, date)).join("");
      bi += p.value.length;
    }
  }
  return out;
}

function open(el: HTMLElement): string {
  return `<${el.rawTagName}${el.rawAttrs ? ` ${el.rawAttrs}` : ""}>`;
}

function comparePair(ob: Block, nb: Block, author: string, date: string, stats: Stats): string {
  const oe = ob.el;
  const ne = nb.el;
  if (oe && ne && ob.tag === nb.tag) {
    const inlineOnly = !hasBlockChildren(oe) && !hasBlockChildren(ne);
    if (TEXT_TAGS.has(nb.tag) || ((nb.tag === "li" || nb.tag === "td" || nb.tag === "th") && inlineOnly)) {
      const r = compareInline(oe, ne, author, date);
      if (r.changed) stats.modified++;
      else stats.unchanged++;
      return `${open(ne)}${r.html}</${ne.rawTagName}>`;
    }
    if (SEQ_CONTAINERS.has(nb.tag)) return `${open(ne)}${compareBlocks(elementBlocks(oe), elementBlocks(ne), author, date, stats)}</${ne.rawTagName}>`;
    if (GRID_CONTAINERS.has(nb.tag)) {
      const oc = elementBlocks(oe);
      const nc = elementBlocks(ne);
      if (oc.length === nc.length && oc.every((x, k) => x.tag === nc[k].tag)) {
        return `${open(ne)}${oc.map((x, k) => (x.text === nc[k].text && x.sig === nc[k].sig ? (stats.unchanged++, nc[k].html) : comparePair(x, nc[k], author, date, stats))).join("")}</${ne.rawTagName}>`;
      }
    }
  } else if (oe && ne && TEXT_TAGS.has(ob.tag) && TEXT_TAGS.has(nb.tag)) {
    // Đổi kiểu đoạn (p ↔ h1…): vẫn so nội dòng, lấy thẻ mới.
    const r = compareInline(oe, ne, author, date);
    stats.modified++;
    return `${open(ne)}${r.html}</${ne.rawTagName}>`;
  }
  stats.deleted++;
  stats.inserted++;
  return markAll(ob.html, "del", author, date) + markAll(nb.html, "ins", author, date);
}

export function compareHtml(oldHtml: string, newHtml: string, opts: { author?: string; date?: string } = {}): CompareResult {
  const author = opts.author ?? "So sánh";
  const date = opts.date ?? new Date().toISOString();
  const stats: Stats = { inserted: 0, deleted: 0, modified: 0, unchanged: 0 };
  const out = compareBlocks(blocksOf(oldHtml), blocksOf(newHtml), author, date, stats);
  return { html: out || "<p></p>", stats };
}

/** So sánh hai DOCX → DOCX mới có tracked changes. */
export async function compareDocx(oldBytes: Uint8Array, newBytes: Uint8Array, opts: ExportOptions & { author?: string } = {}): Promise<CompareResult & { docx: Uint8Array }> {
  const [a, b] = await Promise.all([importDocx(oldBytes), importDocx(newBytes)]);
  const r = compareHtml(a.html, b.html, { author: opts.author });
  const docx = await exportDocx(r.html, { ...opts, pageSize: opts.pageSize ?? b.page?.pageSize, landscape: opts.landscape ?? b.page?.landscape, margins: opts.margins ?? b.page?.margins });
  return { ...r, docx };
}
