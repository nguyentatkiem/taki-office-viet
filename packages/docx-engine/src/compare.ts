import { diffArrays, diffWordsWithSpace } from "diff";
import { parse, NodeType, type HTMLElement } from "node-html-parser";
import { exportDocx, type ExportOptions } from "./html-to-docx";
import { importDocx } from "./import";

/**
 * So sánh hai tài liệu (DOC-07 · Compare): kết quả là tài liệu MỚI có đánh dấu chèn/xóa;
 * hai tệp nguồn không bị thay đổi. So theo đoạn, đoạn bị sửa thì so tiếp theo từ.
 */
export interface CompareResult {
  html: string;
  stats: { inserted: number; deleted: number; modified: number; unchanged: number };
}

interface Block {
  html: string;
  tag: string;
  attrs: string;
  text: string;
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
      if (t) out.push({ html: `<p>${esc(t)}</p>`, tag: "p", attrs: "", text: t });
      continue;
    }
    if (n.nodeType !== NodeType.ELEMENT_NODE) continue;
    const el = n as HTMLElement;
    const tag = el.rawTagName.toLowerCase();
    const attrs = el.rawAttrs ? ` ${el.rawAttrs}` : "";
    out.push({ html: el.outerHTML, tag, attrs, text: el.text.replace(/\s+/g, " ").trim() });
  }
  return out;
}

/** Bọc mọi đoạn chữ trong một khối HTML bằng thẻ chèn/xóa (giữ định dạng của khối). */
function markAll(html: string, kind: "ins" | "del", author: string, date: string): string {
  const open = `<${kind} data-author="${attr(author)}" data-date="${attr(date)}">`;
  return html.replace(/>([^<]+)</g, (m, t: string) => (t.trim() ? `>${open}${t}</${kind}><` : m));
}

const TEXT_TAGS = new Set(["p", "h1", "h2", "h3", "h4", "h5", "h6"]);

export function compareHtml(oldHtml: string, newHtml: string, opts: { author?: string; date?: string } = {}): CompareResult {
  const author = opts.author ?? "So sánh";
  const date = opts.date ?? new Date().toISOString();
  const a = blocksOf(oldHtml);
  const b = blocksOf(newHtml);
  const parts = diffArrays(a, b, { comparator: (x, y) => x.text === y.text && x.tag === y.tag });
  const stats = { inserted: 0, deleted: 0, modified: 0, unchanged: 0 };
  let out = "";
  for (let i = 0; i < parts.length; i++) {
    const p = parts[i];
    const next = parts[i + 1];
    if (!p.added && !p.removed) {
      stats.unchanged += p.value.length;
      // Đoạn giống nhau: lấy bản mới (giữ định dạng mới).
      const startB = b.indexOf(p.value[0]);
      out += p.value.map((blk, k) => (startB >= 0 ? b[startB + k] : blk).html).join("");
      continue;
    }
    if (p.removed && next?.added) {
      // Ghép cặp khối bị sửa theo thứ tự; dư ra thì coi là xóa/chèn.
      const n = Math.min(p.value.length, next.value.length);
      for (let k = 0; k < n; k++) {
        const ob = p.value[k];
        const nb = next.value[k];
        if (TEXT_TAGS.has(nb.tag) && TEXT_TAGS.has(ob.tag)) {
          stats.modified++;
          const words = diffWordsWithSpace(ob.text, nb.text);
          const inner = words
            .map((w) =>
              w.added
                ? `<ins data-author="${attr(author)}" data-date="${attr(date)}">${esc(w.value)}</ins>`
                : w.removed
                  ? `<del data-author="${attr(author)}" data-date="${attr(date)}">${esc(w.value)}</del>`
                  : esc(w.value),
            )
            .join("");
          out += `<${nb.tag}${nb.attrs}>${inner}</${nb.tag}>`;
        } else {
          stats.deleted++;
          stats.inserted++;
          out += markAll(ob.html, "del", author, date) + markAll(nb.html, "ins", author, date);
        }
      }
      for (const ob of p.value.slice(n)) {
        stats.deleted++;
        out += markAll(ob.html, "del", author, date);
      }
      for (const nb of next.value.slice(n)) {
        stats.inserted++;
        out += markAll(nb.html, "ins", author, date);
      }
      i++;
      continue;
    }
    if (p.removed) {
      stats.deleted += p.value.length;
      out += p.value.map((blk) => markAll(blk.html, "del", author, date)).join("");
    } else {
      stats.inserted += p.value.length;
      out += p.value.map((blk) => markAll(blk.html, "ins", author, date)).join("");
    }
  }
  return { html: out || "<p></p>", stats };
}

/** So sánh hai DOCX → DOCX mới có tracked changes. */
export async function compareDocx(oldBytes: Uint8Array, newBytes: Uint8Array, opts: ExportOptions & { author?: string } = {}): Promise<CompareResult & { docx: Uint8Array }> {
  const [a, b] = await Promise.all([importDocx(oldBytes), importDocx(newBytes)]);
  const r = compareHtml(a.html, b.html, { author: opts.author });
  const docx = await exportDocx(r.html, { ...opts, pageSize: opts.pageSize ?? b.page?.pageSize, landscape: opts.landscape ?? b.page?.landscape, margins: opts.margins ?? b.page?.margins });
  return { ...r, docx };
}
