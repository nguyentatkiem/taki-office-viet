import MarkdownIt from "markdown-it";
// @ts-expect-error — gói không có type
import taskLists from "markdown-it-task-lists";
import { removeDiacritics } from "@taki/vn-tools";
import { sanitizeHtml } from "./sanitize";
import { mathPlugin } from "./math";

export interface OutlineItem {
  level: number;
  text: string;
  /** Dòng trong nguồn (0-based). */
  line: number;
  id: string;
}

/** Slug ổn định, tiếng Việt → ASCII: "Báo cáo tuần" → "bao-cao-tuan". */
export function slugify(text: string): string {
  return (
    removeDiacritics(text)
      .toLowerCase()
      .replace(/[^a-z0-9\s-]/g, "")
      .trim()
      .replace(/[\s-]+/g, "-") || "muc"
  );
}

/** Cấp id duy nhất theo thứ tự: "bao-cao", "bao-cao-1"… và không trùng cả với tiêu đề có sẵn hậu tố. */
export function idAllocator() {
  const used = new Set<string>();
  return (text: string) => {
    const base = slugify(text);
    let id = base;
    for (let n = 1; used.has(id); n++) id = `${base}-${n}`;
    used.add(id);
    return id;
  };
}

function makeMd(allowRawHtml: boolean) {
  const md = new MarkdownIt({ html: allowRawHtml, linkify: true, typographer: false });
  md.use(taskLists, { enabled: false, label: true });
  md.use(mathPlugin);
  // Gắn id và data-line cho heading/khối (sync scroll + outline).
  md.core.ruler.push("taki_ids", (state) => {
    const nextId = idAllocator();
    const toks = state.tokens;
    for (let i = 0; i < toks.length; i++) {
      const t = toks[i];
      if (t.map && t.nesting === 1) t.attrSet("data-line", String(t.map[0]));
      if (t.type === "heading_open") {
        const inline = toks[i + 1];
        t.attrSet("id", nextId(inline?.content ?? ""));
      }
    }
  });
  return md;
}

const mdSafe = makeMd(false);
const mdRaw = makeMd(true);

/**
 * GFM (bảng, task list, fenced code). Raw HTML mặc định tắt; khi bật vẫn được sanitize.
 * `docxMath`: HTML làm đầu vào cho exportDocx — công thức thành phương trình Word, Mermaid giữ mã nguồn.
 */
export function renderMarkdown(src: string, opts: { allowRawHtml?: boolean; plainMath?: boolean; docxMath?: boolean } = {}): string {
  const html = (opts.allowRawHtml ? mdRaw : mdSafe).render(src, { plainMath: !!opts.plainMath || !!opts.docxMath, docxMath: !!opts.docxMath });
  return opts.allowRawHtml ? sanitizeHtml(html) : html;
}

export function markdownOutline(src: string): OutlineItem[] {
  const toks = mdSafe.parse(src, {});
  const nextId = idAllocator();
  const out: OutlineItem[] = [];
  for (let i = 0; i < toks.length; i++) {
    const t = toks[i];
    if (t.type !== "heading_open") continue;
    const text = toks[i + 1]?.children?.map((c) => (c.type === "text" || c.type === "code_inline" ? c.content : "")).join("") ?? toks[i + 1]?.content ?? "";
    out.push({ level: Number(t.tag.slice(1)), text, line: t.map?.[0] ?? 0, id: nextId(toks[i + 1]?.content ?? "") });
  }
  return out;
}

/** Đếm từ (khoảng trắng Unicode; bỏ cú pháp markdown cơ bản). */
export function wordCount(text: string): number {
  const cleaned = text.replace(/```[\s\S]*?```/g, " ").replace(/[#>*_`~\-|[\]()!]/g, " ");
  const m = cleaned.normalize("NFC").match(/[\p{L}\p{N}]+(?:['’.,][\p{L}\p{N}]+)*/gu);
  return m ? m.length : 0;
}
