/**
 * Gom các mục văn bản (từ pdf.js getTextContent hoặc OCR) thành dòng và đoạn để chuyển PDF → DOCX/Markdown.
 * Bố cục chỉ gần đúng: không dựng lại cột, bảng phức tạp hay vị trí tuyệt đối.
 */
export interface TextItem {
  str: string;
  /** Góc dưới-trái theo tọa độ PDF (đơn vị điểm). */
  x: number;
  y: number;
  width: number;
  /** Cỡ chữ ước lượng (chiều cao). */
  height: number;
  bold?: boolean;
}

export interface Line {
  y: number;
  x: number;
  height: number;
  text: string;
  bold: boolean;
}

export interface Paragraph {
  text: string;
  /** Đề mục ước lượng theo cỡ chữ so với thân bài: 0 = đoạn thường, 1–3 = đề mục. */
  level: 0 | 1 | 2 | 3;
  /** Dòng bắt đầu bằng dấu đầu dòng (•, -, –, *, số thứ tự). */
  bullet: boolean;
}

function median(nums: number[]): number {
  if (!nums.length) return 0;
  const s = [...nums].sort((a, b) => a - b);
  return s[Math.floor(s.length / 2)];
}

/** Ghép các mục cùng đường cơ sở thành dòng, chèn khoảng trắng theo khoảng cách ngang. */
export function groupLines(items: TextItem[]): Line[] {
  const its = items.filter((i) => i.str && i.str.trim() !== "").map((i) => ({ ...i, str: i.str.normalize("NFC") }));
  its.sort((a, b) => b.y - a.y || a.x - b.x);
  const lines: { items: TextItem[]; y: number; h: number }[] = [];
  for (const it of its) {
    const h = Math.max(1, it.height);
    const line = lines.find((l) => Math.abs(l.y - it.y) <= Math.min(l.h, h) * 0.5);
    if (line) line.items.push(it);
    else lines.push({ items: [it], y: it.y, h });
  }
  return lines
    .map((l) => {
      l.items.sort((a, b) => a.x - b.x);
      let text = "";
      let prevEnd = -Infinity;
      for (const it of l.items) {
        const gap = it.x - prevEnd;
        if (text && gap > Math.max(1, it.height * 0.15) && !/\s$/.test(text) && !/^\s/.test(it.str)) text += " ";
        text += it.str;
        prevEnd = it.x + it.width;
      }
      const boldChars = l.items.filter((i) => i.bold).reduce((a, i) => a + i.str.length, 0);
      return { y: l.y, x: l.items[0].x, height: median(l.items.map((i) => i.height)), text: text.replace(/\s+/g, " ").trim(), bold: boldChars > text.length / 2 };
    })
    .sort((a, b) => b.y - a.y);
}

const BULLET = /^([•●▪◦‣\-–*]|\d{1,3}[.)]|[a-zđ][.)])\s+/i;
/** Dấu đầu dòng dạng ký hiệu (bỏ đi khi xuất danh sách); số/chữ thứ tự được GIỮ nguyên trong văn bản. */
const SYMBOL_BULLET = /^[•●▪◦‣\-–*]\s+/;

/** Nối dòng kết thúc bằng gạch nối: chỉ nối thành một từ khi phần trước ≥ 3 chữ cái và phần sau > 2 chữ cái thường; ngược lại giữ gạch nối (vd. "e-mail"). */
function joinHyphen(text: string, next: string): string | null {
  if (!/-$/.test(text) || !/^[a-zà-ỹđ]/.test(next)) return null;
  const before = /([A-Za-zÀ-ỹĐđ]+)-$/.exec(text)?.[1] ?? "";
  const after = /^([a-zà-ỹđ]+)/.exec(next)?.[1] ?? "";
  if (before.length >= 3 && after.length > 2) return text.slice(0, -1) + next;
  return text + next; // giữ gạch nối, không chèn khoảng trắng
}

/** Gom dòng thành đoạn: dòng cách xa (> 1,6× chiều cao), đổi cỡ chữ, hoặc dòng đầu dòng → đoạn mới. */
export function groupParagraphs(lines: Line[]): Paragraph[] {
  if (!lines.length) return [];
  const body = median(lines.map((l) => l.height)) || 10;
  const out: Paragraph[] = [];
  let cur: { lines: Line[] } | null = null;
  const levelOf = (l: Line): Paragraph["level"] => {
    const r = l.height / body;
    if (r >= 1.6) return 1;
    if (r >= 1.3) return 2;
    if (r >= 1.12 || (l.bold && l.text.length < 90 && !/[.,;:]$/.test(l.text))) return 3;
    return 0;
  };
  const flush = () => {
    if (!cur) return;
    const first = cur.lines[0];
    let text = "";
    for (const l of cur.lines) {
      if (!text) text = l.text;
      else text = joinHyphen(text, l.text) ?? text + " " + l.text;
    }
    const lvl = levelOf(first);
    out.push({ text: text.trim(), level: cur.lines.length > 2 && lvl === 3 ? 0 : lvl, bullet: BULLET.test(first.text) });
    cur = null;
  };
  let prev: Line | null = null;
  for (const l of lines) {
    const newPara =
      !cur ||
      !prev ||
      prev.y - l.y > Math.max(prev.height, l.height) * 1.6 ||
      Math.abs(l.height - prev.height) > Math.max(1, body * 0.15) ||
      BULLET.test(l.text) ||
      levelOf(prev) !== 0;
    if (newPara) {
      flush();
      cur = { lines: [l] };
    } else cur!.lines.push(l);
    prev = l;
  }
  flush();
  return out;
}

/** Thoát ký tự Markdown để văn bản trích từ PDF hiển thị đúng nguyên văn. */
function mdEsc(s: string): string {
  return s
    .replace(/[\\`*_[\]<>|~]/g, (c) => "\\" + c)
    .replace(/^(#{1,6}|>|[-+=])(\s|$)/, "\\$1$2")
    .replace(/^(\d{1,9})([.)])(\s|$)/, "$1\\$2$3");
}

function esc(s: string): string {
  return s.replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[c]!);
}

/** HTML đơn giản (h1–h3, p, ul/li) cho exportDocx; mỗi trang ngăn bằng ngắt trang. */
export function paragraphsToHtml(pages: Paragraph[][], opts: { pageBreaks?: boolean } = {}): string {
  const parts: string[] = [];
  pages.forEach((paras, pi) => {
    if (pi > 0 && opts.pageBreaks) parts.push('<p style="page-break-before:always"></p>');
    let inList = false;
    for (const p of paras) {
      if (p.bullet && SYMBOL_BULLET.test(p.text)) {
        if (!inList) parts.push("<ul>");
        inList = true;
        parts.push(`<li>${esc(p.text.replace(SYMBOL_BULLET, ""))}</li>`);
        continue;
      }
      if (inList) parts.push("</ul>");
      inList = false;
      parts.push(p.level ? `<h${p.level}>${esc(p.text)}</h${p.level}>` : `<p>${esc(p.text)}</p>`);
    }
    if (inList) parts.push("</ul>");
  });
  return parts.join("\n");
}

export function paragraphsToMarkdown(pages: Paragraph[][]): string {
  return pages
    .map((paras) =>
      paras
        .map((p) => (p.bullet && SYMBOL_BULLET.test(p.text) ? `- ${mdEsc(p.text.replace(SYMBOL_BULLET, ""))}` : p.level ? `${"#".repeat(p.level)} ${mdEsc(p.text)}` : mdEsc(p.text)))
        .join("\n\n"),
    )
    .join("\n\n---\n\n");
}

/** Văn bản thuần → đoạn (cho OCR: đoạn cách nhau bởi dòng trống). */
export function plainTextToParagraphs(text: string): Paragraph[] {
  return text
    .normalize("NFC")
    .split(/\n\s*\n/)
    .map((b) => b.replace(/\s*\n\s*/g, " ").trim())
    .filter(Boolean)
    .map((t) => ({ text: t, level: 0 as const, bullet: BULLET.test(t) }));
}
