/**
 * PDF Word theo từng section (DOC-05): mỗi section dựng riêng với khổ/hướng trang của nó, rồi đầu trang/chân trang
 * từng trang (trang đầu, chẵn, mặc định; đánh số lại; định dạng số) được dựng thành lớp phủ và ghép bằng pdf-lib.
 * Phần lập kế hoạch trang là hàm thuần để kiểm thử độc lập với Chromium.
 */
import { concatTransformationMatrix, drawObject, PDFArray, PDFDict, PDFDocument, PDFName, PDFString, PDFHexString, popGraphicsState, pushGraphicsState, type PDFEmbeddedPage, type PDFPage } from "pdf-lib";
import { formatPageNumber, type PageNumberFormat } from "../../../../packages/docx-engine/src/pagenum";

export type HFVariant = "default" | "first" | "even";

export interface PdfSection {
  /** HTML tự chứa của nội dung section (có @page khổ + lề của section). */
  html: string;
  widthPt: number;
  heightPt: number;
  marginLeftPt: number;
  marginRightPt: number;
  /** Khoảng cách đầu trang tới mép trên / chân trang tới mép dưới. */
  headerPt: number;
  footerPt: number;
  titlePg: boolean;
  numStart?: number;
  numFmt?: PageNumberFormat;
  start?: "nextPage" | "evenPage" | "oddPage";
  header: Partial<Record<HFVariant, string>>;
  footer: Partial<Record<HFVariant, string>>;
  marginTopPt?: number;
  marginBottomPt?: number;
  /** Chú thích cuối trang: tham chiếu trong `html` là liên kết FOOTNOTE_LINK + id. */
  footnotes?: PageNote[];
  footnoteRestartPage?: boolean;
  footnoteFmt?: string;
}

export interface PageNote {
  id: string;
  label: string;
  paras: string[];
  /** HTML đầy đủ (định dạng, bảng, ảnh); nhãn là `sup.tk-fnlabel`. */
  html?: string;
  /** Dấu tùy chỉnh (không đánh số lại theo trang). */
  custom?: boolean;
  /** Phần nối tiếp của chú thích dài từ trang trước (không in nhãn; đường phân cách dài hết khổ). */
  cont?: boolean;
  /** Chiều cao ước tính (pt) của phần chú thích đã tách. */
  heightPt?: number;
  /** Chiều cao đo được (pt) của từng khối cấp trên trong `html` (theo `noteBlocks`) — dùng để tách chú thích dài. */
  blockPt?: number[];
}

const TAG_ATTRS = `(?:[^>"']|"[^"]*"|'[^']*')*`;

/**
 * Các khối cấp trên (div/p/table…) có nội dung của HTML chú thích, giữ nguyên định dạng. null nếu không tách được
 * (không có html, hoặc chữ nằm ngoài khối).
 */
export function noteBlocks(n: PageNote): string[] | null {
  if (n.html === undefined) return null;
  const re = new RegExp(`<(\\/?)([a-zA-Z][\\w:-]*)${TAG_ATTRS}>|[^<]+`, "g");
  const out: string[] = [];
  let depth = 0;
  let start = 0;
  for (let m = re.exec(n.html); m; m = re.exec(n.html)) {
    if (!m[2]) {
      if (depth === 0 && m[0].trim()) return null;
      continue;
    }
    if (m[0].endsWith("/>") || VOID_TAGS.test(m[2])) {
      if (depth === 0) out.push(m[0]);
      continue;
    }
    if (!m[1]) {
      if (depth++ === 0) start = m.index;
    } else if (--depth === 0) out.push(n.html.slice(start, m.index + m[0].length));
    else if (depth < 0) return null;
  }
  if (depth !== 0) return null;
  const kept = out.filter((b) => /<(img|table|svg)\b/i.test(b) || b.replace(/<[^>]*>/g, "").replace(/&nbsp;/g, " ").trim());
  return kept.length ? kept : null;
}

/* ------------------------- liên kết đánh dấu ------------------------- */

/** Tiền tố mọi liên kết đánh dấu tạm (tham chiếu chú thích, đầu/cuối khối, đo chiều cao) — bị gỡ khỏi bản cuối. */
const MARK = "https://taki.invalid/";
/** Khớp FOOTNOTE_LINK của engine. */
export const FOOTNOTE_LINK = `${MARK}fn/`;
const FN_PT = 9;
const FN_LH = FN_PT * 1.25;
/** Đường kẻ phân cách + khoảng trống phía trên khối chú thích. */
const FN_SEP = 10;
/** Kiểu chữ khối chú thích (lớp phủ và bản đo dùng chung để chiều cao đo khớp bản in). */
const FN_FONT = `font-family:'Times New Roman','Liberation Serif','DejaVu Serif',serif;font-size:${FN_PT}pt;line-height:1.25;color:#000`;
const FN_ITEM_CSS = `.fnn{margin:0 0 2pt}.fnn sup{font-size:70%;vertical-align:super;line-height:0}.fnn table{border-collapse:collapse}.fnn img{max-width:100%}`;

/** Chiều cao ước tính (pt) của một chú thích ở cỡ 9 pt (khi không đo được trong Chromium). */
export function noteHeightPt(n: PageNote, widthPt: number): number {
  const cpl = Math.max(10, Math.floor(widthPt / (FN_PT * 0.52)));
  const paras = n.paras.length ? n.paras : [""];
  let lines = 0;
  paras.forEach((t, i) => {
    const len = (i === 0 ? n.label.length + 2 : 0) + t.length;
    lines += Math.max(1, Math.ceil(len / cpl));
  });
  return lines * FN_LH + 2;
}

function uriOf(a: PDFDict): string | null {
  const act = a.lookup(PDFName.of("A"));
  if (!(act instanceof PDFDict)) return null;
  const u = act.lookup(PDFName.of("URI"));
  if (u instanceof PDFString || u instanceof PDFHexString) return u.decodeText();
  return null;
}

export interface Mark {
  page: number;
  /** Mép dưới / mép trên (pt, gốc ở đáy trang như PDF). */
  y1: number;
  y2: number;
}

/** Mọi liên kết đánh dấu (khóa sau MARK) → trang + vị trí (lần xuất hiện đầu). */
export function readMarks(doc: PDFDocument): Map<string, Mark> {
  const out = new Map<string, Mark>();
  doc.getPages().forEach((page, i) => {
    const annots = page.node.lookup(PDFName.of("Annots"));
    if (!(annots instanceof PDFArray)) return;
    for (let k = 0; k < annots.size(); k++) {
      const a = annots.lookup(k);
      if (!(a instanceof PDFDict)) continue;
      const u = uriOf(a);
      if (!u?.startsWith(MARK)) continue;
      const key = u.slice(MARK.length);
      if (out.has(key)) continue;
      const r = a.lookup(PDFName.of("Rect"));
      const nums = r instanceof PDFArray ? r.asArray().map((x) => Number((x as { asNumber?: () => number }).asNumber?.() ?? 0)) : [0, 0, 0, 0];
      out.set(key, { page: i, y1: Math.min(nums[1], nums[3]), y2: Math.max(nums[1], nums[3]) });
    }
  });
  return out;
}

/** Trang (chỉ số) của từng tham chiếu chú thích theo liên kết đánh dấu trong bản dựng. */
export function footnotePages(doc: PDFDocument): Map<string, number> {
  const out = new Map<string, number>();
  for (const [k, m] of readMarks(doc)) if (k.startsWith("fn/")) out.set(k.slice(3), m.page);
  return out;
}

/** Gỡ mọi liên kết đánh dấu khỏi mọi trang (bản cuối không có liên kết tới taki.invalid); giữ liên kết thường. */
export function stripFootnoteLinks(doc: PDFDocument): void {
  for (const page of doc.getPages()) {
    const annots = page.node.lookup(PDFName.of("Annots"));
    if (!(annots instanceof PDFArray)) continue;
    const keep = PDFArray.withContext(doc.context);
    for (let k = 0; k < annots.size(); k++) {
      const raw = annots.get(k);
      const a = annots.lookup(k);
      if (a instanceof PDFDict && uriOf(a)?.startsWith(MARK)) continue;
      keep.push(raw);
    }
    if (keep.size()) page.node.set(PDFName.of("Annots"), keep);
    else page.node.delete(PDFName.of("Annots"));
  }
}

/* ------------------------- đo chiều cao trong Chromium ------------------------- */

interface Probe {
  key: string;
  widthPt: number;
  html: string;
  /** Lớp CSS bao ngoài (kiểu chữ). */
  cls: string;
}

const MEASURE_PAGE = 14400;

/**
 * Đo chiều cao thật (pt) của các khối HTML (đầu/chân trang, chú thích) ở đúng bề rộng: một lần dựng, mỗi khối có liên
 * kết đánh dấu ở đầu và cuối. Khối không đo được → không có trong kết quả (bên gọi dùng ước lượng).
 */
async function measure(probes: Probe[], render: RenderFn, css: string): Promise<Map<string, number>> {
  const out = new Map<string, number>();
  if (!probes.length) return out;
  const W = Math.min(2000, Math.max(...probes.map((p) => p.widthPt)) + 4);
  const body = probes
    .map((p, i) => `<div class="pb ${p.cls}" style="width:${p.widthPt.toFixed(2)}pt"><a class="tkb" href="${MARK}m/${i}/s"></a>${p.html}<a class="tkb tke" href="${MARK}m/${i}/e"></a></div>`)
    .join("");
  const html = `<!doctype html><html lang="vi"><head><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src data:; style-src 'unsafe-inline'; font-src data:"><style>@page{size:${W.toFixed(2)}pt ${MEASURE_PAGE}pt;margin:0}html,body{margin:0;padding:0}.pb{break-inside:avoid;position:relative;padding:0;margin:0 0 4pt}a.tkb{display:block;height:1px;margin-bottom:-1px}a.tke{margin:-1px 0 0}.tk-anc{display:none}${css}</style></head><body>${body}</body></html>`;
  let doc: PDFDocument;
  try {
    doc = await PDFDocument.load(await render(html, { widthPt: W, heightPt: MEASURE_PAGE }));
  } catch {
    return out;
  }
  const marks = readMarks(doc);
  probes.forEach((p, i) => {
    const a = marks.get(`m/${i}/s`);
    const b = marks.get(`m/${i}/e`);
    if (!a || !b) return;
    const h = a.page === b.page ? a.y2 - b.y2 : a.y2 + (MEASURE_PAGE - b.y2);
    if (h >= 0 && h < MEASURE_PAGE * 4) out.set(p.key, h);
  });
  return out;
}

/** HTML của một chú thích trong khối chân trang (nhãn vào chỗ `sup.tk-fnlabel`, hoặc đầu đoạn đầu). */
function noteHtml(n: PageNote): string {
  if (n.cont && n.html !== undefined) return `<div class="fnn">${n.html.replace(/<sup class="tk-fnlabel"><\/sup>/g, "")}</div>`;
  if (n.cont) return `<div class="fnn">${n.paras.map(escHtml).join("<br>")}</div>`;
  const lab = `<sup>${escHtml(n.label)}</sup>`;
  if (n.html !== undefined) {
    let used = false;
    let h = n.html.replace(/<sup class="tk-fnlabel"><\/sup>/g, () => (used ? "" : ((used = true), lab)));
    if (!used) h = /^<div\b[^>]*>/.test(h) ? h.replace(/^<div\b[^>]*>/, (m) => `${m}${lab} `) : `${lab} ${h}`;
    return `<div class="fnn">${h}</div>`;
  }
  return `<div class="fnn">${lab} ${n.paras.map(escHtml).join("<br>")}</div>`;
}

/* ------------------------- đánh dấu khối trong nội dung ------------------------- */

const BLOCK_MARK_CSS = `a.tkm-s{display:inline-block;width:1px;height:1px;margin-right:-1px;vertical-align:top}a.tkm-e{display:inline-block;width:1px;height:1px;margin-left:-1px;vertical-align:bottom}`;

interface Elem {
  i: number;
  /** Có liên kết đánh dấu cuối (đoạn, tiêu đề…); hàng bảng thì không (kết thúc = khối kế tiếp bắt đầu). */
  end: boolean;
}

/**
 * Chèn liên kết đánh dấu ở đầu/cuối mỗi khối chữ cấp trên (p, h1–6, li/div chứa chữ, pre) và đầu mỗi hàng bảng cấp
 * trên (`data-tkb` để ngắt trang trước khối). Không đánh dấu khối rỗng (tránh tạo dòng mới) và khối trong bảng.
 */
export function markBlocks(html: string): { html: string; elems: Elem[] } {
  const bodyM = /<body\b(?:[^>"']|"[^"]*"|'[^']*')*>/i.exec(html);
  const startAt = bodyM ? bodyM.index + bodyM[0].length : 0;
  const elems: Elem[] = [];
  const stack: { tag: string; i: number }[] = [];
  let table = 0;
  let pendingTr = -1;
  let out = html.slice(0, startAt);
  let last = startAt;
  const re = /<(\/?)(p|h[1-6]|li|pre|div|table|tr|td|th)\b((?:[^>"']|"[^"]*"|'[^']*')*)>/gi;
  re.lastIndex = startAt;
  for (let m = re.exec(html); m; m = re.exec(html)) {
    const close = m[1] === "/";
    const tag = m[2].toLowerCase();
    out += html.slice(last, m.index);
    last = m.index + m[0].length;
    if (tag === "table") {
      table += close ? -1 : 1;
      out += m[0];
      continue;
    }
    if (table > 0) {
      if (tag === "tr" && !close && table === 1) {
        const i = elems.length;
        elems.push({ i, end: false });
        pendingTr = i;
        out += `<tr data-tkb="${i}"${m[3]}>`;
        continue;
      }
      if ((tag === "td" || tag === "th") && !close && pendingTr >= 0 && table === 1) {
        out += `${m[0]}<a class="tkm-s" href="${MARK}s/${pendingTr}"></a>`;
        pendingTr = -1;
        continue;
      }
      out += m[0];
      continue;
    }
    if (tag === "tr" || tag === "td" || tag === "th") {
      out += m[0];
      continue;
    }
    if (!close) {
      const rest = html.slice(last, last + 200);
      // Khối rỗng hoặc bắt đầu bằng khối con: không đánh dấu (dấu nội tuyến sẽ tạo thêm một dòng).
      const empty = new RegExp(`^\\s*</${tag}\\s*>`, "i").test(rest);
      const blockFirst = /^\s*<(p|h[1-6]|li|ol|ul|div|table|pre|blockquote|figure|hr|section)\b/i.test(rest);
      if (empty || blockFirst || m[3].includes("data-tk-locked")) {
        stack.push({ tag, i: -1 });
        out += m[0];
        continue;
      }
      const i = elems.length;
      elems.push({ i, end: true });
      stack.push({ tag, i });
      out += `<${m[2]} data-tkb="${i}"${m[3]}><a class="tkm-s" href="${MARK}s/${i}"></a>`;
      continue;
    }
    // Thẻ đóng: khớp phần tử mở gần nhất cùng tên.
    let k = stack.length - 1;
    while (k >= 0 && stack[k].tag !== tag) k--;
    if (k >= 0) {
      const it = stack[k];
      stack.length = k;
      if (it.i >= 0) out += `<a class="tkm-e" href="${MARK}e/${it.i}"></a>`;
    }
    out += m[0];
  }
  out += html.slice(last);
  return { html: out, elems };
}

/* ------------------------- tách đoạn theo dòng ------------------------- */

const WORD_MARK_CSS = `.tkw{white-space:nowrap}a.tkm-w{display:inline-block;width:1px;height:1px;margin-left:-1px;vertical-align:bottom}`;
const SPLIT_CSS = `.tk-split1{margin-bottom:0!important}.tk-split1[style*="justify"]{text-align-last:justify}.tk-split2{margin-top:0!important;text-indent:0!important}`;
/** Thẻ HTML có thuộc tính chứa ">" (Chromium không thoát ">" trong thuộc tính): khớp theo cặp nháy. */
const VOID_TAGS = /^(br|img|wbr|hr|input|col|area|source)$/i;

/** Vị trí đầu khối `i` (thẻ mở đoạn p) và phần thân tới dấu cuối. null nếu không phải đoạn p có dấu cuối. */
function blockSpan(html: string, i: number): { open: string; tag: string; innerStart: number; innerEnd: number } | null {
  const m = new RegExp(`<(p)\\s+data-tkb="${i}"((?:[^>"']|"[^"]*"|'[^']*')*)>`, "i").exec(html);
  if (!m) return null;
  const sMark = `<a class="tkm-s" href="${MARK}s/${i}"></a>`;
  const innerStart = m.index + m[0].length + (html.startsWith(sMark, m.index + m[0].length) ? sMark.length : 0);
  const innerEnd = html.indexOf(`<a class="tkm-e" href="${MARK}e/${i}"></a>`, innerStart);
  if (innerEnd < 0) return null;
  return { open: m[0], tag: m[1], innerStart, innerEnd };
}

/** Đầu từng từ (vị trí trong `inner`) ngoài thẻ và ngoài liên kết; kèm độ dài phần chữ liền sau (tới khoảng trắng/thẻ). */
function wordStarts(inner: string): { at: number; len: number }[] {
  const out: { at: number; len: number }[] = [];
  let aDepth = 0;
  // Ký tự chữ liền trước (bỏ qua thẻ) là khoảng trắng / đầu đoạn → chỗ được phép xuống dòng.
  let prevSpace = true;
  const re = /<(\/?)([a-zA-Z][\w:-]*)(?:[^>"']|"[^"]*"|'[^']*')*>|[^<]+/g;
  for (let m = re.exec(inner); m; m = re.exec(inner)) {
    if (m[2]) {
      const name = m[2].toLowerCase();
      if (name === "a" && !m[0].endsWith("/>")) aDepth += m[1] ? -1 : 1;
      if (name === "br") prevSpace = true;
      continue;
    }
    const text = m[0];
    if (aDepth === 0)
      for (const w of text.matchAll(/\S+/g)) {
        const at = m.index + w.index!;
        if (w.index! > 0 || prevSpace) out.push({ at, len: w[0].length });
      }
    prevSpace = /\s$/.test(text.replace(/&nbsp;$/, "x"));
  }
  return out;
}

/** Bản HTML đo: chèn dấu trước mỗi từ của đoạn `i` (`w/<i>/<n>`). */
function withWordMarks(html: string, i: number): { html: string; words: number } | null {
  const sp = blockSpan(html, i);
  if (!sp) return null;
  const inner = html.slice(sp.innerStart, sp.innerEnd);
  const ws = wordStarts(inner);
  if (ws.length < 2) return null;
  let out = "";
  let last = 0;
  ws.forEach((w, n) => {
    out += inner.slice(last, w.at) + `<span class="tkw"><a class="tkm-w" href="${MARK}w/${i}/${n}"></a>${inner.slice(w.at, w.at + w.len)}</span>`;
    last = w.at + w.len;
  });
  out += inner.slice(last);
  return { html: html.slice(0, sp.innerStart) + out + html.slice(sp.innerEnd), words: ws.length };
}

/**
 * Tách đoạn `i` trước từ thứ `n` thành hai đoạn: phần sau là khối mới `j` (đóng/mở lại thẻ nội tuyến đang mở,
 * phần đầu giữ căn đều dòng cuối, phần sau không thụt đầu dòng/lề trên).
 */
export function splitBlockAt(html: string, i: number, n: number, j: number): string | null {
  const sp = blockSpan(html, i);
  if (!sp) return null;
  const inner = html.slice(sp.innerStart, sp.innerEnd);
  const w = wordStarts(inner)[n];
  if (!w || n === 0) return null;
  // Thẻ nội tuyến đang mở tại điểm tách.
  const stack: { name: string; tag: string }[] = [];
  const re = /<(\/?)([a-zA-Z][\w:-]*)(?:[^>"']|"[^"]*"|'[^']*')*>/g;
  for (let m = re.exec(inner); m && m.index < w.at; m = re.exec(inner)) {
    if (m[0].endsWith("/>") || VOID_TAGS.test(m[2])) continue;
    if (m[1]) {
      const k = stack.map((x) => x.name).lastIndexOf(m[2].toLowerCase());
      if (k >= 0) stack.length = k;
    } else stack.push({ name: m[2].toLowerCase(), tag: m[0] });
  }
  if (stack.some((x) => x.name === "a")) return null;
  const cls = (open: string, c: string) => (/\sclass="/.test(open) ? open.replace(/\sclass="/, () => ` class="${c} `) : open.replace(/>$/, () => ` class="${c}">`));
  const open1 = cls(sp.open, "tk-split1");
  const open2 = cls(sp.open.replace(`data-tkb="${i}"`, `data-tkb="${j}"`), "tk-split2");
  const closeAll = stack.map((x) => `</${x.name}>`).reverse().join("");
  const reopen = stack.map((x) => x.tag).join("");
  const head = html.slice(0, html.indexOf(sp.open, 0) === -1 ? 0 : html.indexOf(sp.open));
  const startAt = head.length;
  const before = html.slice(startAt + sp.open.length, sp.innerStart + w.at);
  const after = html.slice(sp.innerStart + w.at, sp.innerEnd);
  const tail = html.slice(sp.innerEnd).replace(`<a class="tkm-e" href="${MARK}e/${i}"></a>`, `<a class="tkm-e" href="${MARK}e/${j}"></a>`);
  return `${head}${open1}${before}${closeAll}<a class="tkm-e" href="${MARK}e/${i}"></a></${sp.tag}>${open2}<a class="tkm-s" href="${MARK}s/${j}"></a>${reopen}${after}${tail}`;
}

/** Thêm CSS vào cuối <head>. */
function withCss(html: string, css: string): string {
  const tag = `<style>${css}</style>`;
  const i = html.lastIndexOf("</head>");
  return i >= 0 ? html.slice(0, i) + tag + html.slice(i) : tag + html;
}

/* ------------------------- bố cục chú thích theo trang ------------------------- */

interface Layout {
  doc: PDFDocument;
  marks: Map<string, Mark>;
  pageOf: Map<string, number>;
  pages: number;
}

/** Phạm vi của từng khối: trang/vị trí đầu, trang/vị trí cuối. */
interface Extent {
  i: number;
  sp: number;
  top: number;
  ep: number;
  /** Mép dưới ở trang ep; -Infinity = chạy tới đáy trang (không biết chính xác). */
  bottom: number;
}

function extents(elems: Elem[], marks: Map<string, Mark>): Extent[] {
  const out: Extent[] = [];
  const starts = elems.map((e) => marks.get(`s/${e.i}`));
  for (let k = 0; k < elems.length; k++) {
    const s0 = starts[k];
    if (!s0) continue;
    const e = elems[k];
    if (e.end) {
      const em = marks.get(`e/${e.i}`);
      if (em) {
        out.push({ i: e.i, sp: s0.page, top: s0.y2, ep: em.page, bottom: em.y1 });
        continue;
      }
    }
    // Không có dấu cuối: kết thúc trước khối kế tiếp (cùng trang) hoặc chạy tới đáy trang.
    let next: Mark | undefined;
    for (let j = k + 1; j < elems.length && !next; j++) next = starts[j];
    if (next && next.page === s0.page) out.push({ i: e.i, sp: s0.page, top: s0.y2, ep: s0.page, bottom: next.y2 });
    else out.push({ i: e.i, sp: s0.page, top: s0.y2, ep: next ? next.page : s0.page, bottom: -Infinity });
  }
  return out;
}

/** Mép dưới thấp nhất của nội dung trên từng trang (pt từ đáy); trang có khối chạy tràn → `fallback`. */
function lowestContent(ext: Extent[], pages: number, fallback: number): number[] {
  const low = new Array(pages).fill(Infinity);
  const full = new Array(pages).fill(false);
  for (const x of ext) {
    for (let p = x.sp; p < x.ep && p < pages; p++) full[p] = true;
    if (x.ep < pages) {
      if (x.bottom === -Infinity) full[x.ep] = true;
      else low[x.ep] = Math.min(low[x.ep], x.bottom);
    }
    if (x.sp < pages && x.sp !== x.ep) low[x.sp] = Math.min(low[x.sp], fallback);
  }
  // Trang không có dấu nào (ảnh/bảng lớn không đánh dấu): coi như đầy.
  const seen = new Array(pages).fill(false);
  for (const x of ext) for (let p = x.sp; p <= Math.min(x.ep, pages - 1); p++) seen[p] = true;
  return low.map((v, p) => (full[p] || !seen[p] ? fallback : v === Infinity ? fallback : v));
}

/**
 * Chú thích → trang chứa tham chiếu, giới hạn `caps[i]` (pt) mỗi trang; phần không đủ chỗ chuyển sang trang sau (như
 * Word nối chú thích sang trang kế). Hết trang thì thêm trang nối tiếp (sức chứa `overflowCap`). Giữ thứ tự.
 */
/**
 * Tách chú thích nhiều đoạn để phần đầu vừa `avail` pt (ước lượng chiều cao theo độ dài chữ từng đoạn). Phần sau là
 * phần nối tiếp (in ở trang sau dưới đường phân cách dài). null nếu không tách được (một đoạn / đoạn đầu đã quá cao).
 */
export function splitNote(n: PageNote, total: number, avail: number): [PageNote, PageNote] | null {
  // Có HTML định dạng: tách theo khối cấp trên, giữ định dạng; chiều cao theo số đo từng khối (nếu có).
  const blocks = noteBlocks(n);
  if (blocks && blocks.length >= 2) {
    const est = blocks.map((b) => Math.max(1, Math.ceil(b.replace(/<[^>]*>/g, "").length / 80)));
    const estSum = est.reduce((a, b) => a + b, 0);
    const hs = n.blockPt?.length === blocks.length ? n.blockPt : est.map((w) => (total * w) / estSum);
    let k = 0;
    let used = 0;
    while (k < blocks.length - 1 && used + hs[k] <= avail) used += hs[k++];
    if (k === 0) return null;
    const rest = Math.max(FN_LH, total - used);
    const textOf = (bs: string[]) => bs.map((b) => b.replace(/<[^>]*>/g, "").trim()).filter(Boolean);
    return [
      { ...n, paras: textOf(blocks.slice(0, k)), html: blocks.slice(0, k).join(""), heightPt: used, blockPt: n.blockPt && hs.slice(0, k) },
      { ...n, paras: textOf(blocks.slice(k)), html: blocks.slice(k).join(""), cont: true, heightPt: rest, blockPt: n.blockPt && hs.slice(k) },
    ];
  }
  const paras = n.paras.filter((t) => t.trim());
  if (paras.length < 2 || avail <= 0) return null;
  const weight = paras.map((t) => Math.max(1, Math.ceil(t.length / 80)));
  const sum = weight.reduce((a, b) => a + b, 0);
  let k = 0;
  let used = 0;
  while (k < paras.length - 1 && used + (total * weight[k]) / sum <= avail) used += (total * weight[k++]) / sum;
  if (k === 0) return null;
  return [
    { ...n, paras: paras.slice(0, k), html: undefined, heightPt: used },
    { ...n, paras: paras.slice(k), html: undefined, cont: true, heightPt: total - used },
  ];
}

export function assignNotes(notes: PageNote[], pageOf: Map<string, number>, pageCount: number, caps: number[] | number, heightOf: (n: PageNote) => number, overflowCap = Infinity): PageNote[][] {
  const n = Math.max(1, pageCount);
  const capOf = (i: number) => (i >= n ? overflowCap : typeof caps === "number" ? caps : (caps[i] ?? 0));
  const byPage: PageNote[][] = Array.from({ length: n }, () => []);
  for (const x of notes) byPage[Math.min(n - 1, Math.max(0, pageOf.get(x.id) ?? n - 1))].push(x);
  const out: PageNote[][] = [];
  let carry: PageNote[] = [];
  for (let i = 0; i < n || carry.length; i++) {
    const queue = [...carry, ...(byPage[i] ?? [])];
    carry = [];
    out[i] = [];
    let used = FN_SEP;
    for (const x of queue) {
      const h = heightOf(x);
      const fits = used + h <= capOf(i) + 0.5;
      // Chú thích nhiều đoạn không vừa: phần vừa ở lại trang này, phần còn lại nối sang trang sau (như Word).
      const parts = !carry.length && !fits && capOf(i) - used > FN_LH * 2 ? splitNote(x, h, capOf(i) - used) : null;
      if (parts) {
        out[i].push(parts[0]);
        used += parts[0].heightPt!;
        carry.push(parts[1]);
        continue;
      }
      // Trang nối tiếp nhận ít nhất một chú thích (chú thích một đoạn dài hơn cả trang: phần thừa bị cắt).
      if (!carry.length && (fits || (i >= n && !out[i].length))) {
        out[i].push(x);
        used += h;
      } else carry.push(x);
    }
    if (i > n + notes.length) break;
  }
  return out;
}

/** Chỗ cần (pt) cho chú thích tham chiếu ở từng trang. */
function needs(notes: PageNote[], pageOf: Map<string, number>, pages: number, heightOf: (n: PageNote) => number): number[] {
  const per = new Array(Math.max(1, pages)).fill(0);
  for (const n of notes) per[Math.min(pages - 1, Math.max(0, pageOf.get(n.id) ?? pages - 1))] += heightOf(n);
  return per.map((h) => (h > 0 ? h + FN_SEP : 0));
}

const escHtml = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

/** Khối chú thích của một trang trong lớp phủ. */
function notesHtml(notes: PageNote[]): string {
  if (!notes.length) return "";
  return `<div class="fnsep${notes[0].cont ? " cont" : ""}"></div>${notes.map(noteHtml).join("")}`;
}

interface NoteLayout {
  marginBottomPt: number;
  /** Chú thích theo chỉ số trang nội dung của section (có thể dài hơn số trang: trang nối tiếp). */
  perPage: PageNote[][];
  /** Chiều cao khối chú thích từng trang (pt). */
  caps: number[];
}

export interface PlannedPage {
  /** Section của trang (trang trắng chèn thêm thuộc section trước). */
  section: number;
  /** Chỉ số trang trong bản PDF của section; -1 = trang trắng chèn để section bắt đầu ở trang chẵn/lẻ. */
  local: number;
  number: number;
  label: string;
  variant: HFVariant;
}

/** Trang → section, số trang hiển thị và loại đầu/chân trang. `counts[i]` là số trang nội dung của section i. */
export function planPages(counts: number[], secs: Pick<PdfSection, "titlePg" | "numStart" | "numFmt" | "start">[], evenAndOdd: boolean): { pages: PlannedPage[]; total: number } {
  const pages: PlannedPage[] = [];
  let prev = 0;
  const variantOf = (number: number, firstOfSection: boolean, titlePg: boolean): HFVariant => (firstOfSection && titlePg ? "first" : evenAndOdd && number % 2 === 0 ? "even" : "default");
  for (let i = 0; i < counts.length; i++) {
    const s = secs[i] ?? { titlePg: false };
    let n = s.numStart ?? prev + 1;
    // Section bắt đầu ở trang chẵn/lẻ: chèn một trang trắng (đánh số tiếp, dùng đầu/chân trang của section trước).
    // Như Word: chẵn/lẻ xét theo SỐ TRANG hiển thị (kể cả khi đánh số lại), không theo vị trí vật lý.
    const want = s.start === "evenPage" ? 0 : s.start === "oddPage" ? 1 : -1;
    if (i > 0 && want >= 0 && n % 2 !== want) {
      const ps = secs[i - 1] ?? { titlePg: false };
      const bn = s.numStart !== undefined ? n - 1 : n;
      pages.push({ section: i - 1, local: -1, number: bn, label: formatPageNumber(bn, ps.numFmt), variant: variantOf(bn, false, false) });
      if (s.numStart === undefined) n++;
    }
    for (let k = 0; k < counts[i]; k++, n++) pages.push({ section: i, local: k, number: n, label: formatPageNumber(n, s.numFmt), variant: variantOf(n, k === 0, s.titlePg) });
    prev = n - 1;
  }
  return { pages, total: pages.length };
}

/** Mẫu có chỗ giữ `<span class="pageNumber">` / `<span class="totalPages">` / `<span class="sectionPages">` → chữ số thật. */
export function fillTemplate(tpl: string, label: string, total: number, sectionPages = total): string {
  return tpl
    .replace(/<span class="pageNumber"><\/span>/g, () => `<span>${label}</span>`)
    .replace(/<span class="totalPages"><\/span>/g, `<span>${total}</span>`)
    .replace(/<span class="sectionPages"><\/span>/g, `<span>${sectionPages}</span>`);
}

function variantTpl(map: Partial<Record<HFVariant, string>>, v: HFVariant): string {
  return map[v] ?? (v === "default" ? "" : "");
}

const ANC_RE = /<div class="tk-anc( tk-behind)?" style="[^"]*"><img [^>]*><\/div>/g;

/** Tách ảnh neo (định vị theo trang) khỏi mẫu đầu/chân trang: phần chảy, ảnh trước chữ, ảnh sau chữ. */
export function splitAnchors(tpl: string): { flow: string; front: string; behind: string } {
  let front = "";
  let behind = "";
  const flow = tpl.replace(ANC_RE, (m, b: string | undefined) => {
    if (b) behind += m;
    else front += m;
    return "";
  });
  return { flow, front, behind };
}

/** Biến CSS khổ/lề trang cho ảnh neo (xem hfrender). */
function pageVars(sec: PdfSection): string {
  const f = (n: number) => `${n.toFixed(2)}pt`;
  return `--tk-ox:0pt;--tk-oy:0pt;--tk-pw:${f(sec.widthPt)};--tk-ph:${f(sec.heightPt)};--tk-ml:${f(sec.marginLeftPt)};--tk-mr:${f(sec.marginRightPt)};--tk-mt:${f(sec.marginTopPt ?? 72)};--tk-mb:${f(sec.marginBottomPt ?? 72)};--tk-hd:${f(sec.headerPt)};--tk-fd:${f(sec.footerPt)}`;
}

function overlayDoc(sec: PdfSection, body: string, extraCss = ""): string {
  const W = sec.widthPt.toFixed(2);
  const H = sec.heightPt.toFixed(2);
  return `<!doctype html><html lang="vi"><head><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src data:; style-src 'unsafe-inline'; font-src data:"><style>@page{size:${W}pt ${H}pt;margin:0}html,body{margin:0;padding:0;background:transparent}.pg{position:relative;width:${W}pt;height:${H}pt;overflow:hidden;${pageVars(sec)}}.hd,.ft{position:absolute;left:${sec.marginLeftPt.toFixed(2)}pt;right:${sec.marginRightPt.toFixed(2)}pt}.hd{top:${sec.headerPt.toFixed(2)}pt}.ft{bottom:${sec.footerPt.toFixed(2)}pt}${extraCss}</style></head><body>${body}</body></html>`;
}

/** HTML lớp phủ cho các trang của một section: mỗi trang một khung đúng khổ, đầu/chân trang đặt tuyệt đối. */
export function overlayHtml(sec: PdfSection, pages: PlannedPage[], total: number, notes?: NoteLayout, sectionPages = total): string {
  const body = pages
    .map((p, i) => {
      const h = splitAnchors(fillTemplate(variantTpl(sec.header, p.variant), p.label, total, sectionPages));
      const f = splitAnchors(fillTemplate(variantTpl(sec.footer, p.variant), p.label, total, sectionPages));
      const brk = i < pages.length - 1 ? "break-after:page;" : "";
      const list = notes && p.local >= 0 ? (notes.perPage[p.local] ?? []) : [];
      const fn = list.length ? `<div class="fn" style="height:${(notes!.caps[p.local] ?? 0).toFixed(2)}pt">${notesHtml(list)}</div>` : "";
      return `<div class="pg" style="${brk}">${h.front}${f.front}<div class="hd">${h.flow}</div>${fn}<div class="ft">${f.flow}</div></div>`;
    })
    .join("");
  const fnCss = notes
    ? `.fn{position:absolute;left:${sec.marginLeftPt.toFixed(2)}pt;right:${sec.marginRightPt.toFixed(2)}pt;bottom:${notes.marginBottomPt.toFixed(2)}pt;overflow:hidden;${FN_FONT}}.fnsep{width:144pt;border-top:0.5pt solid #000;margin:${(FN_SEP - 3).toFixed(1)}pt 0 2pt}.fnsep.cont{width:auto}${FN_ITEM_CSS}`
    : "";
  return overlayDoc(sec, body, fnCss);
}

/** Lớp dưới: ảnh đầu/chân trang nằm sau chữ (vẽ dưới nội dung). null nếu không trang nào có. */
export function underlayHtml(sec: PdfSection, pages: PlannedPage[], total: number, sectionPages = total): string | null {
  let any = false;
  const body = pages
    .map((p, i) => {
      const h = splitAnchors(fillTemplate(variantTpl(sec.header, p.variant), p.label, total, sectionPages)).behind;
      const f = splitAnchors(fillTemplate(variantTpl(sec.footer, p.variant), p.label, total, sectionPages)).behind;
      if (h || f) any = true;
      return `<div class="pg" style="${i < pages.length - 1 ? "break-after:page;" : ""}">${h}${f}</div>`;
    })
    .join("");
  return any ? overlayDoc(sec, body, ".tk-anc{z-index:auto!important}") : null;
}

/** Dựng HTML → PDF (Chromium, cửa sổ in cô lập). */
export type RenderFn = (html: string, size: { widthPt: number; heightPt: number }) => Promise<Uint8Array>;

const NOTE_FMTS = new Set(["decimal", "lowerRoman", "upperRoman", "lowerLetter", "upperLetter"]);
function fmtNote(n: number, fmt?: string): string {
  return formatPageNumber(n, (fmt && NOTE_FMTS.has(fmt) ? fmt : "decimal") as PageNumberFormat);
}

/** Số lần ngắt trang thêm tối đa để dành chỗ riêng cho trang nhiều chú thích. */
const MAX_FIXES = 4;
/** Phần đoạn vừa trang (pt) tối thiểu để tách theo dòng thay vì đẩy nguyên đoạn. */
const LINE_SPLIT_MIN = 48;

/**
 * Dựng một section có chú thích cuối trang với chỗ dành RIÊNG TỪNG TRANG:
 * 1. dựng với lề dưới gốc + chỗ chung `base` (đủ cho mọi trang trừ vài trang nhiều chú thích nhất), đọc trang của từng
 *    tham chiếu và vị trí đầu/cuối từng khối (liên kết đánh dấu), lặp tới khi `base` ổn định;
 * 2. trang cần nhiều hơn `base` mà chữ chạm vùng chú thích: ngắt trang trước khối đầu tiên chạm vùng đó, dựng lại
 *    (tối đa MAX_FIXES lần; không ngắt được thì nâng `base`);
 * 3. đánh số lại mỗi trang (nếu có) rồi kiểm tra lại;
 * 4. xếp chú thích theo chỗ trống thật của từng trang; thiếu chỗ thì nối sang trang sau / trang nối tiếp.
 */
async function renderWithFootnotes(s: PdfSection, render: RenderFn, measured: Map<string, number>): Promise<{ doc: PDFDocument; layout: NoteLayout }> {
  const notes = (s.footnotes ?? []).map((n) => {
    const nb = noteBlocks(n)?.length ?? 0;
    const bp = Array.from({ length: nb }, (_, k) => measured.get(`fnb/${n.id}/${k}`));
    return nb >= 2 && bp.every((x) => x !== undefined) ? { ...n, blockPt: bp as number[] } : { ...n };
  });
  const width = Math.max(72, s.widthPt - s.marginLeftPt - s.marginRightPt);
  const mb = s.marginBottomPt ?? 72;
  const mt = s.marginTopPt ?? 72;
  const contentH = Math.max(72, s.heightPt - mt - mb);
  const cap = contentH * 0.75;
  const heightOf = (n: PageNote) => n.heightPt ?? (measured.get(`fn/${n.id}`) ?? noteHeightPt(n, width)) + 2;
  const marked = markBlocks(s.html);
  let html = marked.html;
  const breaks = new Set<number>();
  const build = (base: number) =>
    withCss(html, `${BLOCK_MARK_CSS}${SPLIT_CSS}@page{margin-bottom:${(mb + base).toFixed(2)}pt}${[...breaks].map((i) => `[data-tkb="${i}"]{break-before:page!important}`).join("")}`);
  const layout = async (base: number): Promise<Layout> => {
    const doc = await PDFDocument.load(await render(build(base), s));
    const marks = readMarks(doc);
    const pageOf = new Map<string, number>();
    for (const [k, m] of marks) if (k.startsWith("fn/")) pageOf.set(k.slice(3), m.page);
    return { doc, marks, pageOf, pages: doc.getPageCount() };
  };
  const chooseBase = (need: number[]) => {
    const sorted = need.filter((x) => x > 0).sort((a, b) => b - a);
    return Math.min(cap, sorted[MAX_FIXES] ?? 0);
  };
  // 1. chỗ chung
  let base = 0;
  let lay = await layout(base);
  for (let pass = 0; pass < 3; pass++) {
    const nb = chooseBase(needs(notes, lay.pageOf, lay.pages, heightOf));
    if (Math.abs(nb - base) <= 0.5) break;
    base = nb;
    lay = await layout(base);
  }
  // 2. trang cần nhiều chỗ hơn: ngắt trang trước khối chạm vùng chú thích
  const conflictAt = (l: Layout): { page: number; limit: number; ext: Extent[] } | null => {
    const need = needs(notes, l.pageOf, l.pages, heightOf);
    const ext = extents(marked.elems, l.marks);
    const low = lowestContent(ext, l.pages, mb + base);
    for (let k = 0; k < l.pages; k++) {
      const want = Math.min(cap, need[k]);
      if (want <= base + 0.5) continue;
      const limit = mb + want;
      if (low[k] < limit - 0.5) return { page: k, limit, ext };
    }
    return null;
  };
  let nextId = marked.elems.length;
  /**
   * Tách đoạn `hitI` theo dòng (như Word): dựng bản đo có dấu trước mỗi từ, tìm từ đầu tiên rơi vào vùng chú thích
   * của trang k, tách đoạn trước từ đó và ngắt trang trước phần sau.
   */
  const tryLineSplit = async (hitI: number, k: number, limit: number): Promise<boolean> => {
    const probe = withWordMarks(html, hitI);
    if (!probe) return false;
    const saved = html;
    html = probe.html;
    let doc: PDFDocument;
    try {
      doc = await PDFDocument.load(await render(withCss(build(base), WORD_MARK_CSS), s));
    } finally {
      html = saved;
    }
    const marks = readMarks(doc);
    let n = -1;
    for (let w = 0; w < probe.words && n < 0; w++) {
      const m = marks.get(`w/${hitI}/${w}`);
      if (m && (m.page > k || (m.page === k && m.y1 < limit - 0.5))) n = w;
    }
    if (n <= 0) return false;
    const j = nextId++;
    const next = splitBlockAt(html, hitI, n, j);
    if (!next) return false;
    html = next;
    marked.elems.splice(marked.elems.findIndex((e) => e.i === hitI) + 1, 0, { i: j, end: true });
    breaks.add(j);
    return true;
  };
  for (let fix = 0; fix < MAX_FIXES + 1; fix++) {
    const c = conflictAt(lay);
    if (!c) break;
    const k = c.page;
    // Khối sớm nhất (thứ tự tài liệu) có phần nằm trong vùng chú thích của trang k.
    const firstOnPage = c.ext.find((x) => x.sp <= k && x.ep >= k);
    const hit = c.ext.find((x) => x.sp <= k && x.ep >= k && (x.ep > k || x.bottom < c.limit - 0.5));
    const pageTop = s.heightPt - mt;
    const ok = hit && fix < MAX_FIXES && hit.sp === k && hit !== firstOnPage && !breaks.has(hit.i) && hit.top - c.limit < contentH * 0.65 && hit.top < pageTop - 1;
    // Đoạn bắt đầu phía trên vùng chú thích mà đẩy nguyên đoạn sẽ bỏ trống nhiều (≥ 3 dòng vừa trang) hoặc không đẩy
    // được (đoạn đầu trang, quá dài): tách theo dòng — phần vừa trang ở lại, các dòng còn lại sang trang sau.
    if (hit && fix < MAX_FIXES && hit.sp === k && !breaks.has(hit.i) && hit.top - c.limit > (ok ? LINE_SPLIT_MIN : 10) && (await tryLineSplit(hit.i, k, c.limit))) {
      lay = await layout(base);
      continue;
    }
    if (!ok) {
      // Không ngắt được (khối dài vắt qua trang, đã hết lượt…): nâng chỗ chung cho đủ trang này.
      const need = needs(notes, lay.pageOf, lay.pages, heightOf);
      base = Math.min(cap, Math.max(base, ...need));
      lay = await layout(base);
      break;
    }
    breaks.add(hit.i);
    lay = await layout(base);
  }
  // 3. đánh số lại mỗi trang: đổi nhãn theo trang rồi dựng lại, kiểm tra lại (nhãn ngắn, bố cục gần như không đổi).
  if (s.footnoteRestartPage) {
    for (let pass = 0; pass < 2; pass++) {
      const counter = new Map<number, number>();
      let changed = false;
      for (const n of notes) {
        if (n.custom) continue;
        const pg = lay.pageOf.get(n.id) ?? -1;
        const k = (counter.get(pg) ?? 0) + 1;
        counter.set(pg, k);
        const label = fmtNote(k, s.footnoteFmt);
        if (label !== n.label) changed = true;
        n.label = label;
      }
      if (!changed) break;
      const map = new Map(notes.map((n) => [n.id, n.label]));
      html = html.replace(/(<sup class="dx-noteref" data-fn="(\d+)"(?: data-custom="1")?>)[^<]*(<\/sup>)/g, (m, a: string, id: string, b: string) => (m.includes("data-custom") ? m : `${a}${escHtml(map.get(id) ?? "")}${b}`));
      lay = await layout(base);
    }
  }
  // 4. chỗ trống thật từng trang (từ đáy nội dung tới lề dưới gốc), xếp chú thích, thêm trang nối tiếp nếu cần.
  const low = lowestContent(extents(marked.elems, lay.marks), lay.pages, mb + base);
  const caps = low.map((y) => Math.max(base, Math.min(contentH, y - mb - 2)));
  const perPage = assignNotes(notes, lay.pageOf, lay.pages, caps, heightOf, contentH);
  for (let i = lay.pages; i < perPage.length; i++) {
    lay.doc.addPage([s.widthPt, s.heightPt]);
    caps[i] = contentH;
  }
  stripFootnoteLinks(lay.doc);
  return { doc: lay.doc, layout: { marginBottomPt: mb, perPage, caps } };
}

/** Vẽ trang `emb` DƯỚI nội dung sẵn có của `page` (chèn luồng lệnh vào đầu /Contents). */
function drawUnder(out: PDFDocument, page: PDFPage, emb: PDFEmbeddedPage): void {
  const { width, height } = page.getSize();
  const name = page.node.newXObject("TkUnder", emb.ref);
  const ops = [pushGraphicsState(), concatTransformationMatrix(width / emb.width, 0, 0, height / emb.height, 0, 0), drawObject(name), popGraphicsState()];
  const ref = out.context.register(out.context.contentStream(ops));
  const contents = page.node.get(PDFName.of("Contents"));
  const arr = contents ? page.node.lookup(PDFName.of("Contents")) : undefined;
  if (arr instanceof PDFArray) arr.insert(0, ref);
  else page.node.set(PDFName.of("Contents"), contents ? out.context.obj([ref, contents]) : ref);
}

/** Dựng PDF nhiều section có đầu/chân trang đúng từng trang. */
export async function renderSectionedPdf(sections: PdfSection[], evenAndOdd: boolean, render: RenderFn): Promise<Uint8Array> {
  // 0. Đo thật chiều cao đầu/chân trang và từng chú thích (một lần dựng cho cả tài liệu).
  const probes: Probe[] = [];
  sections.forEach((s, i) => {
    const w = Math.max(72, s.widthPt - s.marginLeftPt - s.marginRightPt);
    for (const kind of ["header", "footer"] as const)
      for (const [v, tpl] of Object.entries(s[kind])) if (tpl) probes.push({ key: `${i}/${kind}/${v}`, widthPt: w, html: splitAnchors(fillTemplate(tpl, "99", 99, 99)).flow, cls: "" });
    for (const n of s.footnotes ?? []) {
      probes.push({ key: `${i}/fn/${n.id}`, widthPt: w, html: noteHtml(n), cls: "fnb" });
      // Chú thích nhiều khối: đo từng khối để tách chính xác khi không vừa một trang.
      const bs = noteBlocks(n);
      if (bs && bs.length >= 2) bs.forEach((b, k) => probes.push({ key: `${i}/fnb/${n.id}/${k}`, widthPt: w, html: `<div class="fnn">${b}</div>`, cls: "fnb" }));
    }
  });
  const measured = await measure(probes, render, `.fnb{${FN_FONT}}${FN_ITEM_CSS}`);
  // Đầu/chân trang cao hơn chỗ dành cho nó: nới lề (chỉ tăng; giữ ít nhất 72 pt cho nội dung).
  const secs = sections.map((s, i) => {
    const mt = s.marginTopPt ?? 72;
    const mb = s.marginBottomPt ?? 72;
    const tall = (kind: "header" | "footer") => Math.max(0, ...Object.keys(s[kind]).map((v) => measured.get(`${i}/${kind}/${v}`) ?? 0));
    const room = (other: number) => Math.max(s.heightPt * 0.1, s.heightPt - other - 72);
    let nmt = mt;
    let nmb = mb;
    const hh = tall("header");
    const fh = tall("footer");
    if (hh > 0 && s.headerPt + hh + 2 > mt + 0.5) nmt = Math.min(room(mb), s.headerPt + hh + 2);
    if (fh > 0 && s.footerPt + fh + 2 > mb + 0.5) nmb = Math.min(room(nmt), s.footerPt + fh + 2);
    const fnMeasured = new Map<string, number>();
    for (const n of s.footnotes ?? []) {
      const h = measured.get(`${i}/fn/${n.id}`);
      if (h !== undefined) fnMeasured.set(`fn/${n.id}`, h);
      const nb = noteBlocks(n)?.length ?? 0;
      for (let k = 0; nb >= 2 && k < nb; k++) {
        const bh = measured.get(`${i}/fnb/${n.id}/${k}`);
        if (bh !== undefined) fnMeasured.set(`fnb/${n.id}/${k}`, bh);
      }
    }
    const behind = Object.values(s.header).concat(Object.values(s.footer)).some((t) => t?.includes("tk-anc tk-behind"));
    let html = s.html;
    if (nmt !== mt || nmb !== mb) html = withCss(html, `@page{margin-top:${nmt.toFixed(2)}pt;margin-bottom:${nmb.toFixed(2)}pt}`);
    // Ảnh nằm sau chữ: nền trang trong suốt để thấy lớp dưới.
    if (behind) html = withCss(html, "html,body,.dx-doc{background:transparent!important}");
    return { sec: { ...s, html, marginTopPt: nmt, marginBottomPt: nmb }, fnMeasured };
  });
  const contents: PDFDocument[] = [];
  const noteLayouts = new Map<number, NoteLayout>();
  for (const [i, { sec: s, fnMeasured }] of secs.entries()) {
    if (s.footnotes?.length) {
      const r = await renderWithFootnotes(s, render, fnMeasured);
      contents.push(r.doc);
      noteLayouts.set(i, r.layout);
    } else contents.push(await PDFDocument.load(await render(s.html, s)));
  }
  const S = secs.map((x) => x.sec);
  const plan = planPages(
    contents.map((d) => d.getPageCount()),
    S,
    evenAndOdd,
  );
  const out = await PDFDocument.create();
  // Lớp phủ (đầu/chân trang, chú thích, ảnh trước chữ) và lớp dưới (ảnh sau chữ): mỗi section dựng một lần.
  const overlays = new Map<number, { doc: PDFDocument; under: PDFDocument | null; pages: PlannedPage[] }>();
  for (let i = 0; i < S.length; i++) {
    const pages = plan.pages.filter((p) => p.section === i);
    const nl = noteLayouts.get(i);
    const any = pages.some((p) => variantTpl(S[i].header, p.variant) || variantTpl(S[i].footer, p.variant) || (nl && p.local >= 0 && (nl.perPage[p.local]?.length ?? 0) > 0));
    if (!pages.length || !any) continue;
    const secPages = contents[i].getPageCount();
    const underHtml = underlayHtml(S[i], pages, plan.total, secPages);
    overlays.set(i, {
      doc: await PDFDocument.load(await render(overlayHtml(S[i], pages, plan.total, nl, secPages), S[i])),
      under: underHtml ? await PDFDocument.load(await render(underHtml, S[i])) : null,
      pages,
    });
  }
  for (const p of plan.pages) {
    const sec = S[p.section];
    let page;
    if (p.local < 0) page = out.addPage([sec.widthPt, sec.heightPt]);
    else {
      const [copied] = await out.copyPages(contents[p.section], [p.local]);
      page = out.addPage(copied);
    }
    const ov = overlays.get(p.section);
    if (!ov) continue;
    const idx = ov.pages.indexOf(p);
    if (idx < 0) continue;
    const { width, height } = page.getSize();
    if (idx < ov.doc.getPageCount()) {
      try {
        const [emb] = await out.embedPdf(ov.doc, [idx]);
        page.drawPage(emb, { x: 0, y: 0, width, height });
      } catch {
        /* trang lớp phủ rỗng (không có nội dung) → không có gì để phủ */
      }
    }
    if (ov.under && idx < ov.under.getPageCount()) {
      try {
        const [emb] = await out.embedPdf(ov.under, [idx]);
        drawUnder(out, page, emb);
      } catch {
        /* trang lớp dưới rỗng */
      }
    }
  }
  return new Uint8Array(await out.save());
}
