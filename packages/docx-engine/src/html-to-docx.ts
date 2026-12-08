import { applyFootnoteEdits, complexFieldXml, newObjectOmml, type FootnoteEdits, type OpaqueEdits } from "./edits";
import { vectorSizePx, type VectorKind } from "./emf";
import {
  AlignmentType,
  BorderStyle,
  CommentRangeEnd,
  CommentRangeStart,
  CommentReference,
  DeletedTextRun,
  InsertedTextRun,
  Document,
  ExternalHyperlink,
  HeadingLevel,
  ImageRun,
  LevelFormat,
  PageBreak,
  Packer,
  PageOrientation,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
  type IParagraphOptions,
  type ParagraphChild,
} from "docx";
import { parse, NodeType, type HTMLElement, type Node } from "node-html-parser";
import JSZip from "jszip";
import { base64ToBytes, bytesToBase64, imageSize } from "./bytes";
import { escapeXml, type CommentInfo } from "./review";
import { applyHeaderFooter, hasChanges, type HeaderFooterModel } from "./headerfooter";
import { addContentTypeDefault, assertWellFormedPackage, decideBlocks, encodeDecision, maxAnnotationId, mergeIntoSource, OPAQUE_CLOSE, OPAQUE_OPEN, type BlockDecision, type BlockSnapshot, type DocxSource } from "./fidelity";

/** Kích thước trang (twips). 1 inch = 1440 twips, 1 cm ≈ 567 twips. */
export const PAGE_SIZES = {
  A4: { width: 11906, height: 16838 },
  Letter: { width: 12240, height: 15840 },
} as const;

export interface PageMargins {
  top: number;
  right: number;
  bottom: number;
  left: number;
}

export interface PageSetup {
  pageSize?: keyof typeof PAGE_SIZES;
  /** Lề theo twips. Mặc định: trên/dưới 2 cm, trái 3 cm, phải 2 cm (thông lệ văn bản Việt Nam). */
  margins?: PageMargins;
  landscape?: boolean;
}

export interface ExportOptions extends PageSetup {
  title?: string;
  /** Nhận xét (DOC-07) — vị trí trong HTML là <span data-comment-ids="…">. */
  comments?: CommentInfo[];
  /** Phông mặc định. */
  font?: string;
  /** Cỡ chữ mặc định (pt). */
  fontSizePt?: number;
  /**
   * Gói gốc + ảnh khối lúc mở: khi có, tài liệu được ghép vào gói gốc — khối chưa đổi giữ nguyên XML,
   * đoạn đã đổi giữ định dạng đoạn/run gốc, styles/theme/numbering/header/footer… giữ nguyên.
   */
  source?: DocxSource;
  snapshot?: BlockSnapshot;
  /** Đầu trang/chân trang (DOC-05): phần đã sửa được ghi vào gói. */
  headerFooter?: HeaderFooterModel;
  /** Chú thích cuối trang đã sửa (mã → các đoạn chữ) — ghi vào word/footnotes.xml của gói gốc. */
  footnoteEdits?: FootnoteEdits;
  /** Ô trường/công thức đã sửa (khóa ô → mã trường mới / OMML mới). */
  opaqueEdits?: OpaqueEdits;
}

export const DEFAULT_MARGINS: PageMargins = { top: 1134, right: 1134, bottom: 1134, left: 1701 };
export const DEFAULT_FONT = "Times New Roman";
export const DEFAULT_FONT_PT = 13;

interface RunStyle {
  bold?: boolean;
  italics?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  shading?: string;
  font?: string;
  size?: number;
  superScript?: boolean;
  subScript?: boolean;
  link?: string;
  code?: boolean;
  /** Thay đổi được theo dõi (w:ins / w:del). */
  rev?: { kind: "ins" | "del"; author: string; date: string };
}

interface Ctx {
  listDepth: number;
  listRef: string | null;
  listInstance: number;
  blockquote: number;
  contentWidthPx: number;
  /** Trạng thái riêng của một lần xuất — KHÔNG dùng biến cấp module (xuất song song không được lẫn nhau). */
  st: DocState;
}

interface DocState {
  review: ReviewState;
  /** Giá trị bắt đầu khác 1 của <ol start>, mỗi giá trị một cấu hình đánh số. */
  usedStarts: Set<number>;
  /** Tham chiếu chú thích đã xuất (chống trùng khi dán bản sao). */
  opaqueSeen: Set<string>;
  /** Tiền tố khóa ô trường/công thức của tài liệu gốc (`op:<tiền tố>:`); ô khác tiền tố là dán từ tài liệu khác. */
  opPrefix: string | null;
  instanceCounter: number;
  /** Ảnh có thay đổi theo dõi (chèn/xóa) — bọc w:ins/w:del quanh run ảnh ở bước hậu xử lý. */
  trackedImgs: { kind: "ins" | "del"; author: string; date: string; id: number; name: string }[];
  /** Quyết định giữ nguyên/gộp của từng khối có mã nguồn (chỉ khi lưu đè có gói gốc). */
  decisions: Map<HTMLElement, BlockDecision> | null;
  /**
   * Ảnh EMF/WMF (thư viện docx chỉ nhận ảnh điểm): ghi PNG đánh dấu rồi ở bước hậu xử lý thay bằng siêu tệp gốc
   * (đổi đuôi, đích quan hệ, kiểu nội dung). Khi lưu đè, phần media trùng nội dung của gói gốc được dùng lại.
   */
  vectorImgs: { kind: VectorKind; bytes: Uint8Array }[];
  /** Ảnh vector đã gặp (base64 → số thứ tự): cùng một siêu tệp dùng nhiều lần → một phần media. */
  vectorSeen: Map<string, number>;
  /** Trường/công thức chèn mới (`data-tk-opaque="new:…"`): XML thay cho run đánh dấu ở bước hậu xử lý. */
  newObjs: { xml: string; label: string }[];
  /** Số ngẫu nhiên của lần lưu này trong run đánh dấu — chữ người dùng không thể trùng dấu (kể cả có \uE00A). */
  nonce: string;
}

function saveNonce(): string {
  const a = new Uint32Array(2);
  const c = (globalThis as { crypto?: { getRandomValues?: (x: Uint32Array) => Uint32Array } }).crypto;
  if (c?.getRandomValues) c.getRandomValues(a);
  else for (let i = 0; i < a.length; i++) a[i] = Math.floor(Math.random() * 2 ** 32);
  return [...a].map((x) => x.toString(36)).join("");
}

/** Dấu run của đối tượng chèn mới (trường/công thức) — thay bằng XML thật sau khi đóng gói. */
const NEWOBJ_OPEN = "\uE00A";
const NEWOBJ_CLOSE = "\uE00B";

/** CRC-32 (PNG). */
function crc32(b: Uint8Array): number {
  let c = ~0;
  for (let i = 0; i < b.length; i++) {
    c ^= b[i];
    for (let k = 0; k < 8; k++) c = (c >>> 1) ^ (0xedb88320 & -(c & 1));
  }
  return ~c >>> 0;
}

const VEC_MARK = "takiVectorImage";
/** PNG 1×1 hợp lệ mang số thứ tự ảnh vector trong khối tEXt (mỗi ảnh một tệp riêng — thư viện không gộp nhầm). */
function vectorMarkerPng(index: number): Uint8Array {
  const chunk = (type: string, data: Uint8Array) => {
    const td = new Uint8Array(4 + data.length);
    td.set(new TextEncoder().encode(type), 0);
    td.set(data, 4);
    const out = new Uint8Array(12 + data.length);
    const dv = new DataView(out.buffer);
    dv.setUint32(0, data.length);
    out.set(td, 4);
    dv.setUint32(8 + data.length, crc32(td));
    return out;
  };
  const ihdr = new Uint8Array([0, 0, 0, 1, 0, 0, 0, 1, 8, 0, 0, 0, 0]);
  const text = new TextEncoder().encode(`${VEC_MARK}\0${index}`);
  // IDAT: zlib (lưu, không nén) của 1 dòng = byte lọc 0 + 1 điểm ảnh xám 0xff.
  const idat = new Uint8Array([0x78, 0x01, 0x01, 0x02, 0x00, 0xfd, 0xff, 0x00, 0xff, 0x01, 0x01, 0x01, 0x00]);
  // Adler-32 của [0x00, 0xff]: a = 1+0+255 = 256, b = 1 + 256 = 257 → 0x01010100.
  idat.set([0x01, 0x01, 0x01, 0x00], 9);
  const parts = [new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), chunk("IHDR", ihdr), chunk("tEXt", text), chunk("IDAT", idat), chunk("IEND", new Uint8Array(0))];
  const out = new Uint8Array(parts.reduce((a, x) => a + x.length, 0));
  let o = 0;
  for (const x of parts) {
    out.set(x, o);
    o += x.length;
  }
  return out;
}

/** Số thứ tự ảnh vector nếu `b` ĐÚNG TỪNG BYTE là PNG đánh dấu (không nhận nhầm ảnh PNG của người dùng); ngược lại -1. */
function vectorMarkerIndex(b: Uint8Array): number {
  if (b.length > 200 || b[0] !== 0x89 || b[1] !== 0x50) return -1;
  const s = new TextDecoder("latin1").decode(b);
  const m = new RegExp(`${VEC_MARK}\\0(\\d{1,9})`).exec(s);
  if (!m) return -1;
  const i = Number(m[1]);
  const want = vectorMarkerPng(i);
  return want.length === b.length && want.every((x, k) => x === b[k]) ? i : -1;
}

function markerRun(d: BlockDecision): TextRun {
  return new TextRun({ text: encodeDecision(d) });
}

/** Run dấu đặt đầu đoạn sinh ra từ phần tử có mã khối. */
function markerFor(ctx: Ctx, el: HTMLElement | null | undefined): TextRun[] {
  if (!el || !ctx.st.decisions) return [];
  const d = ctx.st.decisions.get(el);
  return d && !d.table ? [markerRun(d)] : [];
}

/** Trạng thái một lần xuất: phạm vi nhận xét (phần tử đầu/cuối của mỗi id), bộ đếm revision, mục lục. */
interface ReviewState {
  firstEl: Map<string, HTMLElement>;
  lastEl: Map<string, HTMLElement>;
  num: Map<string, number>;
  replies: Map<string, string[]>;
  revCounter: number;
  tocs: { level: number; text: string }[][];
}
const TOC_MARK = (k: number) => `\uE000TOC${k}\uE001`;

const BLOCK_TAGS = new Set([
  "p", "h1", "h2", "h3", "h4", "h5", "h6", "ul", "ol", "li", "table", "blockquote", "pre", "hr", "div", "section", "article", "header", "footer", "main", "figure", "figcaption", "body", "html", "thead", "tbody", "tfoot", "tr",
]);

function isElement(n: Node): n is HTMLElement {
  return n.nodeType === NodeType.ELEMENT_NODE;
}

function tagOf(n: Node): string {
  return isElement(n) ? (n.rawTagName || "").toLowerCase() : "";
}

function parseStyle(el: HTMLElement): Record<string, string> {
  const out: Record<string, string> = {};
  const s = el.getAttribute("style");
  if (!s) return out;
  for (const part of s.split(";")) {
    const i = part.indexOf(":");
    if (i < 0) continue;
    out[part.slice(0, i).trim().toLowerCase()] = part.slice(i + 1).trim();
  }
  return out;
}

const NAMED_COLORS: Record<string, string> = {
  black: "000000", white: "FFFFFF", red: "FF0000", green: "008000", blue: "0000FF", yellow: "FFFF00", orange: "FFA500",
  purple: "800080", gray: "808080", grey: "808080", navy: "000080", teal: "008080", maroon: "800000", silver: "C0C0C0",
};

/** Chuẩn hóa màu CSS → hex 6 ký tự (không có #). */
export function cssColorToHex(v: string | undefined): string | undefined {
  if (!v) return undefined;
  const s = v.trim().toLowerCase().replace(/\s*!important$/, "");
  if (s === "transparent" || s === "inherit" || s === "initial" || s === "") return undefined;
  if (NAMED_COLORS[s]) return NAMED_COLORS[s];
  let m = /^#([0-9a-f]{3})$/.exec(s);
  if (m) return m[1].split("").map((c) => c + c).join("").toUpperCase();
  m = /^#([0-9a-f]{6})([0-9a-f]{2})?$/.exec(s);
  if (m) return m[1].toUpperCase();
  m = /^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)(?:\s*,\s*([\d.]+))?\s*\)$/.exec(s);
  if (m) {
    if (m[4] !== undefined && Number(m[4]) === 0) return undefined;
    return [m[1], m[2], m[3]].map((x) => Math.min(255, Number(x)).toString(16).padStart(2, "0")).join("").toUpperCase();
  }
  return undefined;
}

/** font-size CSS → half-points cho docx. */
export function cssSizeToHalfPoints(v: string | undefined): number | undefined {
  if (!v) return undefined;
  const m = /^([\d.]+)\s*(pt|px|em|rem)?$/.exec(v.trim().toLowerCase());
  if (!m) return undefined;
  const n = Number(m[1]);
  if (!Number.isFinite(n) || n <= 0) return undefined;
  const unit = m[2] ?? "px";
  const pt = unit === "pt" ? n : unit === "px" ? n * 0.75 : n * DEFAULT_FONT_PT;
  return Math.round(pt * 2);
}

function cssLengthToTwips(v: string | undefined): number | undefined {
  if (!v) return undefined;
  const m = /^(-?[\d.]+)\s*(px|pt|cm|mm|in|em)?$/.exec(v.trim().toLowerCase());
  if (!m) return undefined;
  const n = Number(m[1]);
  switch (m[2] ?? "px") {
    case "pt": return Math.round(n * 20);
    case "cm": return Math.round(n * 567);
    case "mm": return Math.round(n * 56.7);
    case "in": return Math.round(n * 1440);
    case "em": return Math.round(n * DEFAULT_FONT_PT * 20);
    default: return Math.round(n * 15);
  }
}

function firstFont(v: string | undefined): string | undefined {
  if (!v) return undefined;
  const f = v.split(",")[0]?.trim().replace(/^["']|["']$/g, "");
  return f || undefined;
}

function styleFromElement(el: HTMLElement, base: RunStyle): RunStyle {
  const tag = tagOf(el);
  const st = parseStyle(el);
  const s: RunStyle = { ...base };
  if (tag === "strong" || tag === "b") s.bold = true;
  if (tag === "em" || tag === "i") s.italics = true;
  const revAuthor = el.getAttribute("data-author");
  const trackedDel = el.getAttribute("data-tracked-del");
  if ((tag === "ins" || tag === "del") && revAuthor !== undefined) {
    s.rev = { kind: tag, author: revAuthor || "Không rõ", date: el.getAttribute("data-date") || new Date().toISOString() };
  } else if (trackedDel !== undefined && tag !== "img") {
    // Trường trộn bị xóa khi theo dõi thay đổi: xuất phần hiển thị «Tên» dạng chữ bị xóa.
    s.rev = { kind: "del", author: trackedDel || "Không rõ", date: el.getAttribute("data-tracked-date") || new Date().toISOString() };
  } else {
    if (tag === "u" || tag === "ins") s.underline = true;
    if (tag === "s" || tag === "strike" || tag === "del") s.strike = true;
  }
  if (tag === "sup") s.superScript = true;
  if (tag === "sub") s.subScript = true;
  if (tag === "code" || tag === "kbd" || tag === "samp") {
    s.code = true;
    s.font = "Courier New";
  }
  if (tag === "mark") {
    s.shading = cssColorToHex(el.getAttribute("data-color") ?? st["background-color"] ?? st["background"]) ?? "FFFF00";
  }
  if (tag === "a") {
    const href = el.getAttribute("href");
    if (href && /^(https?:|mailto:)/i.test(href)) s.link = href;
  }
  const fw = st["font-weight"];
  if (fw === "bold" || (fw && Number(fw) >= 600)) s.bold = true;
  if (fw === "normal" || (fw && Number(fw) > 0 && Number(fw) < 600)) s.bold = false;
  if (st["font-style"] === "italic") s.italics = true;
  const td = st["text-decoration"] ?? st["text-decoration-line"];
  if (td?.includes("underline")) s.underline = true;
  if (td?.includes("line-through")) s.strike = true;
  const color = cssColorToHex(st["color"]);
  if (color) s.color = color;
  const bg = cssColorToHex(st["background-color"]);
  if (bg && tag !== "td" && tag !== "th") s.shading = bg;
  const font = firstFont(st["font-family"]);
  if (font) s.font = font;
  const size = cssSizeToHalfPoints(st["font-size"]);
  if (size) s.size = size;
  return s;
}

/** Ký tự điều khiển không hợp lệ trong XML 1.0 (Tab/LF/CR được giữ). */
const XML_INVALID = /[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]/g;
export function stripXmlInvalid(t: string): string {
  return t.replace(XML_INVALID, "");
}

function textRun(ctx: Ctx, text: string, s: RunStyle, extra: { break?: number } = {}): TextRun {
  if (s.rev) {
    const opts = runOptions(text, s, extra);
    const meta = { id: ++ctx.st.review.revCounter, author: s.rev.author, date: normDate(s.rev.date) };
    // InsertedTextRun/DeletedTextRun là ParagraphChild như TextRun; ép kiểu để dùng chung đường xử lý run.
    return (s.rev.kind === "ins" ? new InsertedTextRun({ ...opts, ...meta }) : new DeletedTextRun({ ...opts, ...meta })) as unknown as TextRun;
  }
  return new TextRun(runOptions(text, s, extra));
}

function normDate(d: string): string {
  const t = Date.parse(d);
  return (Number.isFinite(t) ? new Date(t) : new Date()).toISOString().replace(/\.\d{3}Z$/, "Z");
}

function runOptions(text: string, s: RunStyle, extra: { break?: number }) {
  return {
    text: stripXmlInvalid(text),
    bold: s.bold,
    italics: s.italics,
    underline: s.underline ? {} : undefined,
    strike: s.strike,
    color: s.link && !s.color ? "0563C1" : s.color,
    shading: s.shading ? { type: ShadingType.CLEAR, fill: s.shading, color: "auto" } : undefined,
    font: s.font,
    size: s.size,
    superScript: s.superScript,
    subScript: s.subScript,
    style: s.link ? "Hyperlink" : undefined,
    break: extra.break,
  };
}

function decodeText(n: Node): string {
  // TextNode.text trả về chuỗi đã giải mã entity.
  return (n as unknown as { text: string }).text ?? n.rawText;
}

function imageRun(el: HTMLElement, ctx: Ctx, rev0?: RunStyle["rev"]): ImageRun | null {
  const src = el.getAttribute("src") ?? "";
  const clean = src.replace(/\s/g, "");
  // Ảnh EMF/WMF (trình soạn giữ dữ liệu siêu tệp gốc, chỉ hiển thị bản SVG): ghi lại đúng siêu tệp.
  const vm = /^data:image\/(x-emf|emf|x-wmf|wmf|x-msmetafile);base64,(.+)$/i.exec(clean);
  const m = vm ? null : /^data:image\/(png|jpe?g|gif|bmp);base64,(.+)$/i.exec(clean);
  if (!m && !vm) return null;
  const type = vm ? "png" : ((m![1].toLowerCase() === "jpeg" ? "jpg" : m![1].toLowerCase()) as "png" | "jpg" | "gif" | "bmp");
  let data: Uint8Array;
  let intrinsic: { width: number; height: number } | null;
  try {
    if (vm) {
      const bytes = base64ToBytes(vm[2]);
      const kind: VectorKind = /wmf|msmetafile/i.test(vm[1]) ? "wmf" : "emf";
      intrinsic = vectorSizePx(bytes, kind);
      let idx = ctx.st.vectorSeen.get(vm[2]);
      if (idx === undefined) {
        idx = ctx.st.vectorImgs.push({ kind, bytes }) - 1;
        ctx.st.vectorSeen.set(vm[2], idx);
      }
      data = vectorMarkerPng(idx);
    } else {
      data = base64ToBytes(m![2]);
      intrinsic = imageSize(data);
    }
  } catch {
    return null;
  }
  const st = parseStyle(el);
  let w = Number(el.getAttribute("width")) || Number.parseFloat(st["width"] ?? "") || intrinsic?.width || 300;
  let h = Number(el.getAttribute("height")) || Number.parseFloat(st["height"] ?? "") || 0;
  if (!h) h = intrinsic ? Math.round((w * intrinsic.height) / intrinsic.width) : Math.round(w * 0.75);
  if (w > ctx.contentWidthPx) {
    h = Math.round((h * ctx.contentWidthPx) / w);
    w = ctx.contentWidthPx;
  }
  const alt = el.getAttribute("alt") ?? "";
  // Ảnh bị xóa/chèn khi theo dõi thay đổi (data-tracked-del/ins, hoặc nằm trong <del>/<ins> có tác giả).
  let name = alt || "Ảnh";
  const tDel = el.getAttribute("data-tracked-del");
  const tIns = el.getAttribute("data-tracked-ins");
  const rev = tDel !== undefined ? { kind: "del" as const, author: tDel } : tIns !== undefined ? { kind: "ins" as const, author: tIns } : rev0 ? { kind: rev0.kind, author: rev0.author } : null;
  if (rev) {
    const k = ctx.st.trackedImgs.length;
    ctx.st.trackedImgs.push({ kind: rev.kind, author: rev.author || "Không rõ", date: normDate(el.getAttribute("data-tracked-date") || rev0?.date || ""), id: ++ctx.st.review.revCounter, name });
    name = `__takiTrkImg${k}__`;
  }
  return new ImageRun({
    type,
    data,
    transformation: { width: Math.max(1, Math.round(w)), height: Math.max(1, Math.round(h)) },
    altText: { name, description: alt, title: el.getAttribute("title") ?? alt },
  });
}

/** Thu thập các run nội dòng của một phần tử. */
function inlines(nodes: Node[], s: RunStyle, ctx: Ctx, pre = false): ParagraphChild[] {
  const out: ParagraphChild[] = [];
  for (const n of nodes) {
    if (n.nodeType === NodeType.TEXT_NODE) {
      let t = decodeText(n);
      if (!pre) t = t.replace(/[\t\r\n ]+/g, " ");
      if (!t) continue;
      if (pre) {
        const lines = t.split(/\r?\n/);
        lines.forEach((line, i) => out.push(textRun(ctx, line, s, i > 0 ? { break: 1 } : {})));
      } else {
        // \v (ngắt dòng mềm của Word) → xuống dòng; \f → ngắt trang.
        const parts = t.split(/([\x0B\x0C])/);
        for (const part of parts) {
          if (part === "\x0B") out.push(textRun(ctx, "", s, { break: 1 }));
          else if (part === "\x0C") out.push(new PageBreak());
          else if (stripXmlInvalid(part)) out.push(textRun(ctx, part, s));
        }
      }
      continue;
    }
    if (!isElement(n)) continue;
    const tag = tagOf(n);
    if (tag === "br") {
      out.push(textRun(ctx, "", s, { break: 1 }));
      continue;
    }
    if (tag === "img") {
      const img = imageRun(n, ctx, s.rev);
      if (img) out.push(img);
      else if (n.getAttribute("alt")) out.push(textRun(ctx, `[${n.getAttribute("alt")}]`, s));
      continue;
    }
    if (tag === "script" || tag === "style" || tag === "colgroup" || tag === "col") continue;
    const opaque = n.getAttribute("data-tk-opaque");
    if (opaque) {
      // Trường/công thức: ô của chính tài liệu này (kể cả bản sao trong tài liệu) ghi lại XML gốc — sao chép trường
      // như Word; ô dán từ tài liệu khác (khóa khác tiền tố) hoặc lưu không có gói gốc: ghi chữ hiển thị.
      // Trường/công thức chèn mới trong TAKI: trường phức (begin/separate/end, w:dirty) hoặc OMML — XML thật thay vào
      // sau khi đóng gói (thư viện docx không có trường tùy ý / OMML).
      if (opaque.startsWith("new:")) {
        const code = n.getAttribute("data-tk-src") ?? "";
        const label = n.getAttribute("data-label") ?? "";
        let xml: string | null = null;
        try {
          xml = opaque.startsWith("new:eq:") ? newObjectOmml(code, aloneInParagraph(n)) : complexFieldXml(code, label);
        } catch {
          xml = null;
        }
        if (xml === null) out.push(textRun(ctx, label, s));
        else out.push(textRun(ctx, `${NEWOBJ_OPEN}${ctx.st.nonce}.${ctx.st.newObjs.push({ xml, label }) - 1}${NEWOBJ_CLOSE}`, s));
        continue;
      }
      if (opaque.startsWith("op:")) {
        const own = ctx.st.decisions && ctx.st.opPrefix !== null && opaque.startsWith(`op:${ctx.st.opPrefix}:`);
        out.push(new TextRun({ text: own ? `${OPAQUE_OPEN}${opaque}${OPAQUE_CLOSE}` : n.getAttribute("data-label") ?? "" }));
        continue;
      }
      // Một chú thích chỉ có một tham chiếu (bản sao dán thêm bỏ tham chiếu — Word không cho trùng).
      if (ctx.st.opaqueSeen.has(opaque)) continue;
      ctx.st.opaqueSeen.add(opaque);
      // Tham chiếu chú thích cuối trang… giữ chỗ; khi ghép vào gói gốc được thay bằng run gốc.
      // Trong vùng bị xóa/chèn (theo dõi thay đổi): run giữ chỗ cũng nằm trong w:del/w:ins như run gốc.
      const fnText = ctx.st.decisions ? `${OPAQUE_OPEN}${opaque}${OPAQUE_CLOSE}` : `[${n.getAttribute("data-label") ?? ""}]`;
      out.push(s.rev ? textRun(ctx, fnText, { rev: s.rev, superScript: !ctx.st.decisions } as RunStyle) : new TextRun({ text: fnText, superScript: !ctx.st.decisions }));
      continue;
    }
    if (BLOCK_TAGS.has(tag)) continue; // khối lồng xử lý ở cấp block
    const ns = styleFromElement(n, s);
    const review = ctx.st.review;
    const cids = commentIdsOf(review, n);
    if (cids.length) {
      for (const id of cids) if (review.firstEl.get(id) === n) for (const x of withReplies(review, id)) out.push(new CommentRangeStart(review.num.get(x)!));
    }
    const kids = inlines(n.childNodes, ns, ctx, pre);
    if (cids.length) {
      out.push(...kids);
      for (const id of cids)
        if (review.lastEl.get(id) === n)
          for (const x of withReplies(review, id)) {
            out.push(new CommentRangeEnd(review.num.get(x)!));
            out.push(new TextRun({ children: [new CommentReference(review.num.get(x)!)] }));
          }
      continue;
    }
    if (ns.link && ns.link !== s.link) {
      const runs = kids.filter((k) => k instanceof TextRun || k instanceof ImageRun || k instanceof PageBreak || k instanceof InsertedTextRun || k instanceof DeletedTextRun);
      if (runs.length) out.push(new ExternalHyperlink({ link: ns.link, children: runs }));
    } else {
      out.push(...kids);
    }
  }
  return out;
}

function commentIdsOf(review: ReviewState, el: HTMLElement): string[] {
  const v = el.getAttribute("data-comment-ids");
  if (!v) return [];
  return v.split(",").map((x) => x.trim()).filter((x) => review.num.has(x));
}

function withReplies(review: ReviewState, id: string): string[] {
  return [id, ...(review.replies.get(id) ?? [])];
}

function alignmentOf(el: HTMLElement): (typeof AlignmentType)[keyof typeof AlignmentType] | undefined {
  const a = (parseStyle(el)["text-align"] ?? el.getAttribute("align") ?? "").toLowerCase();
  switch (a) {
    case "center": return AlignmentType.CENTER;
    case "right": return AlignmentType.RIGHT;
    case "justify": return AlignmentType.JUSTIFIED;
    case "left": return AlignmentType.LEFT;
    default: return undefined;
  }
}

function headingOf(el: HTMLElement): IParagraphOptions["heading"] {
  const tag = tagOf(el);
  const cls = (el.getAttribute("class") ?? "").split(/\s+/);
  const ds = el.getAttribute("data-style");
  if (ds === "Title" || cls.includes("title")) return HeadingLevel.TITLE;
  switch (tag) {
    case "h1": return HeadingLevel.HEADING_1;
    case "h2": return HeadingLevel.HEADING_2;
    case "h3": return HeadingLevel.HEADING_3;
    case "h4": return HeadingLevel.HEADING_4;
    case "h5": return HeadingLevel.HEADING_5;
    case "h6": return HeadingLevel.HEADING_6;
    default: return undefined;
  }
}

function paragraphFrom(el: HTMLElement, children: ParagraphChild[], ctx: Ctx, extra: Partial<IParagraphOptions> = {}): Paragraph {
  const st = parseStyle(el);
  const ml = cssLengthToTwips(st["margin-left"] ?? st["padding-left"]);
  const ti = cssLengthToTwips(st["text-indent"]);
  const quoteIndent = ctx.blockquote * 567;
  const left = (ml ?? 0) + quoteIndent;
  const cls = (el.getAttribute("class") ?? "").split(/\s+/);
  const isSubtitle = el.getAttribute("data-style") === "Subtitle" || cls.includes("subtitle");
  const mk = markerFor(ctx, el);
  return new Paragraph({
    children: children.length ? [...mk, ...children] : [...mk, new TextRun("")],
    heading: headingOf(el),
    style: isSubtitle ? "Subtitle" : undefined,
    alignment: alignmentOf(el),
    indent: left || ti ? { left: left || undefined, firstLine: ti && ti > 0 ? ti : undefined, hanging: ti && ti < 0 ? -ti : undefined } : undefined,
    border: ctx.blockquote ? { left: { style: BorderStyle.SINGLE, size: 12, color: "BBBBBB", space: 8 } } : undefined,
    ...extra,
  });
}

function hasBlockDescendant(el: HTMLElement): boolean {
  return el.childNodes.some((c) => isElement(c) && (BLOCK_TAGS.has(tagOf(c)) || hasBlockDescendant(c)));
}

/** Chuyển danh sách node thành các khối Paragraph/Table. */
function blocks(nodes: Node[], ctx: Ctx, base: RunStyle = {}): (Paragraph | Table)[] {
  const out: (Paragraph | Table)[] = [];
  let pendingInline: Node[] = [];
  const flush = () => {
    const meaningful = pendingInline.some((n) => (n.nodeType === NodeType.TEXT_NODE ? decodeText(n).trim() !== "" : true));
    if (meaningful) {
      const kids = inlines(pendingInline, base, ctx);
      if (kids.length) out.push(new Paragraph({ children: kids, indent: ctx.blockquote ? { left: ctx.blockquote * 567 } : undefined }));
    }
    pendingInline = [];
  };
  for (const n of nodes) {
    if (isElement(n) && !BLOCK_TAGS.has(tagOf(n)) && hasBlockDescendant(n)) {
      // Phần tử nội dòng (span/a/strong…) bọc khối: xử lý như khối để không mất nội dung.
      flush();
      out.push(...blocks(n.childNodes, ctx, styleFromElement(n, base)));
      continue;
    }
    if (!isElement(n) || !BLOCK_TAGS.has(tagOf(n))) {
      pendingInline.push(n);
      continue;
    }
    flush();
    const el = n;
    // Chữ hộp văn bản (chỉ đọc): nội dung thật nằm trong đoạn chứa hộp văn bản, không xuất lại.
    if (el.getAttribute("data-tk-locked") !== undefined) continue;
    const tag = tagOf(el);
    const s = styleFromElement(el, base);
    const pst = parseStyle(el);
    if (el.getAttribute("data-page-break") !== undefined || pst["page-break-before"] === "always" || pst["break-before"] === "page") {
      out.push(new Paragraph({ children: [new PageBreak()] }));
      if (el.getAttribute("data-page-break") !== undefined) continue;
    }
    if (el.getAttribute("data-toc") !== undefined) {
      let entries: { level: number; text: string }[] = [];
      try {
        entries = JSON.parse(el.getAttribute("data-entries") ?? "[]");
      } catch {
        entries = [];
      }
      const k = ctx.st.review.tocs.push(Array.isArray(entries) ? entries.filter((e) => e && typeof e.text === "string") : []) - 1;
      out.push(new Paragraph({ children: [new TextRun(TOC_MARK(k))] }));
      continue;
    }
    switch (tag) {
      case "p":
      case "h1":
      case "h2":
      case "h3":
      case "h4":
      case "h5":
      case "h6":
      case "figcaption": {
        if (hasBlockDescendant(el)) {
          out.push(...blocks(el.childNodes, ctx, s));
          break;
        }
        out.push(paragraphFrom(el, inlines(el.childNodes, s, ctx), ctx));
        break;
      }
      case "pre": {
        const codeStyle: RunStyle = { ...s, font: "Courier New", size: s.size ?? 20 };
        // Mỗi dòng một đoạn style "Code": mammoth ghép lại thành một <pre> khi mở lại.
        const raw = el.textContent.replace(/\r\n?/g, "\n").replace(/\n$/, "");
        const dec = ctx.st.decisions?.get(el);
        raw.split("\n").forEach((line, li) => {
          // Khối mã gộp nhiều đoạn gốc: chưa đổi → dòng đầu mang mọi mã, các dòng sau bị bỏ khi ghép.
          // Đã sửa → dòng thứ k gộp với đoạn gốc thứ k (giữ style Code, khoảng cách…).
          const mk = !dec ? [] : dec.unchanged ? [markerRun(li === 0 ? dec : { ...dec, ids: [], drop: true })] : dec.ids[li] ? [markerRun({ ...dec, ids: [dec.ids[li]], unchanged: false, tagMatch: true })] : [];
          out.push(new Paragraph({ style: "Code", children: [...mk, textRun(ctx, line, codeStyle)], shading: { type: ShadingType.CLEAR, fill: "F3F3F3", color: "auto" }, indent: ctx.blockquote ? { left: ctx.blockquote * 567 } : undefined }));
        });
        break;
      }
      case "blockquote":
        out.push(...blocks(el.childNodes, { ...ctx, blockquote: ctx.blockquote + 1 }, s));
        break;
      case "hr":
        out.push(new Paragraph({ children: [], border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: "999999", space: 1 } } }));
        break;
      case "ul":
      case "ol": {
        const startAttr = Number(el.getAttribute("start") ?? "1");
        const start = Number.isInteger(startAttr) && startAttr > 0 && startAttr < 32768 ? startAttr : 1;
        let ref = tag === "ol" ? "tk-number" : "tk-bullet";
        if (tag === "ol" && start !== 1) {
          ref = `tk-number-s${start}`;
          ctx.st.usedStarts.add(start);
        }
        const instance = tag === "ol" ? ++ctx.st.instanceCounter : 0;
        const level = ctx.listRef === null ? 0 : ctx.listDepth + 1;
        for (const li of el.childNodes) {
          if (!isElement(li)) continue;
          if (tagOf(li) !== "li") {
            out.push(...blocks([li], ctx, s));
            continue;
          }
          out.push(...listItem(li, { ...ctx, listDepth: Math.min(level, 8), listRef: ref, listInstance: instance }, s));
        }
        break;
      }
      case "li":
        out.push(...listItem(el, { ...ctx, listRef: ctx.listRef ?? "tk-bullet", listDepth: ctx.listDepth }, s));
        break;
      case "table": {
        const t = tableFrom(el, ctx, s);
        if (t) {
          out.push(t);
          // Word cần đoạn sau bảng để có thể gõ tiếp; giữ tài liệu hợp lệ.
        }
        break;
      }
      case "tr":
      case "thead":
      case "tbody":
      case "tfoot":
        out.push(...blocks(el.childNodes, ctx, s));
        break;
      default:
        // div, section, figure, body…
        if (hasBlockDescendant(el)) out.push(...blocks(el.childNodes, ctx, s));
        else {
          const kids = inlines(el.childNodes, s, ctx);
          if (kids.length) out.push(paragraphFrom(el, kids, ctx));
        }
    }
  }
  flush();
  return out;
}

function listItem(li: HTMLElement, ctx: Ctx, s: RunStyle): (Paragraph | Table)[] {
  const out: (Paragraph | Table)[] = [];
  const numbering = { reference: ctx.listRef!, level: ctx.listDepth, instance: ctx.listRef?.startsWith("tk-number") ? ctx.listInstance : undefined };
  let first = true;
  let inlineBuf: Node[] = [];
  // Task item của Tiptap (data-type/data-checked) hoặc của markdown-it-task-lists (class task-list-item + ô checkbox).
  const mdTask = (li.getAttribute("class") ?? "").split(/\s+/).includes("task-list-item");
  const box = mdTask ? li.querySelector('input[type="checkbox"]') : null;
  const isTask = li.getAttribute("data-type") === "taskItem" || li.getAttribute("data-checked") !== undefined || mdTask;
  const checked = li.getAttribute("data-checked") !== undefined ? li.getAttribute("data-checked") === "true" : !!box && box.getAttribute("checked") !== undefined;
  const emit = (el: HTMLElement | null, kids: ParagraphChild[]) => {
    // markdown-it luôn để một dấu cách sau ô checkbox → không thêm cách thứ hai.
    if (isTask && first) kids.unshift(textRun(ctx, (checked ? "☑" : "☐") + (mdTask ? "" : " "), s));
    const own = markerFor(ctx, el);
    kids.unshift(...(own.length ? own : first ? markerFor(ctx, li) : []));
    if (first) {
      out.push(new Paragraph({ children: kids.length ? kids : [new TextRun("")], numbering, alignment: el ? alignmentOf(el) : undefined }));
      first = false;
    } else {
      out.push(new Paragraph({ children: kids, indent: { left: 720 * (ctx.listDepth + 1) } }));
    }
  };
  const flushInline = () => {
    if (inlineBuf.some((n) => n.nodeType !== NodeType.TEXT_NODE || decodeText(n).trim())) emit(null, inlines(inlineBuf, s, ctx));
    inlineBuf = [];
  };
  for (const c of li.childNodes) {
    const tag = tagOf(c);
    if (tag === "ul" || tag === "ol") {
      flushInline();
      if (first) emit(null, []);
      out.push(...blocks([c], ctx, s));
    } else if (tag === "label") {
      // Tiptap: <label> chỉ chứa checkbox (chữ nằm trong <div> kế bên) → bỏ. markdown-it: chữ nằm ngay trong <label>
      // (<label><input type=checkbox> Việc…</label>) → giữ như nội dung nội dòng (ô checkbox không sinh run).
      if (decodeText(c as HTMLElement).trim()) inlineBuf.push(...(c as HTMLElement).childNodes);
    } else if (tag === "p" || /^h[1-6]$/.test(tag) || tag === "div") {
      flushInline();
      const el = c as HTMLElement;
      if (hasBlockDescendant(el)) {
        // div bao (task item của Tiptap)
        for (const cc of el.childNodes) {
          const t2 = tagOf(cc);
          if (t2 === "ul" || t2 === "ol") out.push(...blocks([cc], ctx, s));
          else if (isElement(cc)) emit(cc, inlines(cc.childNodes, styleFromElement(cc, s), ctx));
          else if (decodeText(cc).trim()) emit(null, inlines([cc], s, ctx));
        }
      } else emit(el, inlines(el.childNodes, styleFromElement(el, s), ctx));
    } else if (tag === "table") {
      flushInline();
      const t = tableFrom(c as HTMLElement, ctx, s);
      if (t) out.push(t);
    } else {
      inlineBuf.push(c);
    }
  }
  flushInline();
  if (first) emit(null, []);
  return out;
}

function tableFrom(el: HTMLElement, ctx: Ctx, s: RunStyle): Table | null {
  const rows: HTMLElement[] = [];
  const collect = (n: HTMLElement) => {
    for (const c of n.childNodes) {
      if (!isElement(c)) continue;
      const t = tagOf(c);
      if (t === "tr") rows.push(c);
      else if (t === "thead" || t === "tbody" || t === "tfoot") collect(c);
    }
  };
  collect(el);
  if (!rows.length) return null;
  const tdec = ctx.st.decisions?.get(el);
  let marked = !(tdec && tdec.table);
  const border = { style: BorderStyle.SINGLE, size: 4, color: "808080" };
  const borders = { top: border, bottom: border, left: border, right: border, insideHorizontal: border, insideVertical: border };
  const trs = rows
    .map((tr, ri) => {
      const cells = tr.childNodes.filter((c): c is HTMLElement => isElement(c) && (tagOf(c) === "td" || tagOf(c) === "th"));
      if (!cells.length) return null;
      return new TableRow({
        // Chỉ đặt khi true: docx ghi <w:tblHeader w:val="false"/> và mammoth coi là hàng tiêu đề.
        tableHeader: ri === 0 && cells.every((c) => tagOf(c) === "th") ? true : undefined,
        children: cells.map((td) => {
          const header = tagOf(td) === "th";
          const cs = styleFromElement(td, s);
          let kids = hasBlockDescendant(td) ? blocks(td.childNodes, { ...ctx, listRef: null, listDepth: 0, blockquote: 0 }, cs) : [];
          if (!hasBlockDescendant(td)) {
            const inl = inlines(td.childNodes, cs, ctx);
            kids = [new Paragraph({ children: inl, alignment: alignmentOf(td) })];
          }
          if (!kids.length || !(kids[kids.length - 1] instanceof Paragraph)) kids.push(new Paragraph({ children: [] }));
          if (!marked && tdec) {
            // Dấu bảng: một đoạn riêng ở đầu ô đầu tiên (gỡ khi ghép vào gói gốc).
            kids.unshift(new Paragraph({ children: [markerRun(tdec)] }));
            marked = true;
          }
          const bg = cssColorToHex(parseStyle(td)["background-color"]);
          return new TableCell({
            children: kids,
            columnSpan: Number(td.getAttribute("colspan")) > 1 ? Number(td.getAttribute("colspan")) : undefined,
            rowSpan: Number(td.getAttribute("rowspan")) > 1 ? Number(td.getAttribute("rowspan")) : undefined,
            shading: bg ? { type: ShadingType.CLEAR, fill: bg, color: "auto" } : header ? { type: ShadingType.CLEAR, fill: "F2F2F2", color: "auto" } : undefined,
          });
        }),
      });
    })
    .filter((r): r is TableRow => !!r);
  if (!trs.length) return null;
  return new Table({ rows: trs, width: { size: 100, type: WidthType.PERCENTAGE }, borders });
}

function levels(kind: "bullet" | "number", start = 1) {
  const bullets = ["•", "◦", "▪", "•", "◦", "▪", "•", "◦", "▪"];
  const formats = [LevelFormat.DECIMAL, LevelFormat.LOWER_LETTER, LevelFormat.LOWER_ROMAN, LevelFormat.DECIMAL, LevelFormat.LOWER_LETTER, LevelFormat.LOWER_ROMAN, LevelFormat.DECIMAL, LevelFormat.LOWER_LETTER, LevelFormat.LOWER_ROMAN];
  return Array.from({ length: 9 }, (_, level) => ({
    level,
    format: kind === "bullet" ? LevelFormat.BULLET : formats[level],
    text: kind === "bullet" ? bullets[level] : `%${level + 1}.`,
    alignment: AlignmentType.LEFT,
    start: level === 0 ? start : 1,
    style: { paragraph: { indent: { left: 720 * (level + 1), hanging: 360 } } },
  }));
}

/** HTML (từ Tiptap hoặc nguồn khác) → DOCX. Chạy được trong Node và trình duyệt. */
export async function exportDocx(html: string, opts: ExportOptions = {}): Promise<Uint8Array> {
  const root = parse(html, { comment: false, blockTextElements: { script: false, style: false } });
  const body = root.querySelector("body") ?? root;
  const size = PAGE_SIZES[opts.pageSize ?? "A4"] ?? PAGE_SIZES.A4;
  const margins = opts.margins ?? DEFAULT_MARGINS;
  const pageWidth = opts.landscape ? size.height : size.width;
  const contentWidthPx = Math.max(100, Math.round((pageWidth - margins.left - margins.right) / 15));
  const source = opts.source && opts.snapshot ? opts.source : undefined;
  let srcDocXml = "";
  let srcCommentMax = -1;
  if (source) {
    const z = await JSZip.loadAsync(source.bytes);
    srcDocXml = (await z.file("word/document.xml")?.async("string")) ?? "";
    const cx = (await z.file("word/comments.xml")?.async("string")) ?? "";
    srcCommentMax = Math.max(-1, ...[...cx.matchAll(/<w:comment\b[^>]*w:id="(\d+)"/g)].map((m) => Number(m[1])));
  }
  const review = prepareReview(body, opts.comments ?? [], !!source, srcCommentMax);
  if (source) review.revCounter = maxAnnotationId(srcDocXml) + 1;
  const st: DocState = { review, usedStarts: new Set(), opaqueSeen: new Set(), opPrefix: source?.prefix ?? null, instanceCounter: 0, trackedImgs: [], decisions: source ? decideBlocks(body, source.prefix, opts.snapshot!) : null, vectorImgs: [], vectorSeen: new Map(), newObjs: [], nonce: saveNonce() };
  const ctx: Ctx = { listDepth: 0, listRef: null, listInstance: 0, blockquote: 0, contentWidthPx, st };
  let children = blocks(body.childNodes, ctx);
  if (!children.length || !(children[children.length - 1] instanceof Paragraph)) children = [...children, new Paragraph({ children: [] })];
  const font = opts.font ?? DEFAULT_FONT;
  const sz = Math.round((opts.fontSizePt ?? DEFAULT_FONT_PT) * 2);
  const heading = (pt: number, extra: Record<string, unknown> = {}) => ({ run: { font, size: pt * 2, bold: true, color: "000000", ...extra }, paragraph: { spacing: { before: 240, after: 120 } } });
  const commentList = (opts.comments ?? []).filter((c) => review.num.has(c.id));
  const doc = new Document({
    creator: "TAKI Office Việt",
    title: opts.title,
    comments: commentList.length
      ? {
          children: commentList.map((c) => ({
            id: review.num.get(c.id)!,
            author: c.author || "Không rõ",
            initials: c.initials || undefined,
            date: new Date(Number.isFinite(Date.parse(c.date)) ? c.date : Date.now()),
            children: (c.text || " ").split(/\n/).map((line) => new Paragraph({ children: [new TextRun(stripXmlInvalid(line))] })),
          })),
        }
      : undefined,
    styles: {
      default: {
        document: { run: { font, size: sz }, paragraph: { spacing: { after: 120, line: 288 } } },
        title: { run: { font, size: 40, bold: true, color: "000000" }, paragraph: { alignment: AlignmentType.CENTER, spacing: { after: 240 } } },
        heading1: heading(18),
        heading2: heading(15),
        heading3: heading(14, { italics: false }),
        heading4: heading(13, { italics: true }),
        heading5: heading(13),
        heading6: heading(13, { bold: false, italics: true }),
        hyperlink: { run: { color: "0563C1", underline: {} } },
      },
      paragraphStyles: [
        { id: "Code", name: "Code", basedOn: "Normal", run: { font: "Courier New", size: 20 }, paragraph: { spacing: { after: 0, line: 240 } } },
        { id: "Quote", name: "Quote", basedOn: "Normal", run: { italics: true, color: "444444" }, paragraph: { indent: { left: 567 } } },
        { id: "Subtitle", name: "Subtitle", basedOn: "Normal", next: "Normal", run: { font, size: 28, italics: true, color: "444444" }, paragraph: { alignment: AlignmentType.CENTER, spacing: { after: 200 } } },
      ],
    },
    numbering: {
      config: [
        { reference: "tk-bullet", levels: levels("bullet") },
        { reference: "tk-number", levels: levels("number") },
        ...[...st.usedStarts].map((n) => ({ reference: `tk-number-s${n}`, levels: levels("number", n) })),
      ],
    },
    sections: [
      {
        properties: {
          page: {
            size: { width: size.width, height: size.height, orientation: opts.landscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT },
            margin: { top: margins.top, right: margins.right, bottom: margins.bottom, left: margins.left },
          },
        },
        children,
      },
    ],
  });
  const b64 = await Packer.toBase64String(doc);
  const bytes = base64ToBytes(b64);
  const needToc = review.tocs.length > 0;
  const needExt = commentList.some((c) => c.parentId || c.done);
  const done =
    !needToc && !needExt && !st.trackedImgs.length && !st.vectorImgs.length && !st.newObjs.length
      ? bytes
      : await postProcess(bytes, { tocs: review.tocs, comments: needExt ? commentList : [], num: review.num, imgs: st.trackedImgs, vectors: st.vectorImgs, newObjs: st.newObjs, nonce: st.nonce });
  const merged = source
    ? await mergeIntoSource(done, source, { page: { pageSize: opts.pageSize ?? "A4", landscape: !!opts.landscape, margins }, comments: (opts.comments ?? []).map((c) => c.id), ...(opts.opaqueEdits ? { opaqueEdits: opts.opaqueEdits } : {}) })
    : done;
  const noted = source && opts.footnoteEdits ? await applyFootnoteEdits(merged, opts.footnoteEdits) : merged;
  const final = opts.headerFooter && hasChanges(opts.headerFooter) ? await applyHeaderFooter(noted, opts.headerFooter) : noted;
  // Không bao giờ ghi tệp có phần XML hỏng: lỗi ở đây làm thao tác lưu thất bại, tệp gốc không bị đụng.
  if (source || (opts.headerFooter && hasChanges(opts.headerFooter))) await assertWellFormedPackage(final);
  return final;
}

/** Chuẩn bị phạm vi nhận xét: phần tử đầu/cuối theo thứ tự tài liệu cho mỗi id; trả lời gắn vào phạm vi của nhận xét gốc. */
function prepareReview(body: HTMLElement, comments: CommentInfo[], keepIds = false, reservedMax = -1): ReviewState {
  const st: ReviewState = { firstEl: new Map(), lastEl: new Map(), num: new Map(), replies: new Map(), revCounter: 0, tocs: [] };
  const known = new Set(comments.map((c) => c.id));
  // Phạm vi = đoạn chữ LIỀN NHAU đầu tiên mang mã nhận xét. Bản sao dán ở chỗ khác (cùng mã) không mở/đóng phạm vi
  // lần nữa — tránh commentRangeEnd/commentReference trùng (Word báo nội dung không đọc được).
  const state = new Map<string, "in" | "after">();
  const idsOf = (el: HTMLElement) => (el.getAttribute("data-comment-ids") ?? "").split(",").map((x) => x.trim()).filter((x) => known.has(x));
  const walk = (node: HTMLElement, active: Map<string, HTMLElement>) => {
    for (const c of node.childNodes) {
      if (c.nodeType === NodeType.TEXT_NODE) {
        if (!c.rawText.trim()) continue;
        for (const [id, el] of active) {
          const s0 = state.get(id);
          if (s0 === undefined) {
            state.set(id, "in");
            st.firstEl.set(id, el);
          }
          if (state.get(id) === "in") st.lastEl.set(id, el);
        }
        for (const [id, s0] of state) if (s0 === "in" && !active.has(id)) state.set(id, "after");
        continue;
      }
      if (c.nodeType !== NodeType.ELEMENT_NODE) continue;
      const el = c as HTMLElement;
      const own = idsOf(el);
      if (!own.length) {
        walk(el, active);
        continue;
      }
      const next = new Map(active);
      for (const id of own) if (!next.has(id)) next.set(id, el);
      walk(el, next);
    }
  };
  walk(body, new Map());
  // Phạm vi chỉ có phần tử rỗng (không chữ): vẫn giữ (nhận xét trên ảnh…).
  for (const el of body.querySelectorAll("[data-comment-ids]")) {
    for (const id of idsOf(el)) {
      if (state.has(id)) continue;
      if (!st.firstEl.has(id)) st.firstEl.set(id, el);
      st.lastEl.set(id, el);
    }
  }
  // Lưu đè vào gói gốc: giữ số nhận xét gốc (đoạn chưa đổi vẫn tham chiếu số cũ); nhận xét mới lấy số sau cùng.
  const numeric = keepIds ? comments.filter((c) => /^\d+$/.test(c.id)).map((c) => Number(c.id)) : [];
  // Số mới không trùng nhận xét gốc nào (kể cả nhận xét trong header/footer mà trình soạn không thấy).
  let n = keepIds ? Math.max(-1, reservedMax, ...numeric) + 1 : 0;
  const taken = new Set<number>();
  const numFor = (c: CommentInfo) => {
    if (keepIds && /^\d+$/.test(c.id) && !taken.has(Number(c.id))) {
      taken.add(Number(c.id));
      return Number(c.id);
    }
    return n++;
  };
  for (const c of comments) {
    const root = c.parentId && st.firstEl.has(c.parentId) ? c.parentId : null;
    if (root) {
      st.num.set(c.id, numFor(c));
      st.replies.set(root, [...(st.replies.get(root) ?? []), c.id]);
    } else if (st.firstEl.has(c.id)) st.num.set(c.id, numFor(c));
  }
  return st;
}

/** Phần tử là nội dung duy nhất của đoạn (công thức đứng riêng → dạng khối m:oMathPara). */
function aloneInParagraph(el: HTMLElement): boolean {
  const p = el.parentNode as HTMLElement | null;
  if (!p || !isElement(p) || !/^(p|h[1-6])$/.test(tagOf(p))) return false;
  return p.childNodes.every((c) => c === el || (c.nodeType === NodeType.TEXT_NODE && !decodeText(c).trim()) || (isElement(c) && tagOf(c) === "br"));
}

/** PNG đánh dấu → siêu tệp EMF/WMF gốc: đổi tên phần media, đích quan hệ và khai báo kiểu nội dung. */
async function restoreVectorMedia(zip: JSZip, vectors: { kind: VectorKind; bytes: Uint8Array }[]): Promise<void> {
  const renamed = new Map<string, string>();
  const used = new Set<VectorKind>();
  for (const name of Object.keys(zip.files).filter((n) => /^word\/media\/[^/]+\.png$/i.test(n))) {
    const b = await zip.file(name)!.async("uint8array");
    const v = vectors[vectorMarkerIndex(b)];
    if (!v) continue;
    const next = name.replace(/\.png$/i, `.${v.kind}`);
    zip.remove(name);
    zip.file(next, v.bytes);
    renamed.set(name.slice("word/".length), next.slice("word/".length));
    used.add(v.kind);
  }
  if (!renamed.size) return;
  for (const relsPath of Object.keys(zip.files).filter((n) => /^word\/_rels\/[^/]+\.rels$/.test(n))) {
    const rels = (await zip.file(relsPath)!.async("string")) as string;
    const next = rels.replace(/(Target=")(?:\/word\/)?([^"]+)(")/g, (m, a: string, t: string, z: string) => (renamed.has(t) ? `${a}${renamed.get(t)}${z}` : m));
    if (next !== rels) zip.file(relsPath, next);
  }
  let ct = (await zip.file("[Content_Types].xml")?.async("string")) ?? "";
  for (const k of used) ct = addContentTypeDefault(ct, k, `image/x-${k}`);
  zip.file("[Content_Types].xml", ct);
}

/** Hậu xử lý gói: chèn trường Mục lục (TOC) có nội dung lưu sẵn; commentsExtended cho trả lời/đã giải quyết. */
async function postProcess(
  bytes: Uint8Array,
  p: { tocs: { level: number; text: string }[][]; comments: CommentInfo[]; num: Map<string, number>; imgs: DocState["trackedImgs"]; vectors?: DocState["vectorImgs"]; newObjs?: DocState["newObjs"]; nonce?: string },
): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  if (p.newObjs?.length) {
    // Run đánh dấu → XML trường/công thức. Định dạng của run (đậm, cỡ chữ…) áp cho các run của trường.
    let xml = (await zip.file("word/document.xml")!.async("string")) as string;
    const mark = `${NEWOBJ_OPEN}${p.nonce ?? ""}\\.(\\d+)${NEWOBJ_CLOSE}`;
    const run = `<w:r(?:\\s[^>]*)?>((?:(?!</w:r>)[\\s\\S])*?)${mark}(?:(?!</w:r>)[\\s\\S])*?</w:r>`;
    const objs = p.newObjs;
    const rPrOf = (head: string) => /<w:rPr>[\s\S]*?<\/w:rPr>/.exec(head)?.[0] ?? "";
    // Trong thay đổi được theo dõi: trường → các run nằm trong <w:ins>/<w:del> (bị xóa thì w:delInstrText/w:delText);
    // công thức (OMML không đặt được trong w:ins/w:del ở cấp này): chèn → công thức thường; xóa → chữ hiển thị bị xóa.
    xml = xml.replace(new RegExp(`<(w:ins|w:del)(\\s[^>]*)?>\\s*${run}\\s*</\\1>`, "g"), (all, tag: string, attrs: string | undefined, head: string, k: string) => {
      const obj = objs[Number(k)];
      if (!obj) return all;
      if (obj.xml.startsWith("<m:")) return tag === "w:ins" ? obj.xml : all.replace(new RegExp(mark), escapeXml(obj.label));
      let runs = obj.xml.split("<w:r>").join(`<w:r>${rPrOf(head)}`);
      if (tag === "w:del")
        runs = runs
          .replace(/<w:instrText\b/g, "<w:delInstrText")
          .replace(/<\/w:instrText>/g, "</w:delInstrText>")
          .replace(/<w:t( |>)/g, "<w:delText$1")
          .replace(/<\/w:t>/g, "</w:delText>");
      return `<${tag}${attrs ?? ""}>${runs}</${tag}>`;
    });
    xml = xml.replace(new RegExp(run, "g"), (all, head: string, k: string) => {
      const obj = objs[Number(k)];
      if (!obj) return all;
      return obj.xml.startsWith("<m:") ? obj.xml : obj.xml.split("<w:r>").join(`<w:r>${rPrOf(head)}`);
    });
    zip.file("word/document.xml", xml);
  }
  if (p.vectors?.length) await restoreVectorMedia(zip, p.vectors);
  if (p.imgs.length) {
    // Run chứa ảnh có thay đổi: bọc <w:del>/<w:ins> (hợp lệ theo OOXML) và trả lại tên ảnh thật.
    let xml = (await zip.file("word/document.xml")!.async("string")) as string;
    xml = xml.replace(/<w:r(?:\s[^>]*)?>(?:(?!<\/w:r>)[\s\S])*?__takiTrkImg(\d+)__(?:(?!<\/w:r>)[\s\S])*?<\/w:r>/g, (run, k: string) => {
      const t = p.imgs[Number(k)];
      if (!t) return run;
      const fixed = run.split(`__takiTrkImg${k}__`).join(escapeXml(t.name));
      const tag = t.kind === "del" ? "w:del" : "w:ins";
      return `<${tag} w:id="${t.id}" w:author="${escapeXml(t.author)}" w:date="${t.date}">${fixed}</${tag}>`;
    });
    zip.file("word/document.xml", xml);
  }
  if (p.tocs.length) {
    let xml = (await zip.file("word/document.xml")!.async("string")) as string;
    p.tocs.forEach((entries, k) => {
      const re = new RegExp(`<w:p\\b(?:(?!<w:p\\b)[\\s\\S])*?\uE000TOC${k}\uE001[\\s\\S]*?</w:p>`);
      // Hàm thay thế: tránh $', $&, $` trong tiêu đề bị hiểu là mẫu đặc biệt của String.replace.
      xml = xml.replace(re, () => tocXml(entries));
    });
    zip.file("word/document.xml", xml);
  }
  if (p.comments.length) {
    let cx = (await zip.file("word/comments.xml")?.async("string")) ?? "";
    const paraIds = new Map<string, string>();
    p.comments.forEach((c, i) => {
      const pid = (0x10000000 + i * 7919).toString(16).toUpperCase().padStart(8, "0");
      paraIds.set(c.id, pid);
    });
    const byNum = new Map<number, CommentInfo>();
    for (const c of p.comments) byNum.set(p.num.get(c.id)!, c);
    cx = cx.replace(/<w:comment\b([^>]*)>([\s\S]*?)<\/w:comment>/g, (m, a: string, inner: string) => {
      const num = Number(/w:id="(\d+)"/.exec(a)?.[1]);
      const c = byNum.get(num);
      if (!c) return m;
      const pid = paraIds.get(c.id)!;
      const idx = inner.lastIndexOf("<w:p>") >= 0 ? inner.lastIndexOf("<w:p>") : inner.lastIndexOf("<w:p ");
      if (idx < 0) return m;
      const patched = inner.slice(0, idx) + inner.slice(idx).replace(/^<w:p\b/, `<w:p w14:paraId="${pid}" w14:textId="${pid}"`);
      return `<w:comment${a}>${patched}</w:comment>`;
    });
    if (!/xmlns:w14=/.test(cx)) cx = cx.replace(/<w:comments\b/, '<w:comments xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"');
    zip.file("word/comments.xml", cx);
    const ex = p.comments
      .map((c) => {
        const parent = c.parentId ? paraIds.get(c.parentId) : undefined;
        return `<w15:commentEx w15:paraId="${paraIds.get(c.id)}"${parent ? ` w15:paraIdParent="${parent}"` : ""} w15:done="${c.done ? 1 : 0}"/>`;
      })
      .join("");
    zip.file(
      "word/commentsExtended.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w15:commentsEx xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" mc:Ignorable="w15">${ex}</w15:commentsEx>`,
    );
    const relsPath = "word/_rels/document.xml.rels";
    let rels = (await zip.file(relsPath)!.async("string")) as string;
    if (!rels.includes("commentsExtended.xml"))
      rels = rels.replace("</Relationships>", '<Relationship Id="rIdTakiCx" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/></Relationships>');
    zip.file(relsPath, rels);
    let ct = (await zip.file("[Content_Types].xml")!.async("string")) as string;
    if (!ct.includes("/word/commentsExtended.xml"))
      ct = ct.replace("</Types>", '<Override PartName="/word/commentsExtended.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"/></Types>');
    zip.file("[Content_Types].xml", ct);
  }
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

/** Trường TOC phức hợp với kết quả lưu sẵn (Word/LibreOffice hiển thị ngay; "Cập nhật trường" để có số trang). */
export function tocXml(entries: { level: number; text: string }[]): string {
  const title = `<w:p><w:pPr><w:spacing w:before="120" w:after="120"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="28"/></w:rPr><w:t xml:space="preserve">Mục lục</w:t></w:r></w:p>`;
  const list = entries.length ? entries : [{ level: 1, text: "(Chưa có đề mục)" }];
  const paras = list.map((e, i) => {
    const lvl = Math.min(3, Math.max(1, e.level || 1));
    const begin =
      i === 0
        ? `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>`
        : "";
    const end = i === list.length - 1 ? `<w:r><w:fldChar w:fldCharType="end"/></w:r>` : "";
    return `<w:p><w:pPr><w:pStyle w:val="TOC${lvl}"/><w:ind w:left="${(lvl - 1) * 360}"/><w:spacing w:after="60"/></w:pPr>${begin}<w:r><w:t xml:space="preserve">${escapeXml(stripXmlInvalid(e.text))}</w:t></w:r>${end}</w:p>`;
  });
  return title + paras.join("");
}

export { bytesToBase64 };
