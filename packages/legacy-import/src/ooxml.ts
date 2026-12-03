/**
 * Bộ ghi OOXML từ mô hình trung gian — dùng thư viện đã có trong dự án (docx, ExcelJS, pptxgenjs).
 * Mọi chữ đi qua cleanText; số không hữu hạn bị bỏ; vùng gộp/ô gộp bị kẹp trong giới hạn Excel/Word
 * và một ngân sách diện tích (chống tệp nguồn khai báo vùng gộp khổng lồ làm cạn bộ nhớ).
 */
import { randomBytes } from "node:crypto";
import { AlignmentType, CommentRangeEnd, CommentRangeStart, CommentReference, Document, ExternalHyperlink, HorizontalPositionRelativeFrom, TextWrappingSide, TextWrappingType, VerticalPositionRelativeFrom, Footer, FootnoteReferenceRun, Header, HeadingLevel, ImageRun, LevelFormat, LineRuleType, Packer, PageNumber, PageOrientation, Paragraph, SectionType, ShadingType, Tab, Table, TableCell, TableRow, TextRun, WidthType, type ParagraphChild } from "docx";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import PptxGenJS from "pptxgenjs";
import type { Deck, DocSection, SlideBox, HeaderSet, ImageRun as ModelImage, Para, Run, ShapeRun, Sheet, TextDoc, Workbook } from "./model";
import { slideFooters } from "./pptxpost";
import { injectDrawings, linkPartImages, renumberDocPr } from "./docxpost";
import { cleanText, finite } from "./sanitize";
import { quoteSheet } from "./xls";

const HEADINGS = [HeadingLevel.HEADING_1, HeadingLevel.HEADING_2, HeadingLevel.HEADING_3, HeadingLevel.HEADING_4, HeadingLevel.HEADING_5, HeadingLevel.HEADING_6];
const ALIGN = { left: AlignmentType.LEFT, center: AlignmentType.CENTER, right: AlignmentType.RIGHT, justify: AlignmentType.JUSTIFIED } as const;

/** Giới hạn Excel. */
const XL_ROWS = 1_048_576;
const XL_COLS = 16_384;
/** Tổng diện tích (số ô) của mọi vùng gộp trong một sổ — ExcelJS cấp phát từng ô trong vùng gộp. */
const MERGE_AREA_BUDGET = 250_000;
const MAX_MERGES = 100_000;
/** Word: tối đa 63 cột. */
const WORD_MAX_COLS = 63;
/** Ô nối tiếp do rowSpan sinh ra (thư viện docx chèn một ô vMerge vào MỖI hàng bên dưới) — ngân sách mỗi bảng. */
const ROWSPAN_CELL_BUDGET = 20_000;
/** Kích thước tối đa của tệp OOXML tạo ra. */
export const MAX_OUTPUT_BYTES = 256 * 1024 * 1024;

function assertOutputSize(n: number) {
  if (n > MAX_OUTPUT_BYTES) throw new Error("outputTooLarge");
}

const hexColor = (c: string | undefined) => (c && /^[0-9A-F]{6}$/i.test(c) ? c : undefined);

function textRuns(r: Run): TextRun[] {
  const lines = cleanText(r.text).replace(/\r\n?/g, "\n").split("\n");
  return lines.map((line, i) => {
    const parts: (string | Tab)[] = [];
    line.split("\t").forEach((seg, j) => {
      if (j > 0) parts.push(new Tab());
      if (seg) parts.push(seg);
    });
    const size = finite(r.sizePt);
    return new TextRun({
      children: parts,
      break: i > 0 ? 1 : undefined,
      bold: r.bold,
      italics: r.italic,
      underline: r.underline ? {} : undefined,
      strike: r.strike,
      color: hexColor(r.color),
      size: size && size > 0 && size < 1639 ? Math.round(size * 2) : undefined,
      font: r.font ? cleanText(r.font).slice(0, 31) || undefined : undefined,
    });
  });
}

// ---------------- Siêu tệp EMF/WMF ----------------
// docx/pptxgenjs không nhận EMF/WMF: ghi ảnh PNG giữ chỗ 1×1 mang mã định danh (khối tEXt "takiMF"), rồi thay bằng
// siêu tệp thật trong gói (đổi đuôi phần ảnh, đích quan hệ và khai báo kiểu nội dung image/x-emf, image/x-wmf).

const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    t[n] = c >>> 0;
  }
  return t;
})();
function crc32(b: Uint8Array): number {
  let c = 0xffffffff;
  for (let i = 0; i < b.length; i++) c = CRC_TABLE[(c ^ b[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}
function pngChunk(type: string, data: Uint8Array): Uint8Array {
  const out = new Uint8Array(12 + data.length);
  const dv = new DataView(out.buffer);
  dv.setUint32(0, data.length);
  for (let i = 0; i < 4; i++) out[4 + i] = type.charCodeAt(i);
  out.set(data, 8);
  dv.setUint32(8 + data.length, crc32(out.subarray(4, 8 + data.length)));
  return out;
}
const MF_KEY = "takiMF";
/** PNG 1×1 trong suốt mang mã `id` (khác nhau để thư viện không gộp ảnh trùng). */
function placeholderPng(id: number): Uint8Array {
  const sig = Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
  const ihdr = pngChunk("IHDR", Uint8Array.from([0, 0, 0, 1, 0, 0, 0, 1, 8, 6, 0, 0, 0]));
  const text = pngChunk("tEXt", new TextEncoder().encode(`${MF_KEY}\0${id}`));
  // IDAT: zlib của "0 0 0 0 0" (bộ lọc 0 + RGBA trong suốt).
  const idat = pngChunk("IDAT", Uint8Array.from([0x78, 0x9c, 0x63, 0x60, 0x00, 0x02, 0x00, 0x00, 0x05, 0x00, 0x01]));
  const iend = pngChunk("IEND", new Uint8Array(0));
  const parts = [sig, ihdr, text, idat, iend];
  const out = new Uint8Array(parts.reduce((n, x) => n + x.length, 0));
  let o = 0;
  for (const x of parts) (out.set(x, o), (o += x.length));
  return out;
}
function placeholderId(png: Uint8Array): number | null {
  // Khối tEXt nằm ngay sau IHDR (byte 33): độ dài 4, "tEXt", "takiMF\0<id>".
  if (png.length < 60 || png[37] !== 0x74 || png[38] !== 0x45) return null;
  const len = (png[33] << 24) | (png[34] << 16) | (png[35] << 8) | png[36];
  const t = new TextDecoder().decode(png.subarray(41, 41 + Math.min(len, 32)));
  const m = /^takiMF\0(\d{1,9})$/.exec(t);
  return m ? Number(m[1]) : null;
}

/** Thay ảnh giữ chỗ bằng siêu tệp; ghép thêm sửa đổi XML (`edit`) nếu có. Trả gói mới (nén DEFLATE). */
async function patchPackage(bytes: Uint8Array, metas: Map<number, { data: Uint8Array; ext: "emf" | "wmf" }>, edit?: (zip: JSZip) => Promise<void>): Promise<Uint8Array> {
  if (!metas.size && !edit) return bytes;
  // Không thêm mục thư mục (gói OPC không có thư mục).
  const zip = await JSZip.loadAsync(bytes, { createFolders: false });
  // Sửa XML trước khi thay siêu tệp: quan hệ ảnh mới (chú thích, hộp chữ) trỏ tới .png giữ chỗ cũng được đổi đích bên dưới.
  if (edit) await edit(zip);
  const renamed = new Map<string, string>();
  const exts = new Set<string>();
  for (const name of Object.keys(zip.files)) {
    if (!/\/media\/[^/]+\.png$/i.test(name) || zip.files[name].dir) continue;
    const png = await zip.files[name].async("uint8array");
    const id = placeholderId(png);
    const mf = id === null ? undefined : metas.get(id);
    if (!mf) continue;
    const to = name.replace(/\.png$/i, `.${mf.ext}`);
    zip.remove(name);
    zip.file(to, mf.data, { createFolders: false });
    renamed.set(name.slice(name.lastIndexOf("/") + 1), to.slice(to.lastIndexOf("/") + 1));
    exts.add(mf.ext);
  }
  if (renamed.size) {
    for (const name of Object.keys(zip.files)) {
      if (!name.endsWith(".rels")) continue;
      let x = await zip.files[name].async("string");
      const before = x;
      x = x.replace(/Target="([^"]*\/)?([^"/]+\.png)"/gi, (all, dir: string | undefined, base: string) => (renamed.has(base) ? `Target="${dir ?? ""}${renamed.get(base)}"` : all));
      if (x !== before) zip.file(name, x);
    }
    const ctName = "[Content_Types].xml";
    let ct = await zip.file(ctName)!.async("string");
    for (const e of exts) if (!new RegExp(`Extension="${e}"`, "i").test(ct)) ct = ct.replace("<Default ", `<Default Extension="${e}" ContentType="image/x-${e}"/><Default `);
    zip.file(ctName, ct);
  }
  const out = await zip.generateAsync({ type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 6 } });
  assertOutputSize(out.length);
  return out;
}

type DocxCtx = {
  metas: Map<number, { data: Uint8Array; ext: "emf" | "wmf" }>;
  /** Id chú thích có nội dung thật (dấu tham chiếu tới id khác bị bỏ). */
  notes?: { fn: Set<number>; en: Set<number> };
  /** Danh sách đánh số riêng: id → (mức → kiểu số). */
  lists?: Map<number, Map<number, string>>;
  /** Đang ghi thân tài liệu (document.xml): chỉ ở đây mới đặt hình vẽ nổi và dấu nhận xét. */
  body?: boolean;
  /** Hình vẽ nổi: mã đánh dấu ngẫu nhiên, danh sách hình, đoạn nội dung hộp chữ ghi tạm cuối thân tài liệu. */
  draw?: { nonce: string; shapes: ShapeRun["shape"][]; tail: Paragraph[] };
  /** Nhận xét: id có nội dung + dấu tham chiếu; id có cả đầu và cuối phạm vi (đúng thứ tự). */
  comments?: { ids: Set<number>; ranges: Set<number> };
};
const ALIGN_HV = new Set(["left", "center", "right", "inside", "outside", "top", "bottom"]);
/** Số hình vẽ nổi tối đa trong một tài liệu (ngoài ngân sách bộ đọc). */
const MAX_DRAWINGS = 2000;
const MAX_LISTS = 256;
/** Mã chú thích cuối tài liệu: ghi tạm như chú thích cuối trang với id lệch, rồi chuyển sang endnotes.xml. */
const ENDNOTE_BASE = 100_000;

function imageRun(r: ModelImage, ctx: DocxCtx): ImageRun {
  const w = finite(r.widthPx) ?? 200;
  const h = finite(r.heightPx) ?? 150;
  let type = r.ext;
  let data = r.image;
  if (r.ext === "emf" || r.ext === "wmf") {
    const id = ctx.metas.size + 1;
    ctx.metas.set(id, { data: r.image, ext: r.ext });
    data = placeholderPng(id);
    type = "png";
  }
  const a = r.anchor;
  const emu = (tw: number) => Math.round(Math.max(-63360, Math.min(63360, finite(tw) ?? 0)) * 635);
  const floating = a
    ? {
        floating: {
          horizontalPosition: { relative: a.relH === "page" ? HorizontalPositionRelativeFrom.PAGE : a.relH === "margin" ? HorizontalPositionRelativeFrom.MARGIN : a.relH === "character" ? HorizontalPositionRelativeFrom.CHARACTER : HorizontalPositionRelativeFrom.COLUMN, ...(a.alignH && ALIGN_HV.has(a.alignH) ? { align: a.alignH } : { offset: emu(a.xTw) }) },
          verticalPosition: { relative: a.relV === "page" ? VerticalPositionRelativeFrom.PAGE : a.relV === "margin" ? VerticalPositionRelativeFrom.MARGIN : a.relV === "line" ? VerticalPositionRelativeFrom.LINE : VerticalPositionRelativeFrom.PARAGRAPH, ...(a.alignV && ALIGN_HV.has(a.alignV) ? { align: a.alignV } : { offset: emu(a.yTw) }) },
          wrap: a.wrap === "none" ? { type: TextWrappingType.NONE } : a.wrap === "topAndBottom" ? { type: TextWrappingType.TOP_AND_BOTTOM } : { type: TextWrappingType.SQUARE, side: TextWrappingSide[({ bothSides: "BOTH_SIDES", left: "LEFT", right: "RIGHT", largest: "LARGEST" } as const)[a.side ?? "bothSides"] ?? "BOTH_SIDES"] },
          ...(a.behind && a.wrap === "none" ? { behindDocument: true } : {}),
          allowOverlap: true,
          layoutInCell: true,
          zIndex: 251658240 + 2 * Math.max(0, Math.min(100_000, Math.floor(finite(a.z) ?? 0))),
          margins: { left: 114300, right: 114300, top: 0, bottom: 0 },
        },
      }
    : {};
  const rot = a ? finite(r.rotate) : null;
  const xf = { ...(rot ? { rotation: Math.round((((rot % 360) + 360) % 360) * 100) / 100 } : {}), ...(a && (r.flipH || r.flipV) ? { flip: { horizontal: !!r.flipH, vertical: !!r.flipV } } : {}) };
  return new ImageRun({ type, data, transformation: { width: Math.max(1, Math.min(w, 1600)), height: Math.max(1, Math.min(h, 2400)), ...xf }, ...floating } as ConstructorParameters<typeof ImageRun>[0]);
}

function paragraph(p: Para, ctx: DocxCtx = { metas: new Map() }): Paragraph {
  const children: ParagraphChild[] = [];
  for (const r of p.runs) {
    if ("image" in r) {
      children.push(imageRun(r, ctx));
      continue;
    }
    if ("noteRef" in r) {
      const id = Math.floor(finite(r.noteRef) ?? 0);
      if (id >= 1 && id < ENDNOTE_BASE && (!ctx.notes || (r.endnote ? ctx.notes.en : ctx.notes.fn).has(id))) children.push(new FootnoteReferenceRun(r.endnote ? ENDNOTE_BASE + id : id));
      continue;
    }
    if ("shape" in r) {
      // Hình vẽ nổi: run đánh dấu, thay bằng DrawingML ở bước hậu xử lý (chỉ trong thân tài liệu).
      const d = ctx.draw;
      if (!ctx.body || !d || d.shapes.length >= MAX_DRAWINGS) continue;
      const n = d.shapes.length;
      d.shapes.push(r.shape);
      children.push(new TextRun(`${d.nonce}D${n}`));
      if (r.shape.text?.length) {
        // Nội dung hộp chữ: không dấu chú thích (w:footnoteReference trong w:txbxContent làm LibreOffice từ chối tệp; nội dung còn ghi hai lần — Choice + Fallback).
        const inner: DocxCtx = { ...ctx, body: false, notes: { fn: new Set(), en: new Set() } };
        d.tail.push(new Paragraph({ children: [new TextRun(`${d.nonce}B${n}`)] }), ...r.shape.text.slice(0, 1000).map((q) => paragraph(q, inner)), new Paragraph({ children: [new TextRun(`${d.nonce}E${n}`)] }));
      }
      continue;
    }
    if ("comment" in r) {
      const c = ctx.comments;
      if (!ctx.body || !c || !c.ids.has(r.comment)) continue;
      if (r.mark === "ref") children.push(new TextRun({ children: [new CommentReference(r.comment)] }));
      else if (c.ranges.has(r.comment)) children.push(r.mark === "start" ? new CommentRangeStart(r.comment) : new CommentRangeEnd(r.comment));
      continue;
    }
    if ("field" in r) {
      children.push(new TextRun({ children: [r.field === "page" ? PageNumber.CURRENT : PageNumber.TOTAL_PAGES] }));
      continue;
    }
    if (!r.text) continue;
    const link = r.link && /^(https?:|mailto:)/i.test(r.link) ? cleanText(r.link) : undefined;
    if (link) children.push(new ExternalHyperlink({ link, children: textRuns({ ...r, underline: true, color: r.color ?? "1155CC" }) }));
    else children.push(...textRuns(r));
  }
  const tw = (n: number | undefined, lo: number, hi: number) => {
    const v = finite(n);
    return v === null ? undefined : Math.round(Math.min(hi, Math.max(lo, v)));
  };
  const indent = p.indent && !p.list ? { left: tw(p.indent.left, -31680, 31680), right: tw(p.indent.right, -31680, 31680), firstLine: tw(p.indent.firstLine, 0, 31680), hanging: tw(p.indent.hanging, 0, 31680) } : undefined;
  const lineRule = p.spacing?.lineRule === "exact" ? LineRuleType.EXACT : p.spacing?.lineRule === "atLeast" ? LineRuleType.AT_LEAST : LineRuleType.AUTO;
  const spacing = p.spacing ? { before: tw(p.spacing.before, 0, 31680), after: tw(p.spacing.after, 0, 31680), line: tw(p.spacing.line, 1, 31680), ...(p.spacing.line !== undefined ? { lineRule } : {}) } : undefined;
  const level = p.list ? Math.min(Math.max(Math.floor(finite(p.list.level) ?? 0), 0), 8) : 0;
  let reference = p.list?.ordered ? "taki-num" : "taki-bullet";
  const lid = p.list?.ordered ? finite(p.list.id) : null;
  if (lid !== null && Number.isInteger(lid) && ctx.lists && (ctx.lists.has(lid) || ctx.lists.size < MAX_LISTS)) {
    // Mỗi danh sách gốc một numbering riêng: danh sách sau đánh số lại từ 1, giữ kiểu số từng mức.
    const lv = ctx.lists.get(lid) ?? new Map<number, string>();
    ctx.lists.set(lid, lv);
    if (p.list?.format && !lv.has(level)) lv.set(level, p.list.format);
    reference = `taki-num-${lid}`;
  }
  return new Paragraph({
    children,
    heading: p.heading ? HEADINGS[Math.min(Math.max(p.heading, 1), 6) - 1] : undefined,
    alignment: p.align ? ALIGN[p.align] : undefined,
    numbering: p.list ? { reference, level } : undefined,
    ...(indent ? { indent } : {}),
    ...(spacing ? { spacing } : {}),
    ...(p.pageBreakBefore ? { pageBreakBefore: true } : {}),
  });
}

/**
 * Kẹp colSpan/rowSpan vào kích thước bảng thật (ô gộp khổng lồ làm Word/trình biên tập treo).
 * rowSpan chỉ giữ khi mọi hàng bên dưới còn chỗ cho ô nối tiếp, và trong ngân sách ô nối tiếp của bảng
 * (N hàng cùng gộp tới cuối bảng sinh ~N²/2 ô nối tiếp).
 */
function clampTable(rows: Extract<TextDoc["blocks"][number], { type: "table" }>["rows"], declaredCols?: number) {
  // Số cột thật: số cột khai báo, hoặc số ô nhiều nhất trong một hàng (ô gộp không tự tạo thêm cột).
  const width = Math.min(WORD_MAX_COLS, Math.max(1, Math.floor(finite(declaredCols) ?? 0) || Math.max(1, ...rows.map((r) => r.cells.length))));
  // Bước 1: colSpan trong bề rộng bảng.
  const base = rows.map((r) => {
    let used = 0;
    const cells = [];
    for (const c of r.cells) {
      if (used >= width) break;
      const colSpan = Math.min(Math.max(1, Math.floor(finite(c.colSpan) ?? 1)), width - used);
      used += colSpan;
      cells.push({ ...c, colSpan, rowSpan: Math.max(1, Math.floor(finite(c.rowSpan) ?? 1)) });
    }
    return { cells, used };
  });
  // Bước 2: rowSpan — mỗi hàng bên dưới phải còn chỗ (ô của chính hàng + ô nối tiếp ≤ bề rộng).
  const covered = new Array<number>(rows.length).fill(0);
  let budget = ROWSPAN_CELL_BUDGET;
  for (let ri = 0; ri < base.length; ri++) {
    for (const c of base[ri].cells) {
      let span = Math.min(c.rowSpan, base.length - ri);
      for (let k = 1; k < span; k++) {
        const r = ri + k;
        if (base[r].used + covered[r] + c.colSpan > width || budget < k) {
          span = k;
          break;
        }
      }
      for (let k = 1; k < span; k++) covered[ri + k] += c.colSpan;
      budget -= span - 1;
      c.rowSpan = span;
    }
  }
  return base.map((r) => ({ cells: r.cells }));
}

function blockChildren(blocks: TextDoc["blocks"], ctx: DocxCtx, spacer = true): (Paragraph | Table)[] {
  const children: (Paragraph | Table)[] = [];
  for (const b of blocks) {
    if (b.type === "p") children.push(paragraph(b, ctx));
    else if (b.rows.length) {
      const rows = clampTable(b.rows, b.cols).filter((r) => r.cells.length);
      if (!rows.length) continue;
      const width = Math.max(...rows.map((r) => r.cells.reduce((n, c) => n + c.colSpan, 0)));
      // Độ rộng cột gốc (twip) nếu khớp số cột; nếu không, chia đều.
      const src = b.colWidthsTw && b.colWidthsTw.length === width && b.colWidthsTw.every((w) => (finite(w) ?? 0) > 0) ? b.colWidthsTw.map((w) => Math.round(Math.min(31680, w))) : null;
      children.push(
        new Table({
          width: src ? { size: src.reduce((a, x) => a + x, 0), type: WidthType.DXA } : { size: 100, type: WidthType.PERCENTAGE },
          columnWidths: src ?? Array.from({ length: width }, () => Math.floor(9000 / width)),
          rows: rows.map(
            (r) =>
              new TableRow({
                children: r.cells.map((c) => {
                  const shade = hexColor(c.shade);
                  return new TableCell({
                    children: c.blocks.length ? c.blocks.map((q) => paragraph(q, ctx)) : [new Paragraph("")],
                    columnSpan: c.colSpan > 1 ? c.colSpan : undefined,
                    rowSpan: c.rowSpan > 1 ? c.rowSpan : undefined,
                    ...(shade ? { shading: { type: ShadingType.CLEAR, color: "auto", fill: shade } } : {}),
                  });
                }),
              }),
          ),
        }),
      );
      if (spacer) children.push(new Paragraph(""));
    }
  }
  return children;
}

/** Lề kẹp để vùng chữ còn ≥ 1 inch mỗi chiều (lề lớn hơn khổ giấy làm Word/LibreOffice hỏng bố cục). */
function margins(m: NonNullable<DocSection["page"]>["margin"], pageW: number, pageH: number) {
  const v = (x: number | undefined, d: number) => Math.round(Math.min(15840, Math.max(0, finite(x) ?? d)));
  const pair = (a: number, b: number, size: number) => {
    const room = Math.max(0, size - 1440);
    if (a + b <= room) return [a, b];
    const k = room / (a + b || 1);
    return [Math.floor(a * k), Math.floor(b * k)];
  };
  const [top, bottom] = pair(v(m?.top, 1440), v(m?.bottom, 1440), pageH);
  const [left, right] = pair(v(m?.left, 1800), v(m?.right, 1800), pageW);
  return { top, bottom, left, right, header: Math.min(v(m?.header, 720), top), footer: Math.min(v(m?.footer, 720), bottom) };
}

const SECTION_TYPE = { continuous: SectionType.CONTINUOUS, nextPage: SectionType.NEXT_PAGE, evenPage: SectionType.EVEN_PAGE, oddPage: SectionType.ODD_PAGE } as const;

function sectionOf(s: DocSection, ctx: DocxCtx, isFirst: boolean, isLast = false) {
  const children = blockChildren(s.blocks, { ...ctx, body: true });
  // Nội dung hộp chữ ghi tạm ở cuối thân tài liệu (chuyển vào hình ở bước hậu xử lý).
  if (isLast && ctx.draw?.tail.length) children.push(...ctx.draw.tail);
  ctx = { ...ctx, body: false };
  const hf = <T extends Header | Footer>(set: HeaderSet | undefined, Ctor: new (o: { children: (Paragraph | Table)[] }) => T) => {
    if (!set) return undefined;
    // Đầu/chân trang phải kết thúc bằng đoạn văn (bảng cuối cùng → thêm đoạn rỗng).
    const one = (b: TextDoc["blocks"] | undefined) => (b ? new Ctor({ children: b.length ? blockChildren(b, ctx, b[b.length - 1].type !== "p") : [new Paragraph("")] }) : undefined);
    const out = { default: one(set.default), first: one(set.first), even: one(set.even) };
    return out.default || out.first || out.even ? out : undefined;
  };
  const tw = (v: number | undefined, lo: number, hi: number) => {
    const x = finite(v);
    return x === null ? undefined : Math.round(Math.min(hi, Math.max(lo, x)));
  };
  const pg = s.page;
  const w = tw(pg?.widthTw, 1440, 31680);
  const h = tw(pg?.heightTw, 1440, 31680);
  const landscape = !!pg?.landscape;
  return {
    properties: {
      ...(s.titlePage ? { titlePage: true } : {}),
      ...(!isFirst && s.start ? { type: SECTION_TYPE[s.start] } : {}),
      ...(pg && w && h
        ? {
            page: {
              // Thư viện đổi chỗ w/h khi khổ ngang: truyền theo chiều dọc.
              size: landscape ? { width: Math.min(w, h), height: Math.max(w, h), orientation: PageOrientation.LANDSCAPE } : { width: w, height: h },
              margin: margins(pg.margin, landscape ? Math.max(w, h) : w, landscape ? Math.min(w, h) : h),
            },
          }
        : {}),
    },
    headers: hf(s.headers, Header),
    footers: hf(s.footers, Footer),
    children: children.length ? children : [new Paragraph("")],
  };
}

const MAX_NOTES = 10_000;

export async function writeDocx(doc: TextDoc, title?: string): Promise<Uint8Array> {
  const valid = (m: Map<number, Para[]> | undefined) => [...(m ?? new Map<number, Para[]>())].filter(([id]) => Number.isInteger(id) && id >= 1 && id < ENDNOTE_BASE).slice(0, MAX_NOTES);
  const fnList = valid(doc.footnotes);
  const enList = valid(doc.endnotes);
  const ctx: DocxCtx = { metas: new Map(), notes: { fn: new Set(fnList.map(([id]) => id)), en: new Set(enList.map(([id]) => id)) }, lists: new Map() };
  const secs = doc.sections?.length ? doc.sections.slice(0, 1000) : [{ blocks: doc.blocks }];
  // Nhận xét: chỉ giữ id có nội dung và đúng một dấu tham chiếu trong thân; phạm vi chỉ khi có đầu rồi đến cuối.
  const cIds = new Set<number>();
  const cRanges = new Set<number>();
  const cList = [...(doc.comments ?? new Map<number, { author: string; initials?: string; paras: Para[] }>())].filter(([id]) => Number.isInteger(id) && id >= 0 && id < 1_000_000).slice(0, MAX_NOTES);
  if (cList.length) {
    const known = new Set(cList.map(([id]) => id));
    const refs = new Map<number, number>();
    const started = new Set<number>();
    const scan = (blocks: TextDoc["blocks"]) => {
      for (const b of blocks) {
        const paras = b.type === "p" ? [b] : b.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks));
        for (const p of paras)
          for (const r of p.runs) {
            if (!("comment" in r) || !known.has(r.comment)) continue;
            if (r.mark === "ref") refs.set(r.comment, (refs.get(r.comment) ?? 0) + 1);
            else if (r.mark === "start") started.add(r.comment);
            else if (started.has(r.comment)) cRanges.add(r.comment);
          }
      }
    };
    for (const s of secs) scan(s.blocks);
    for (const [id, k] of refs) if (k === 1) cIds.add(id);
  }
  ctx.comments = { ids: cIds, ranges: cRanges };
  ctx.draw = { nonce: `TAKI${randomBytes(8).toString("hex")}X`, shapes: [], tail: [] };
  const sections = secs.map((s, i) => sectionOf(s, ctx, i === 0, i === secs.length - 1));
  const commentChildren = cList
    .filter(([id]) => cIds.has(id))
    .map(([id, c]) => ({
      id,
      author: cleanText(c.author).slice(0, 255) || "Tác giả",
      ...(c.initials ? { initials: cleanText(c.initials).slice(0, 9) } : {}),
      date: new Date(0),
      children: (c.paras.length ? c.paras.slice(0, 1000) : [{ type: "p" as const, runs: [] }]).map((q) => paragraph({ ...q, runs: q.runs.filter((r) => !("noteRef" in r)) }, { ...ctx, body: false })),
    }));
  // Nội dung chú thích: bỏ dấu tham chiếu lồng. Ảnh giữ lại — quan hệ ảnh của footnotes/endnotes được gắn ở bước hậu xử lý.
  let noteImages = 0;
  const notes = (list: [number, Para[]][], offset: number) =>
    list.map(([id, paras]) => [String(id + offset), { children: (paras.length ? paras : [{ type: "p" as const, runs: [] }]).map((q) => {
      noteImages += q.runs.filter((r) => "image" in r).length;
      return paragraph({ ...q, runs: q.runs.filter((r) => !("noteRef" in r)) }, ctx);
    }) }] as const);
  const endnotes = notes(enList, ENDNOTE_BASE);
  const footnotes = Object.fromEntries([...notes(fnList, 0), ...endnotes]);
  const FMT: Record<string, (typeof LevelFormat)[keyof typeof LevelFormat]> = { decimal: LevelFormat.DECIMAL, lowerLetter: LevelFormat.LOWER_LETTER, upperLetter: LevelFormat.UPPER_LETTER, lowerRoman: LevelFormat.LOWER_ROMAN, upperRoman: LevelFormat.UPPER_ROMAN };
  const levels = (ordered: boolean, fmts?: Map<number, string>) =>
    Array.from({ length: 9 }, (_, level) => ({
      level,
      format: ordered ? FMT[fmts?.get(level) ?? "decimal"] ?? LevelFormat.DECIMAL : LevelFormat.BULLET,
      text: ordered ? `%${level + 1}.` : ["•", "◦", "▪"][level % 3],
      alignment: AlignmentType.LEFT,
      style: { paragraph: { indent: { left: 720 * (level + 1), hanging: 360 } } },
    }));
  const d = new Document({
    title: title ? cleanText(title) : undefined,
    creator: "TAKI Office Việt",
    ...(doc.evenAndOdd ? { evenAndOddHeaderAndFooters: true } : {}),
    ...(Object.keys(footnotes).length ? { footnotes } : {}),
    ...(commentChildren.length ? { comments: { children: commentChildren } } : {}),
    numbering: { config: [{ reference: "taki-bullet", levels: levels(false) }, { reference: "taki-num", levels: levels(true) }, ...[...ctx.lists!].map(([id, f]) => ({ reference: `taki-num-${id}`, levels: levels(true, f) }))] },
    sections,
  });
  const out = new Uint8Array(await Packer.toBuffer(d));
  assertOutputSize(out.length);
  const shapes = ctx.draw.shapes;
  const post = endnotes.length || noteImages || shapes.length || commentChildren.length;
  return patchPackage(
    out,
    ctx.metas,
    post
      ? async (zip) => {
          // Thứ tự: chuyển chú thích cuối sang endnotes.xml trước, rồi gắn quan hệ ảnh cho từng phần (footnotes/endnotes).
          if (endnotes.length) await moveEndnotes(zip);
          if (shapes.length) await injectDrawings(zip, ctx.draw!.nonce, shapes);
          await linkPartImages(zip);
          await renumberDocPr(zip);
          if (commentChildren.length) {
            // Tệp .doc không lưu ngày nhận xét (ATRD Word 97): bỏ ngày giả do thư viện bắt buộc.
            const cf = zip.file("word/comments.xml");
            if (cf) zip.file("word/comments.xml", (await cf.async("string")).replace(/ w:date="1970-01-01T00:00:00\.000Z"/g, ""));
          }
        }
      : undefined,
  );
}

/**
 * Chuyển chú thích có id ≥ ENDNOTE_BASE từ footnotes.xml sang endnotes.xml (thư viện docx chưa hỗ trợ chú thích cuối tài liệu):
 * w:footnoteReference → w:endnoteReference, w:footnoteRef → w:endnoteRef, thêm quan hệ và kiểu nội dung.
 */
async function moveEndnotes(zip: JSZip): Promise<void> {
  const fnFile = zip.file("word/footnotes.xml");
  const docFile = zip.file("word/document.xml");
  const relFile = zip.file("word/_rels/document.xml.rels");
  const ctFile = zip.file("[Content_Types].xml");
  if (!fnFile || !docFile || !relFile || !ctFile) throw new Error("endnotesPatch");
  let fn = await fnFile.async("string");
  const moved: string[] = [];
  fn = fn.replace(/<w:footnote\b[^>]*\bw:id="(\d+)"[^>]*>[\s\S]*?<\/w:footnote>/g, (all, id: string) => {
    const n = Number(id);
    if (n < ENDNOTE_BASE) return all;
    moved.push(
      all
        .replace(/^<w:footnote\b/, "<w:endnote")
        .replace(/<\/w:footnote>$/, "</w:endnote>")
        .replace(`w:id="${id}"`, `w:id="${n - ENDNOTE_BASE}"`)
        // Giữ kiểu FootnoteReference/FootnoteText: styles.xml của thư viện không có kiểu Endnote*.
        .replace(/<w:footnoteRef\/>/g, "<w:endnoteRef/>"),
    );
    return "";
  });
  const root = /<w:footnotes\b[^>]*>/.exec(fn)?.[0];
  if (!root) throw new Error("endnotesPatch");
  const sep = '<w:endnote w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:separator/></w:r></w:p></w:endnote><w:endnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:endnote>';
  const en = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${root.replace("<w:footnotes", "<w:endnotes")}${sep}${moved.join("")}</w:endnotes>`;
  zip.file("word/footnotes.xml", fn);
  zip.file("word/endnotes.xml", en);
  let docXml = await docFile.async("string");
  docXml = docXml.replace(/<w:footnoteReference w:id="(\d+)"\/>/g, (all, id: string) => (Number(id) >= ENDNOTE_BASE ? `<w:endnoteReference w:id="${Number(id) - ENDNOTE_BASE}"/>` : all));
  zip.file("word/document.xml", docXml);
  let rels = await relFile.async("string");
  if (!/endnotes\.xml/.test(rels)) rels = rels.replace("</Relationships>", '<Relationship Id="rIdTakiEndnotes" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes" Target="endnotes.xml"/></Relationships>');
  zip.file("word/_rels/document.xml.rels", rels);
  let ct = await ctFile.async("string");
  if (!/endnotes\.xml/.test(ct)) ct = ct.replace("</Types>", '<Override PartName="/word/endnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml"/></Types>');
  zip.file("[Content_Types].xml", ct);
}

export function safeSheetName(name: string, used: Set<string>): string {
  const base = cleanText(name).replace(/[[\]:*?/\\]/g, "_").replace(/^'+|'+$/g, "").slice(0, 31).trim() || "Sheet";
  let n = base;
  for (let i = 2; used.has(n.toLowerCase()); i++) n = `${base.slice(0, 31 - String(i).length - 1)}_${i}`;
  used.add(n.toLowerCase());
  return n;
}

/** Đổi tên sheet trong công thức (ngoài chuỗi) theo bảng tên cũ → tên mới. null nếu gặp tên không chắc chắn. */
export function renameSheetRefs(f: string, map: Map<string, string>): string | null {
  let out = "";
  let i = 0;
  const lower = new Map([...map].map(([k, v]) => [k.toLowerCase(), v]));
  while (i < f.length) {
    const ch = f[i];
    if (ch === '"') {
      let j = i + 1;
      while (j < f.length && !(f[j] === '"' && f[j + 1] !== '"')) j += f[j] === '"' ? 2 : 1;
      out += f.slice(i, j + 1);
      i = j + 1;
      continue;
    }
    if (ch === "'") {
      let j = i + 1;
      let name = "";
      while (j < f.length) {
        if (f[j] === "'" && f[j + 1] === "'") {
          name += "'";
          j += 2;
        } else if (f[j] === "'") break;
        else name += f[j++];
      }
      if (f[j + 1] !== "!") return null;
      const nn = lower.get(name.toLowerCase());
      out += nn !== undefined ? quoteSheet(nn) : f.slice(i, j + 1);
      i = j + 1;
      continue;
    }
    const m = /^[A-Za-z_À-￿][\w.À-￿]*!/.exec(f.slice(i));
    if (m && (i === 0 || /[^\w.À-￿]/.test(f[i - 1]))) {
      const name = m[0].slice(0, -1);
      const nn = lower.get(name.toLowerCase());
      out += (nn !== undefined ? quoteSheet(nn) : name) + "!";
      i += m[0].length;
      continue;
    }
    out += ch;
    i++;
  }
  return out;
}

/** Vùng gộp trong giới hạn Excel, bỏ vùng ngược/1 ô, trong ngân sách diện tích. */
export function normalizeMerges(merges: Sheet["merges"], budget: { area: number; count: number }): { kept: Sheet["merges"]; dropped: number } {
  const kept: Sheet["merges"] = [];
  let dropped = 0;
  for (const m of merges) {
    const r1 = Math.max(0, Math.floor(finite(m.r1) ?? -1));
    const c1 = Math.max(0, Math.floor(finite(m.c1) ?? -1));
    const r2 = Math.min(XL_ROWS - 1, Math.floor(finite(m.r2) ?? -1));
    const c2 = Math.min(XL_COLS - 1, Math.floor(finite(m.c2) ?? -1));
    if (!(r2 >= r1 && c2 >= c1) || (r1 === r2 && c1 === c2)) {
      dropped++;
      continue;
    }
    const area = (r2 - r1 + 1) * (c2 - c1 + 1);
    if (budget.count >= MAX_MERGES || budget.area + area > MERGE_AREA_BUDGET) {
      dropped++;
      continue;
    }
    budget.area += area;
    budget.count++;
    kept.push({ r1, c1, r2, c2 });
  }
  return { kept, dropped };
}

export async function writeXlsx(wb: Workbook, notes: string[] = []): Promise<Uint8Array> {
  const out = new ExcelJS.Workbook();
  out.creator = "TAKI Office Việt";
  if (wb.date1904) out.properties.date1904 = true;
  const used = new Set<string>();
  const sheets: Sheet[] = wb.sheets.length ? wb.sheets : [{ name: "Sheet1", cells: new Map(), merges: [], colWidths: new Map() }];
  // Tên sheet hợp lệ cho Excel; công thức tham chiếu tên cũ được viết lại.
  const names = sheets.map((s) => safeSheetName(s.name, used));
  const renames = new Map<string, string>();
  sheets.forEach((s, i) => {
    if (s.name !== names[i]) renames.set(s.name, names[i]);
  });
  const allHidden = sheets.every((s) => s.hidden);
  const budget = { area: 0, count: 0 };
  let droppedMerges = 0;
  let droppedFormulas = 0;
  sheets.forEach((s, i) => {
    const ws = out.addWorksheet(names[i], { state: s.hidden && !(allHidden && i === 0) ? "hidden" : "visible" });
    for (const [c, w] of s.colWidths) {
      const ww = finite(w);
      if (ww && ww > 0 && c >= 0 && c < XL_COLS) ws.getColumn(c + 1).width = Math.min(255, Math.max(1, ww));
    }
    for (const [key, cell] of s.cells) {
      const [r, c] = key.split(",").map(Number);
      if (!(r >= 0 && r < XL_ROWS && c >= 0 && c < XL_COLS)) continue;
      const target = ws.getCell(r + 1, c + 1);
      const v = typeof cell.v === "number" ? finite(cell.v) : typeof cell.v === "string" ? cleanText(cell.v) : cell.v;
      const errVal = cell.error && typeof v === "string" ? { error: v as ExcelJS.CellErrorValue["error"] } : null;
      let f = cell.f ? cleanText(cell.f) : undefined;
      if (f && renames.size) {
        const r2 = renameSheetRefs(f, renames);
        if (r2 === null) {
          f = undefined;
          droppedFormulas++;
        } else f = r2;
      }
      if (f) target.value = { formula: f, result: (errVal ?? v ?? undefined) as ExcelJS.CellFormulaValue["result"] };
      else if (errVal) target.value = errVal;
      else if (v !== null && v !== "") target.value = v as ExcelJS.CellValue;
      if (cell.numFmt) target.numFmt = cleanText(cell.numFmt).slice(0, 255);
      if (cell.bold || cell.italic) target.font = { bold: cell.bold, italic: cell.italic };
    }
    const { kept, dropped } = normalizeMerges(s.merges, budget);
    droppedMerges += dropped;
    droppedMerges += applyMerges(ws, kept);
  });
  if (droppedMerges) notes.push(`${droppedMerges} vùng gộp ô không hợp lệ, chồng nhau hoặc quá lớn đã bị bỏ.`);
  if (droppedFormulas) notes.push(`${droppedFormulas} công thức tham chiếu sheet bị đổi tên không viết lại được — chỉ giữ giá trị.`);
  if (renames.size) notes.push(`${renames.size} tên sheet không hợp lệ trong Excel (quá 31 ký tự, ký tự cấm hoặc trùng) đã được đổi.`);
  if (allHidden && sheets.length) notes.push("Mọi sheet trong tệp nguồn đều ẩn — sheet đầu tiên được hiện ra.");
  const buf = new Uint8Array(await out.xlsx.writeBuffer({ zip: { compression: "DEFLATE" } } as Parameters<typeof out.xlsx.writeBuffer>[0]));
  assertOutputSize(buf.length);
  return buf;
}

/**
 * Gộp ô không qua bước kiểm chồng lấn của ExcelJS (quét MỌI vùng đã gộp cho mỗi vùng mới → bình phương số vùng):
 * tự kiểm chồng lấn bằng tập ô đã chiếm (tổng diện tích đã bị giới hạn bởi ngân sách), rồi gọi mergeCells với
 * danh sách vùng tạm rỗng. Trả số vùng bị bỏ vì chồng nhau.
 */
function applyMerges(ws: ExcelJS.Worksheet, merges: Sheet["merges"]): number {
  const occupied = new Set<number>();
  const key = (r: number, c: number) => r * XL_COLS + c;
  const w = ws as unknown as { _merges: Record<string, unknown> };
  let dropped = 0;
  for (const m of merges) {
    let clash = false;
    for (let r = m.r1; r <= m.r2 && !clash; r++) for (let c = m.c1; c <= m.c2; c++) if (occupied.has(key(r, c))) { clash = true; break; }
    if (clash) {
      dropped++; // vùng gộp chồng nhau trong tệp nguồn: bỏ vùng sau
      continue;
    }
    for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) occupied.add(key(r, c));
    const all = w._merges;
    w._merges = {};
    try {
      ws.mergeCells(m.r1 + 1, m.c1 + 1, m.r2 + 1, m.c2 + 1);
    } catch {
      dropped++;
    } finally {
      const added = w._merges;
      w._merges = all;
      Object.assign(all, added);
    }
  }
  return dropped;
}

const b64 = (u: Uint8Array) => Buffer.from(u).toString("base64");
const MIME = { png: "image/png", jpg: "image/jpeg", gif: "image/gif", svg: "image/svg+xml", bmp: "image/bmp" } as const;
const HEX = /^[0-9A-F]{6}$/i;
const color = (c: string | undefined) => (c && HEX.test(c) ? c.toUpperCase() : undefined);
const fontName = (f: string | undefined) => (f ? cleanText(f).replace(/[<>&"]/g, "").slice(0, 64) || undefined : undefined);

type SlideTarget = { addText: PptxGenJS.Slide["addText"]; addImage: PptxGenJS.Slide["addImage"]; addShape: PptxGenJS.Slide["addShape"]; addTable: PptxGenJS.Slide["addTable"] };
/** Đối tượng slide cái pptxgenjs (defineSlideMaster.objects). */
type MasterObject = { text: { text: string; options: PptxGenJS.TextPropsOptions } } | { image: PptxGenJS.ImageProps };

const MAX_MASTERS = 64;

export async function writePptx(deck: Deck, title?: string): Promise<Uint8Array> {
  const Ctor = ((PptxGenJS as unknown as { default?: typeof PptxGenJS }).default ?? PptxGenJS) as typeof PptxGenJS;
  const p = new Ctor();
  const w = Math.min(Math.max(finite(deck.widthIn) ?? 10, 1), 56);
  const h = Math.min(Math.max(finite(deck.heightIn) ?? 7.5, 1), 56);
  p.defineLayout({ name: "TAKI", width: w, height: h });
  p.layout = "TAKI";
  p.author = "TAKI Office Việt";
  if (title) p.title = cleanText(title);
  const num = (x: number, lo: number, hi: number, d: number) => Math.max(lo, Math.min(finite(x) ?? d, hi));
  const SHAPES = new Set<string>(Object.values(p.ShapeType) as string[]);
  const shapeName = (g: string | undefined) => (g && SHAPES.has(g) ? (g as PptxGenJS.ShapeType) : undefined);
  const metas = new Map<number, { data: Uint8Array; ext: "emf" | "wmf" }>();
  const imageData = (img: NonNullable<SlideBox["image"]>) => {
    if (img.ext === "emf" || img.ext === "wmf") {
      const id = metas.size + 1;
      metas.set(id, { data: img.data, ext: img.ext });
      return `image/png;base64,${b64(placeholderPng(id))}`;
    }
    return `${MIME[img.ext]};base64,${b64(img.data)}`;
  };
  // Trường (số trang/ngày): chữ đánh dấu ngẫu nhiên → a:fld khi hậu xử lý; tên hình đánh dấu → p:ph chân trang.
  const fieldNonce = `TAKI${randomBytes(8).toString("hex")}F`;
  let fields = 0;
  const textItems = (paras: NonNullable<SlideBox["paragraphs"]>, isTitle: boolean): PptxGenJS.TextProps[] => {
    const items: PptxGenJS.TextProps[] = [];
    for (const q of paras) {
      const runs = q.runs?.length ? q.runs : [{ text: q.text, bold: q.bold, sizePt: q.sizePt }];
      const pOpts = {
        bullet: q.bullet ? true : undefined,
        indentLevel: q.bullet ? Math.min(Math.max(Math.floor(finite(q.level) ?? 0), 0), 8) : undefined,
        align: q.align,
      };
      runs.forEach((r, i) =>
        items.push({
          text: "field" in r && r.field ? (fields++, `${fieldNonce}${r.field === "slidenum" ? "N" : `T${Math.max(0, Math.min(12, Math.floor(finite("dateFormat" in r ? r.dateFormat : 0) ?? 0)))}`}`) : cleanText(r.text),
          options: {
            ...(i === 0 ? pOpts : {}),
            breakLine: i === runs.length - 1,
            bold: r.bold ?? (isTitle && !q.runs ? true : undefined),
            italic: "italic" in r && r.italic ? true : undefined,
            underline: "underline" in r && r.underline ? { style: "sng" } : undefined,
            fontSize: num(r.sizePt ?? (isTitle ? 28 : 18), 1, 400, 18),
            color: color("color" in r ? r.color : undefined),
            fontFace: fontName("font" in r ? r.font : undefined),
          },
        }),
      );
    }
    return items;
  };
  /** Một hình → lệnh vẽ trên slide, hoặc đối tượng slide cái (bảng không hỗ trợ trên slide cái). */
  const draw = (b: SlideBox, slide: SlideTarget | null, objs: MasterObject[]) => {
    const box = { x: num(b.x, -w, 2 * w, 0), y: num(b.y, -h, 2 * h, 0), w: num(b.w, 0.01, 2 * w, w / 2), h: num(b.h, 0.01, 2 * h, 1) };
    const rot = finite(b.rotate);
    const xform = { ...(rot ? { rotate: Math.round((((rot % 360) + 360) % 360) * 100) / 100 } : {}), ...(b.flipH ? { flipH: true } : {}), ...(b.flipV ? { flipV: true } : {}) };
    if (b.kind === "image" && b.image) {
      const opts = { data: imageData(b.image), ...box, ...xform };
      if (slide) slide.addImage(opts);
      else objs.push({ image: opts });
      return;
    }
    if (b.kind === "table" && b.table && slide) {
      const t = b.table;
      const colW = t.colW.slice(0, 63).map((x) => num(x, 0.05, 2 * w, 1));
      const rowH = t.rowH.slice(0, 300).map((x) => num(x, 0.05, 2 * h, 0.3));
      const border = color(t.border);
      const rows: PptxGenJS.TableRow[] = t.rows.slice(0, rowH.length).map((row) =>
        row.map((c) => ({
          text: textItems(c.text, false),
          options: {
            ...(color(c.fill) ? { fill: { color: color(c.fill)! } } : {}),
            ...(c.colspan && c.colspan > 1 ? { colspan: Math.min(c.colspan, colW.length) } : {}),
            ...(c.rowspan && c.rowspan > 1 ? { rowspan: Math.min(c.rowspan, rowH.length) } : {}),
            valign: c.valign ?? "top",
            ...(border ? { border: { type: "solid" as const, pt: 0.75, color: border } } : { border: { type: "none" as const } }),
          },
        })),
      );
      if (rows.length && colW.length) slide.addTable(rows, { x: box.x, y: box.y, colW, rowH, fontFace: "Arial", fontSize: 14, color: "1F2937", autoPage: false });
      return;
    }
    const fill = color(b.fill);
    const line = color(b.line);
    const lw = finite(b.lineWidth);
    const shape = shapeName(b.geom);
    // Hình tự do: điểm theo inch trong khung hình (pptxgenjs ghi a:custGeom, path w/h = khung).
    const pts =
      (shape as string) === "custGeom" && b.path?.length
        ? b.path.slice(0, 10_000).map((q) => {
            const X = (v: number) => Math.min(Math.max(finite(v) ?? 0, -10), 10) * box.w;
            const Y = (v: number) => Math.min(Math.max(finite(v) ?? 0, -10), 10) * box.h;
            if (q.close) return { close: true as const };
            if (q.c) return { x: X(q.x), y: Y(q.y), curve: { type: "cubic" as const, x1: X(q.c[0]), y1: Y(q.c[1]), x2: X(q.c[2]), y2: Y(q.c[3]) } };
            return { x: X(q.x), y: Y(q.y), ...(q.move ? { moveTo: true } : {}) };
          })
        : undefined;
    if ((shape as string) === "custGeom" && !pts) return;
    const deco = { ...(pts ? { points: pts } : {}), ...(shape ? { shape } : {}), ...(fill ? { fill: { color: fill } } : {}), ...(line ? { line: { color: line, width: lw && lw > 0 && lw < 100 ? lw : 0.75 } } : {}), ...xform };
    const margin = b.margin && b.margin.every((m) => (finite(m) ?? -1) >= 0) ? { margin: b.margin.map((m) => Math.min(m, 200)) as [number, number, number, number] } : {};
    const paras = b.paragraphs ?? [];
    if (!paras.length) {
      if (!shape || !(fill || line)) return;
      if (slide) slide.addShape(shape, { ...box, ...deco });
      else objs.push({ text: { text: "", options: { ...box, ...deco } } });
      return;
    }
    const opts = { ...box, valign: b.valign ?? "top", fontFace: "Arial", color: "1F2937", ...margin, ...deco, ...(b.footer && slide ? { objectName: `${fieldNonce}${b.footer}` } : {}) } as PptxGenJS.TextPropsOptions;
    const items = textItems(paras, b.kind === "title");
    if (slide) slide.addText(items, opts);
    else {
      // Slide cái của pptxgenjs chỉ nhận chuỗi: ghép các đoạn, định dạng theo lượt chữ đầu tiên.
      const first = items[0]?.options ?? {};
      const text = items.map((it, i) => it.text + (it.options?.breakLine && i < items.length - 1 ? "\n" : "")).join("");
      objs.push({ text: { text, options: { ...opts, bold: first.bold, italic: first.italic, underline: first.underline, fontSize: first.fontSize, color: first.color ?? opts.color, fontFace: first.fontFace ?? opts.fontFace, align: first.align } } });
    }
  };
  // Slide cái: hình trang trí + nền; slide trỏ tới dùng bố cục tương ứng.
  const masterNames: (string | undefined)[] = [];
  (deck.masters ?? []).slice(0, MAX_MASTERS).forEach((m, i) => {
    const objs: MasterObject[] = [];
    for (const b of m.boxes) draw(b, null, objs);
    const bg = color(m.background);
    const name = `TAKI_MASTER_${i + 1}`;
    p.defineSlideMaster({ title: name, ...(bg ? { background: { color: bg } } : {}), objects: objs as PptxGenJS.SlideMasterProps["objects"] });
    masterNames[i] = name;
  });
  for (const sl of deck.slides.length ? deck.slides : [{ boxes: [] }]) {
    const mi = (sl as { master?: number }).master;
    const masterName = mi !== undefined ? masterNames[mi] : undefined;
    const slide = masterName ? p.addSlide({ masterName }) : p.addSlide();
    const bg = color((sl as { background?: string }).background);
    if (bg) slide.background = { color: bg };
    for (const b of sl.boxes) draw(b, slide, []);
    if (sl.notes) slide.addNotes(cleanText(sl.notes));
  }
  // pptxgenjs chỉ nén (DEFLATE) với outputType "STREAM" — các kiểu khác bỏ qua `compression` và ghi STORE (tệp phình to).
  const out = (await p.write({ outputType: "STREAM", compression: true })) as Uint8Array | ArrayBuffer;
  const bytes = out instanceof Uint8Array ? new Uint8Array(out.buffer, out.byteOffset, out.byteLength) : new Uint8Array(out);
  assertOutputSize(bytes.length);
  const hasFooters = deck.slides.some((sl) => sl.boxes.some((b) => b.footer));
  return patchPackage(bytes, metas, fields || hasFooters ? (zip) => slideFooters(zip, fieldNonce) : undefined);
}
