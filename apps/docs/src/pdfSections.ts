/**
 * DOC-05: dựng dữ liệu PDF theo từng section cho Main (khổ trang, lề, đầu/chân trang theo loại trang, đánh số).
 * Hàm thuần — không phụ thuộc trình soạn — để kiểm thử.
 */
import { applyPrintNumbering, DEFAULT_FONT, effectivePart, endnotesBlock, linkFootnotes, NOTES_CSS, PAGE_SIZES, partHeightPt, partHtml, resolveRevisions, splitSections, type HeaderFooterModel, type HFKind, type HFPart, type PageFootnote, type PrintInfo, type SectionPage } from "@taki/docx-engine";
import { printDocument, type PdfSectionPayload } from "@taki/ui";

export interface EditorPageSetup {
  pageSize: string;
  landscape: boolean;
  margins: { top: number; right: number; bottom: number; left: number };
}

const TW_PT = 20;

interface Geometry {
  w: number;
  h: number;
  mt: number;
  mr: number;
  mb: number;
  ml: number;
  hd: number;
  fd: number;
}

function fromPage(pg: SectionPage): Geometry {
  // pgSz của section hướng ngang thường đã đổi chiều; nếu chưa (orient=landscape nhưng w<h) thì đổi.
  const w = pg.landscape && pg.wTw < pg.hTw ? pg.hTw : pg.wTw;
  const h = pg.landscape && pg.wTw < pg.hTw ? pg.wTw : pg.hTw;
  const m = pg.margins;
  return { w: w / TW_PT, h: h / TW_PT, mt: m.top / TW_PT, mr: m.right / TW_PT, mb: m.bottom / TW_PT, ml: m.left / TW_PT, hd: m.header / TW_PT, fd: m.footer / TW_PT };
}

function fromSetup(s: EditorPageSetup, pg?: SectionPage): Geometry {
  const sz = (PAGE_SIZES as Record<string, { width: number; height: number }>)[s.pageSize] ?? PAGE_SIZES.A4;
  const w = s.landscape ? sz.height : sz.width;
  const h = s.landscape ? sz.width : sz.height;
  const m = s.margins;
  return { w: w / TW_PT, h: h / TW_PT, mt: m.top / TW_PT, mr: m.right / TW_PT, mb: m.bottom / TW_PT, ml: m.left / TW_PT, hd: (pg?.margins.header ?? 709) / TW_PT, fd: (pg?.margins.footer ?? 709) / TW_PT };
}

/** Mẫu một phần đầu/chân trang cho lớp phủ: phông tài liệu, số trang là chỗ giữ `span.pageNumber` / `span.totalPages`. */
export function hfTemplate(part: HFPart | undefined): string | undefined {
  // Phần chỉ có bảng/ảnh (không có đoạn cấp trên) vẫn có HTML hiển thị đầy đủ (printHtml).
  if (!part || (!part.paragraphs.length && !(part.printHtml && !part.dirty))) return undefined;
  return `<div style="font-family:'${DEFAULT_FONT}','Noto Serif','DejaVu Serif',serif;font-size:10pt;line-height:1.2;color:#000">${partHtml(part, { fields: "chromium" })}</div>`;
}

function variants(m: HeaderFooterModel, section: number, kind: HFKind, titlePg: boolean): PdfSectionPayload["header"] {
  const out: PdfSectionPayload["header"] = {};
  const d = hfTemplate(effectivePart(m, section, kind, "default"));
  if (d) out.default = d;
  if (titlePg) {
    const f = hfTemplate(effectivePart(m, section, kind, "first"));
    if (f) out.first = f;
  }
  if (m.evenAndOdd) {
    const e = hfTemplate(effectivePart(m, section, kind, "even"));
    if (e) out.even = e;
  }
  return out;
}

/** Cùng khổ và hướng giấy (section liền mạch chỉ ở chung trang khi khổ trang giống nhau — như Word). */
function samePage(a: SectionPage | undefined, b: SectionPage | undefined): boolean {
  if (!a || !b) return false;
  return Math.abs(a.wTw - b.wTw) < 20 && Math.abs(a.hTw - b.hTw) < 20 && a.landscape === b.landscape;
}

/**
 * HTML trình soạn (còn `data-tk-id`) → các section PDF. Section cuối dùng thiết lập trang của trình soạn khi người
 * dùng đã đổi (hộp Lề/Khổ giấy sửa section cuối), ngược lại dùng pgSz/pgMar gốc (giữ A5, Legal…). Section
 * "liền mạch" (continuous) cùng khổ trang gộp vào section trước; khác khổ thì sang trang mới như Word.
 * Section rỗng vẫn là một trang (có đầu/chân trang, giữ đánh số lại) như Word/LibreOffice.
 */
export function buildPdfSections(opts: { html: string; model: HeaderFooterModel; prefix?: string; setup: EditorPageSetup; setupChanged?: boolean; initialSetup?: EditorPageSetup; print?: PrintInfo; title: string; css: string; final: boolean }): PdfSectionPayload[] {
  const { model: m } = opts;
  const ends = m.sections.map((s) => s.page?.endBlock);
  // Bản cuối: chấp nhận thay đổi trước khi đánh số (tham chiếu chú thích trong đoạn bị xóa không in, không chiếm số).
  const accepted = opts.final ? resolveRevisions(opts.html, "accept") : opts.html;
  // Đánh số danh sách theo numbering.xml và số chú thích theo thứ tự xuất hiện (trên cả tài liệu, trước khi tách).
  const full = opts.print ? applyPrintNumbering(accepted, opts.prefix, opts.print) : accepted;
  const raw = splitSections(full, ends, opts.prefix);
  // Chú thích cuối trang: tham chiếu thành liên kết đánh dấu; Main tìm trang của từng tham chiếu trong bản dựng và in
  // chú thích ở chân đúng trang đó. Đánh số lại mỗi section theo section GỐC (kể cả section liền mạch gộp chung trang).
  const fnSeq = { n: 1 };
  const merged: { section: number; html: string; notes: PageFootnote[] }[] = [];
  for (const c of raw) {
    let html = c.html;
    let notes: PageFootnote[] = [];
    if (opts.print) ({ html, notes } = linkFootnotes(c.html, opts.print, fnSeq, opts.print.footnoteRestart === "eachSect"));
    const prev = merged[merged.length - 1];
    const page = m.sections[c.section]?.page;
    if (prev && page?.start === "continuous" && samePage(m.sections[prev.section]?.page, page)) {
      prev.html += html;
      prev.notes.push(...notes);
    } else merged.push({ section: c.section, html, notes });
  }
  const chunks = merged;
  const last = m.sections.length - 1;
  const endnotes = opts.print ? endnotesBlock(full, opts.print) : "";
  interface Part {
    body: string;
    g: Geometry;
    titlePg: boolean;
    numStart?: number;
    numFmt?: SectionPage["numFmt"];
    start?: "evenPage" | "oddPage";
    header: PdfSectionPayload["header"];
    footer: PdfSectionPayload["footer"];
    /** Section này bắt đầu trang mới (không phải liền mạch). */
    newPage: boolean;
    /** Chú thích cuối trang của phần này (Main đặt ở chân trang chứa tham chiếu). */
    notes: PageFootnote[];
  }
  const parts: Part[] = chunks.map((c, ci) => {
    const sec = m.sections[c.section];
    const pg = sec?.page;
    // Section cuối: thiết lập trình soạn nếu người dùng đã đổi (hoặc tài liệu mới); không thì khổ gốc của tệp.
    let g: Geometry;
    if (!pg) g = fromSetup(opts.setup);
    else if (c.section === last && opts.setupChanged !== false) {
      const i0 = opts.initialSetup;
      // Chỉ đổi lề (cùng khổ, cùng hướng): giữ khổ gốc của tệp (A5, Legal…), lấy lề mới — giống tệp DOCX lưu ra.
      if (i0 && i0.pageSize === opts.setup.pageSize && i0.landscape === opts.setup.landscape) {
        const base = fromPage(pg);
        const mm = opts.setup.margins;
        g = { ...base, mt: mm.top / TW_PT, mr: mm.right / TW_PT, mb: mm.bottom / TW_PT, ml: mm.left / TW_PT };
      } else g = fromSetup(opts.setup, pg);
    } else g = fromPage(pg);
    // Đầu/chân trang cao hơn chỗ dành cho nó (lề trên − khoảng cách đầu trang): đẩy thân xuống như Word, không đè chữ.
    const tallest = (kind: HFKind) => Math.max(0, ...(["default", "first", "even"] as const).map((t) => partHeightPt(effectivePart(m, c.section, kind, t))));
    const hh = tallest("header");
    const fh = tallest("footer");
    // Giới hạn: lề trên + lề dưới luôn chừa ít nhất 72 pt cho nội dung (đầu trang quá cao không đẩy thân ra khỏi trang).
    const room = (other: number) => Math.max(g.h * 0.1, g.h - other - 72);
    if (hh > 0 && g.hd + hh + 2 > g.mt) g = { ...g, mt: Math.min(room(g.mb), g.hd + hh + 2) };
    if (fh > 0 && g.fd + fh + 2 > g.mb) g = { ...g, mb: Math.min(room(g.mt), g.fd + fh + 2) };
    let body = c.html.replace(/\sdata-tk-(?:id|table)="[^"]*"/g, "");
    const notes = c.notes;
    // Chú thích cuối tài liệu: sau nội dung cuối cùng.
    if (ci === chunks.length - 1) body += endnotes;
    const titlePg = !!sec?.titlePg;
    const start = pg?.start === "evenPage" || pg?.start === "oddPage" ? pg.start : undefined;
    return {
      body,
      g,
      titlePg,
      numStart: pg?.numStart,
      numFmt: pg?.numFmt,
      start,
      header: variants(m, c.section, "header", titlePg),
      footer: variants(m, c.section, "footer", titlePg),
      newPage: pg?.start !== "continuous",
      notes,
    };
  });
  // Section liền kề tương thích (cùng khổ/lề, cùng đầu/chân trang, không trang đầu riêng, không đánh số lại, không
  // bắt đầu trang chẵn/lẻ) → gộp thành một lần dựng, giữ ngắt trang. Tài liệu trộn thư (mỗi thư một section) không
  // còn vượt giới hạn số section và không mở hàng trăm cửa sổ dựng.
  const sameG = (a: Geometry, b: Geometry) => (Object.keys(a) as (keyof Geometry)[]).every((k) => Math.abs(a[k] - b[k]) < 0.01);
  const compatible = (a: Part, b: Part) =>
    sameG(a.g, b.g) && !b.titlePg && !a.titlePg && b.numStart === undefined && !b.start && (b.numFmt ?? "decimal") === (a.numFmt ?? "decimal") && JSON.stringify(a.header) === JSON.stringify(b.header) && JSON.stringify(a.footer) === JSON.stringify(b.footer);
  const joined: Part[] = [];
  for (const p of parts) {
    const prev = joined[joined.length - 1];
    // Đánh số chú thích lại mỗi section: không gộp section có chú thích (số trên trang phải khớp section).
    const restartSect = opts.print?.footnoteRestart === "eachSect" && (p.notes.length > 0 || (prev?.notes.length ?? 0) > 0);
    if (prev && !restartSect && compatible(prev, p)) {
      prev.body += `${p.newPage ? '<div class="dx-sect-break" style="break-before:page"></div>' : ""}${p.body}`;
      prev.notes = [...prev.notes, ...p.notes];
    } else joined.push({ ...p, notes: [...p.notes] });
  }
  // Vẫn quá nhiều section khác nhau: gộp phần đuôi vào section trước (giữ ngắt trang) — bản in giữ nội dung,
  // đầu/chân trang của phần gộp theo section đứng trước.
  while (joined.length > MAX_PDF_SECTIONS) {
    const p = joined.pop()!;
    joined[joined.length - 1].body += `<div class="dx-sect-break" style="break-before:page"></div>${p.body}`;
    joined[joined.length - 1].notes.push(...p.notes);
  }
  const f = (n: number) => n.toFixed(2);
  return joined.map((p) => ({
    html: printDocument(`<div class="dx-doc">${p.body}</div>`, {
      title: opts.title,
      css: `${opts.css}${opts.print ? NOTES_CSS : ""}@page{size:${f(p.g.w)}pt ${f(p.g.h)}pt;margin:${f(p.g.mt)}pt ${f(p.g.mr)}pt ${f(p.g.mb)}pt ${f(p.g.ml)}pt}`,
      page: `${f(p.g.w)}pt ${f(p.g.h)}pt`,
    }),
    widthPt: p.g.w,
    heightPt: p.g.h,
    marginLeftPt: p.g.ml,
    marginRightPt: p.g.mr,
    marginTopPt: p.g.mt,
    marginBottomPt: p.g.mb,
    headerPt: p.g.hd,
    footerPt: p.g.fd,
    titlePg: p.titlePg,
    ...(p.numStart !== undefined ? { numStart: p.numStart } : {}),
    ...(p.numFmt ? { numFmt: p.numFmt } : {}),
    ...(p.start ? { start: p.start } : {}),
    header: p.header,
    footer: p.footer,
    ...(p.notes.length ? { footnotes: p.notes, ...(opts.print?.footnoteRestart === "eachPage" ? { footnoteRestartPage: true, footnoteFmt: opts.print.footnoteFmt } : {}) } : {}),
  }));
}

/** Giới hạn số section gửi sang Main (khớp lược đồ IPC). */
export const MAX_PDF_SECTIONS = 2000;
