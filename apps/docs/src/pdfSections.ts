/**
 * DOC-05: dựng dữ liệu PDF theo từng section cho Main (khổ trang, lề, đầu/chân trang theo loại trang, đánh số).
 * Hàm thuần — không phụ thuộc trình soạn — để kiểm thử.
 */
import { DEFAULT_FONT, effectivePart, PAGE_SIZES, partHtml, resolveRevisions, splitSections, type HeaderFooterModel, type HFKind, type HFPart, type SectionPage } from "@taki/docx-engine";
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
  if (!part || !part.paragraphs.length) return undefined;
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
export function buildPdfSections(opts: { html: string; model: HeaderFooterModel; prefix?: string; setup: EditorPageSetup; setupChanged?: boolean; title: string; css: string; final: boolean }): PdfSectionPayload[] {
  const { model: m } = opts;
  const ends = m.sections.map((s) => s.page?.endBlock);
  const raw = splitSections(opts.html, ends, opts.prefix);
  const merged: { section: number; html: string }[] = [];
  for (const c of raw) {
    const prev = merged[merged.length - 1];
    const page = m.sections[c.section]?.page;
    if (prev && page?.start === "continuous" && samePage(m.sections[prev.section]?.page, page)) prev.html += c.html;
    else merged.push({ ...c });
  }
  const chunks = merged;
  const last = m.sections.length - 1;
  return chunks.map((c) => {
    const sec = m.sections[c.section];
    const pg = sec?.page;
    // Section cuối: thiết lập trình soạn nếu người dùng đã đổi (hoặc tài liệu mới); không thì khổ gốc của tệp.
    const g = !pg || (c.section === last && opts.setupChanged !== false) ? fromSetup(opts.setup, pg) : fromPage(pg);
    let body = c.html.replace(/\sdata-tk-(?:id|table)="[^"]*"/g, "");
    if (opts.final) body = resolveRevisions(body, "accept");
    const f = (n: number) => n.toFixed(2);
    const html = printDocument(`<div class="dx-doc">${body}</div>`, {
      title: opts.title,
      css: `${opts.css}@page{size:${f(g.w)}pt ${f(g.h)}pt;margin:${f(g.mt)}pt ${f(g.mr)}pt ${f(g.mb)}pt ${f(g.ml)}pt}`,
      page: `${f(g.w)}pt ${f(g.h)}pt`,
    });
    const titlePg = !!sec?.titlePg;
    const start = pg?.start === "evenPage" || pg?.start === "oddPage" ? pg.start : undefined;
    return {
      html,
      widthPt: g.w,
      heightPt: g.h,
      marginLeftPt: g.ml,
      marginRightPt: g.mr,
      headerPt: g.hd,
      footerPt: g.fd,
      titlePg,
      ...(pg?.numStart !== undefined ? { numStart: pg.numStart } : {}),
      ...(pg?.numFmt ? { numFmt: pg.numFmt } : {}),
      ...(start ? { start } : {}),
      header: variants(m, c.section, "header", titlePg),
      footer: variants(m, c.section, "footer", titlePg),
    };
  });
}
