/**
 * PDF Word theo từng section (DOC-05): mỗi section dựng riêng với khổ/hướng trang của nó, rồi đầu trang/chân trang
 * từng trang (trang đầu, chẵn, mặc định; đánh số lại; định dạng số) được dựng thành lớp phủ và ghép bằng pdf-lib.
 * Phần lập kế hoạch trang là hàm thuần để kiểm thử độc lập với Chromium.
 */
import { PDFDocument } from "pdf-lib";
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

/** Mẫu có chỗ giữ `<span class="pageNumber">` / `<span class="totalPages">` → chữ số thật. */
export function fillTemplate(tpl: string, label: string, total: number): string {
  return tpl.replace(/<span class="pageNumber"><\/span>/g, `<span>${label}</span>`).replace(/<span class="totalPages"><\/span>/g, `<span>${total}</span>`);
}

function variantTpl(map: Partial<Record<HFVariant, string>>, v: HFVariant): string {
  return map[v] ?? (v === "default" ? "" : "");
}

/** HTML lớp phủ cho các trang của một section: mỗi trang một khung đúng khổ, đầu/chân trang đặt tuyệt đối. */
export function overlayHtml(sec: PdfSection, pages: PlannedPage[], total: number): string {
  const body = pages
    .map((p, i) => {
      const h = fillTemplate(variantTpl(sec.header, p.variant), p.label, total);
      const f = fillTemplate(variantTpl(sec.footer, p.variant), p.label, total);
      const brk = i < pages.length - 1 ? "break-after:page;" : "";
      return `<div class="pg" style="${brk}"><div class="hd">${h}</div><div class="ft">${f}</div></div>`;
    })
    .join("");
  const W = sec.widthPt.toFixed(2);
  const H = sec.heightPt.toFixed(2);
  return `<!doctype html><html lang="vi"><head><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src data:; style-src 'unsafe-inline'; font-src data:"><style>@page{size:${W}pt ${H}pt;margin:0}html,body{margin:0;padding:0;background:transparent}.pg{position:relative;width:${W}pt;height:${H}pt;overflow:hidden}.hd,.ft{position:absolute;left:${sec.marginLeftPt.toFixed(2)}pt;right:${sec.marginRightPt.toFixed(2)}pt}.hd{top:${sec.headerPt.toFixed(2)}pt}.ft{bottom:${sec.footerPt.toFixed(2)}pt}</style></head><body>${body}</body></html>`;
}

/** Dựng HTML → PDF (Chromium, cửa sổ in cô lập). */
export type RenderFn = (html: string, size: { widthPt: number; heightPt: number }) => Promise<Uint8Array>;

/** Dựng PDF nhiều section có đầu/chân trang đúng từng trang. */
export async function renderSectionedPdf(sections: PdfSection[], evenAndOdd: boolean, render: RenderFn): Promise<Uint8Array> {
  const contents: PDFDocument[] = [];
  for (const s of sections) contents.push(await PDFDocument.load(await render(s.html, s)));
  const plan = planPages(
    contents.map((d) => d.getPageCount()),
    sections,
    evenAndOdd,
  );
  const out = await PDFDocument.create();
  // Lớp phủ: dựng một lần cho mỗi section (gồm cả trang trắng chèn thuộc section đó).
  const overlays = new Map<number, { doc: PDFDocument; pages: PlannedPage[] }>();
  for (let i = 0; i < sections.length; i++) {
    const pages = plan.pages.filter((p) => p.section === i);
    const any = pages.some((p) => variantTpl(sections[i].header, p.variant) || variantTpl(sections[i].footer, p.variant));
    if (!pages.length || !any) continue;
    overlays.set(i, { doc: await PDFDocument.load(await render(overlayHtml(sections[i], pages, plan.total), sections[i])), pages });
  }
  for (const p of plan.pages) {
    const sec = sections[p.section];
    let page;
    if (p.local < 0) page = out.addPage([sec.widthPt, sec.heightPt]);
    else {
      const [copied] = await out.copyPages(contents[p.section], [p.local]);
      page = out.addPage(copied);
    }
    const ov = overlays.get(p.section);
    if (!ov) continue;
    const idx = ov.pages.indexOf(p);
    if (idx < 0 || idx >= ov.doc.getPageCount()) continue;
    let emb;
    try {
      [emb] = await out.embedPdf(ov.doc, [idx]);
    } catch {
      continue; // trang lớp phủ rỗng (không có nội dung) → không có gì để phủ
    }
    const { width, height } = page.getSize();
    page.drawPage(emb, { x: 0, y: 0, width, height });
  }
  return new Uint8Array(await out.save());
}
