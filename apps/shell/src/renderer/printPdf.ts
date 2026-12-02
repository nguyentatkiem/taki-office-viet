/**
 * In tài liệu có bố cục đã chốt dưới dạng PDF (Word nhiều section, đầu/chân trang): hộp thoại in của Chromium
 * không in được PDF ổn định trên mọi hệ điều hành, nên từng trang được dựng thành ảnh (pdf.js) rồi in bằng
 * cửa sổ in cô lập như mọi bản in khác. Mỗi trang giữ đúng khổ/hướng của nó (trang có tên trong @page).
 */
import { loadPdf } from "../../../pdf/src/pdfjs";

export interface PrintPage {
  src: string;
  widthPt: number;
  heightPt: number;
}

/** HTML in: một ảnh mỗi trang, khổ trang theo từng trang (dọc/ngang lẫn nhau được). */
export function printPagesHtml(pages: PrintPage[]): string {
  const sizes = new Map<string, string>();
  const nameOf = (p: PrintPage) => {
    const key = `${p.widthPt.toFixed(2)}x${p.heightPt.toFixed(2)}`;
    if (!sizes.has(key)) sizes.set(key, `k${sizes.size}`);
    return sizes.get(key)!;
  };
  const body = pages
    .map((p, i) => {
      const n = nameOf(p);
      const brk = i < pages.length - 1 ? "break-after:page;" : "";
      return `<div class="pg" style="page:${n};width:${p.widthPt.toFixed(2)}pt;height:${p.heightPt.toFixed(2)}pt;${brk}"><img src="${p.src}" alt=""></div>`;
    })
    .join("");
  const rules = [...sizes].map(([key, n]) => {
    const [w, h] = key.split("x");
    return `@page ${n}{size:${w}pt ${h}pt;margin:0}`;
  });
  const first = pages[0];
  const base = first ? `@page{size:${first.widthPt.toFixed(2)}pt ${first.heightPt.toFixed(2)}pt;margin:0}` : "@page{margin:0}";
  return `<!doctype html><html lang="vi"><head><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src data:; style-src 'unsafe-inline'"><title>In</title><style>${base}${rules.join("")}html,body{margin:0;padding:0}.pg{overflow:hidden}.pg img{display:block;width:100%;height:100%}</style></head><body>${body}</body></html>`;
}

/**
 * Cần in qua PDF khi bố cục không in được bằng HTML thường: nhiều section (khổ/hướng khác nhau) hoặc có đầu/chân
 * trang. Tài liệu một section không đầu/chân trang vẫn in HTML (chữ vector, nhẹ).
 */
export function needsPdfPrint(opts: { sections?: { header: Record<string, string | undefined>; footer: Record<string, string | undefined> }[] }): boolean {
  const secs = opts.sections ?? [];
  if (secs.length > 1) return true;
  return secs.some((s) => Object.values(s.header).some(Boolean) || Object.values(s.footer).some(Boolean));
}

/** Bản in ảnh dài hơn mức này: quá nặng cho hộp thoại in — dùng Xuất PDF. */
export const MAX_PRINT_PAGES = 1000;

/** Mật độ ảnh theo độ dài tài liệu (giữ bộ nhớ bản in trong giới hạn). */
export function printDpi(pageCount: number): number {
  return pageCount <= 40 ? 200 : pageCount <= 150 ? 150 : 110;
}

/** PDF → HTML in (ảnh từng trang). Trả null nếu người dùng hủy giữa chừng. */
export async function pdfToPrintHtml(bytes: Uint8Array, opts: { isCanceled?: () => boolean } = {}): Promise<string | null> {
  const doc = await loadPdf(bytes);
  try {
    if (doc.numPages > MAX_PRINT_PAGES) throw new Error(`printTooLong:${doc.numPages}`);
    const dpi = printDpi(doc.numPages);
    const pages: PrintPage[] = [];
    for (let i = 1; i <= doc.numPages; i++) {
      if (opts.isCanceled?.()) return null;
      const page = await doc.getPage(i);
      const base = page.getViewport({ scale: 1 });
      const vp = page.getViewport({ scale: dpi / 72 });
      const canvas = document.createElement("canvas");
      canvas.width = Math.floor(vp.width);
      canvas.height = Math.floor(vp.height);
      const ctx = canvas.getContext("2d")!;
      ctx.fillStyle = "#fff";
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      await page.render({ canvasContext: ctx, viewport: vp }).promise;
      pages.push({ src: canvas.toDataURL("image/jpeg", 0.92), widthPt: base.width, heightPt: base.height });
      canvas.width = canvas.height = 0;
      page.cleanup();
    }
    return printPagesHtml(pages);
  } finally {
    await doc.destroy();
  }
}
