export { importDocx, inspectDocx, docxToText, STYLE_MAP, type ImportResult, type ImportWarning } from "./import";
export { exportDocx, cssColorToHex, cssSizeToHalfPoints, PAGE_SIZES, DEFAULT_MARGINS, DEFAULT_FONT, DEFAULT_FONT_PT, type ExportOptions, type PageSetup, type PageMargins } from "./html-to-docx";
export { htmlToMarkdown } from "./markdown";
export { base64ToBytes, bytesToBase64, imageSize } from "./bytes";

import { importDocx } from "./import";
import { htmlToMarkdown } from "./markdown";

/** DOCX → Markdown cho CLI/MCP. */
export async function docxToMarkdown(bytes: Uint8Array): Promise<string> {
  const { html } = await importDocx(bytes);
  return htmlToMarkdown(html);
}

/** DOCX → HTML độc lập (một tệp). */
export async function docxToHtmlDocument(bytes: Uint8Array, title = "Tài liệu"): Promise<string> {
  const { html } = await importDocx(bytes);
  return `<!doctype html>\n<html lang="vi"><head><meta charset="utf-8"><title>${title.replace(/[<&>]/g, "")}</title></head><body>\n${html}\n</body></html>\n`;
}
