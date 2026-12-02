import { DOCUMENT_CSS, DARK_PREVIEW_CSS, PRINT_CSS, previewDocument, renderMarkdown } from "@taki/markup";

/** CSS xem trước theo mockup UI-16: sans gọn, header bảng xanh nhạt, code có số dòng. */
export const MD_PREVIEW_CSS = `
${DOCUMENT_CSS}
body{max-width:860px;padding:22px 30px}
th{background:#e8f0fe;color:#1d2a42}
pre.mx-code{padding:10px 0;counter-reset:ln}
pre.mx-code code{display:block}
pre.mx-code .ln{display:block;padding:0 14px 0 0}
pre.mx-code .ln::before{counter-increment:ln;content:counter(ln);display:inline-block;width:2.6em;margin-right:12px;text-align:right;color:#9a9a93;border-right:1px solid #e3e3de;padding-right:8px;user-select:none}
.task-list-item input{accent-color:#2b5fb8}
`;

/** Bọc từng dòng trong khối code để hiển thị số dòng (chỉ dùng cho preview). */
export function addCodeLineNumbers(html: string): string {
  return html.replace(/<pre([^>]*)><code([^>]*)>([\s\S]*?)<\/code><\/pre>/g, (_m, preAttrs: string, codeAttrs: string, body: string) => {
    const lines = body.replace(/\n$/, "").split("\n");
    const wrapped = lines.map((l) => `<span class="ln">${l || " "}</span>`).join("");
    return `<pre${preAttrs} class="mx-code"><code${codeAttrs}>${wrapped}</code></pre>`;
  });
}

export function buildPreview(md: string): string {
  return previewDocument(addCodeLineNumbers(renderMarkdown(md)), { baseCss: MD_PREVIEW_CSS + DARK_PREVIEW_CSS, isFragment: true });
}

function titleOf(md: string, fallback: string) {
  const m = /^#\s+(.+)$/m.exec(md);
  return (m ? m[1] : fallback).replace(/[<>&"]/g, "");
}

/** HTML độc lập (không CDN, CSS inline) để xuất. */
export function standaloneHtml(md: string, name: string): string {
  return `<!doctype html>\n<html lang="vi">\n<head>\n<meta charset="utf-8">\n<meta name="viewport" content="width=device-width, initial-scale=1">\n<title>${titleOf(md, name)}</title>\n<style>${DOCUMENT_CSS}</style>\n</head>\n<body>\n${renderMarkdown(md)}</body>\n</html>\n`;
}

/** HTML in A4, lề 2 cm. */
export function printHtml(md: string, name: string): string {
  return `<!doctype html><html lang="vi"><head><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src data: blob:; style-src 'unsafe-inline'; font-src data:"><title>${titleOf(md, name)}</title><style>${DOCUMENT_CSS}${PRINT_CSS}</style></head><body>${renderMarkdown(md)}</body></html>`;
}
