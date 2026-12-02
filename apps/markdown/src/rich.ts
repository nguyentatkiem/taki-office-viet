import katexCssRaw from "../../../node_modules/katex/dist/katex.min.css?raw";
import { DARK_PREVIEW_CSS, DOCUMENT_CSS, PRINT_CSS, hasMath, mermaidBlocks, previewDocument, renderMarkdown, replaceMermaidBlocks, sanitizeCss, sanitizeHtml, stripMermaidConfig } from "@taki/markup";
import { addCodeLineNumbers, MD_PREVIEW_CSS } from "./preview";

/**
 * Nội dung giàu cho Markdown (MD-04): công thức KaTeX + sơ đồ Mermaid, KHÔNG phụ thuộc CDN.
 * - Phông KaTeX (tệp cục bộ trong gói ứng dụng) được nhúng dạng data: URI (khung xem trước chỉ cho font-src data:), chỉ khi tài liệu có công thức.
 * - Mermaid chạy ở luồng giao diện chính (khung xem trước không cho script), securityLevel "strict", nhãn SVG thuần
 *   (không foreignObject); SVG và CSS sinh ra đều đi qua bộ lọc trước khi chèn.
 */
const FONT_LOADERS = import.meta.glob<string>("../../../node_modules/katex/dist/fonts/*.woff2", { query: "?url", import: "default" });

/** Đổi URL tệp phông (đóng gói cục bộ) thành data URI — fetch file:// hoạt động trong renderer Electron. */
async function toDataUri(url: string): Promise<string> {
  if (url.startsWith("data:")) return url;
  const buf = new Uint8Array(await (await fetch(url)).arrayBuffer());
  let bin = "";
  for (let i = 0; i < buf.length; i += 0x8000) bin += String.fromCharCode(...buf.subarray(i, i + 0x8000));
  return `data:font/woff2;base64,${btoa(bin)}`;
}

let katexCssPromise: Promise<string> | null = null;
export function katexCss(): Promise<string> {
  if (!katexCssPromise) {
    katexCssPromise = (async () => {
      const byName = new Map<string, string>();
      await Promise.all(
        Object.entries(FONT_LOADERS).map(async ([p, load]) => {
          const name = p.split("/").pop()!.replace(/\.woff2$/, "");
          byName.set(name, await toDataUri(await load()));
        }),
      );
      // Mỗi @font-face: chỉ giữ woff2 dạng data URI; bỏ woff/ttf (không nạp được trong khung cô lập).
      return katexCssRaw.replace(/src:url\(fonts\/([\w-]+)\.woff2\)[^;}]*/g, (_m, name: string) => {
        const data = byName.get(name);
        return data ? `src:url(${data}) format("woff2")` : "src:local(serif)";
      });
    })().catch((e) => {
      katexCssPromise = null;
      throw e;
    });
  }
  return katexCssPromise;
}

type MermaidApi = { initialize(c: Record<string, unknown>): void; render(id: string, code: string): Promise<{ svg: string }> };
let mermaidPromise: Promise<MermaidApi> | null = null;
function loadMermaid(): Promise<MermaidApi> {
  if (!mermaidPromise) {
    mermaidPromise = import("mermaid").then((m) => {
      const api = (m.default ?? m) as unknown as MermaidApi;
      api.initialize({
        startOnLoad: false,
        securityLevel: "strict",
        htmlLabels: false,
        flowchart: { htmlLabels: false },
        theme: "default",
        fontFamily: "Segoe UI, Noto Sans, Arial, sans-serif",
        suppressErrorRendering: true,
        // Tài liệu không được ghi đè các khóa này bằng chỉ thị/frontmatter (themeCSS chèn CSS tùy ý vào tệp xuất).
        secure: ["secure", "securityLevel", "startOnLoad", "maxTextSize", "suppressErrorRendering", "maxEdges", "themeCSS", "themeVariables", "fontFamily", "htmlLabels"],
      });
      return api;
    });
    mermaidPromise.catch(() => (mermaidPromise = null));
  }
  return mermaidPromise;
}

const svgCache = new Map<string, { svg: string; css: string } | { error: string }>();
let seq = 0;

/** Dựng các khối Mermaid; mỗi khối lỗi riêng không ảnh hưởng khối khác. */
export async function renderMermaid(codes: string[]): Promise<{ results: ({ svg: string } | { error: string })[]; css: string }> {
  if (!codes.length) return { results: [], css: "" };
  let api: MermaidApi | null = null;
  try {
    api = await loadMermaid();
  } catch (e) {
    return { results: codes.map(() => ({ error: `Không nạp được Mermaid: ${(e as Error).message}` })), css: "" };
  }
  const cssParts: string[] = [];
  const results: ({ svg: string } | { error: string })[] = [];
  for (const code of codes) {
    let r = svgCache.get(code);
    if (!r) {
      const id = `taki-mmd-${++seq}`;
      try {
        const { svg } = await api.render(id, stripMermaidConfig(code));
        let css = "";
        const body = svg.replace(/<style[^>]*>([\s\S]*?)<\/style>/gi, (_m, c: string) => {
          css += c;
          return "";
        });
        r = { svg: sanitizeHtml(body), css: sanitizeCss(css) };
      } catch (e) {
        r = { error: String((e as Error)?.message ?? e).split("\n")[0].slice(0, 200) };
      } finally {
        document.getElementById(id)?.remove();
        document.getElementById(`d${id}`)?.remove();
      }
      if (svgCache.size > 100) svgCache.clear();
      svgCache.set(code, r);
    }
    if ("svg" in r) {
      cssParts.push(r.css);
      results.push({ svg: r.svg });
    } else results.push(r);
  }
  return { results, css: cssParts.join("\n") };
}

const MERMAID_CSS = `.mermaid-block{margin:1em 0;overflow-x:auto}.mermaid-block svg{max-width:100%;height:auto}.mermaid-error{border-left:3px solid #c4312b;padding:4px 10px;background:#fdecea}.mermaid-error p{margin:0 0 6px;color:#a1261f}`;
const MATH_CSS = `.math-display{margin:1em 0;overflow-x:auto;overflow-y:hidden}.math-error{color:#a1261f;background:#fdecea;border-radius:4px;padding:0 4px}`;

async function enrich(md: string): Promise<{ html: string; css: string }> {
  let html = renderMarkdown(md);
  let css = MATH_CSS + MERMAID_CSS;
  const codes = mermaidBlocks(html);
  if (codes.length) {
    const m = await renderMermaid(codes);
    html = replaceMermaidBlocks(html, m.results);
    css += m.css;
  }
  if (hasMath(md)) css += await katexCss().catch(() => "");
  return { html, css };
}

/** Xem trước (bất đồng bộ khi có Mermaid/công thức). */
export async function richPreview(md: string): Promise<string> {
  const { html, css } = await enrich(md);
  return previewDocument(addCodeLineNumbers(html), { baseCss: MD_PREVIEW_CSS + css + DARK_PREVIEW_CSS, isFragment: true });
}

function titleOf(md: string, fallback: string) {
  const m = /^#\s+(.+)$/m.exec(md);
  return (m ? m[1] : fallback).replace(/[<>&"]/g, "");
}

/** HTML độc lập: CSS, phông KaTeX và SVG Mermaid đều nằm trong tệp (không CDN). */
export async function richStandaloneHtml(md: string, name: string): Promise<string> {
  const { html, css } = await enrich(md);
  // CSS sinh từ Mermaid đã qua sanitizeCss trong renderMermaid; `<` còn sót (nếu có) không thể đóng thẻ style.
  return `<!doctype html>\n<html lang="vi">\n<head>\n<meta charset="utf-8">\n<meta name="viewport" content="width=device-width, initial-scale=1">\n<title>${titleOf(md, name)}</title>\n<style>${DOCUMENT_CSS}${css.replace(/<\/style/gi, "<\\/style")}</style>\n</head>\n<body>\n${sanitizeHtml(html)}</body>\n</html>\n`;
}

/** HTML in A4, lề 2 cm, có công thức và sơ đồ. */
export async function richPrintHtml(md: string, name: string): Promise<string> {
  const { html, css } = await enrich(md);
  return `<!doctype html><html lang="vi"><head><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src data: blob:; style-src 'unsafe-inline'; font-src data:"><title>${titleOf(md, name)}</title><style>${DOCUMENT_CSS}${css.replace(/<\/style/gi, "<\\/style")}${PRINT_CSS}</style></head><body>${sanitizeHtml(html)}</body></html>`;
}
