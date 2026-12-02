import { parse, HTMLElement, TextNode, type Node } from "node-html-parser";
import { parseSrcset } from "./links";

/**
 * Bộ lọc HTML theo DANH SÁCH CHO PHÉP và TỰ TUẦN TỰ HÓA LẠI.
 *
 * Không trả lại chuỗi gốc: mọi phần tử được ghi lại từ cây đã phân tích, chỉ với thẻ/thuộc tính hợp lệ,
 * giá trị luôn được bọc ngoặc kép và thoát ký tự. Nhờ vậy trình duyệt thấy đúng thứ bộ lọc đã kiểm,
 * tránh lỗi "parser differential" (cách bộ phân tích và trình duyệt hiểu HTML khác nhau).
 * Nội dung tệp là đầu vào không tin cậy (NFR-06). Chạy được cả Node lẫn trình duyệt.
 */

/** Bỏ cả phần tử và toàn bộ nội dung bên trong. */
const DROP_SUBTREE = new Set([
  "script", "iframe", "object", "embed", "base", "frame", "frameset", "applet", "portal", "noscript", "template",
  "math", "link", "foreignobject", "animate", "animatemotion", "animatetransform", "set", "use", "handler", "listener",
  "xml", "xss", "param", "dialog", "canvas", "audio", "video", "track", "slot", "noembed", "noframes", "plaintext", "xmp",
]);

const HTML_TAGS = new Set([
  "html", "head", "body", "title", "meta", "style",
  "div", "span", "p", "br", "hr", "h1", "h2", "h3", "h4", "h5", "h6", "a", "img", "picture", "source",
  "ul", "ol", "li", "dl", "dt", "dd", "table", "thead", "tbody", "tfoot", "tr", "td", "th", "caption", "colgroup", "col",
  "strong", "b", "em", "i", "u", "s", "strike", "del", "ins", "sub", "sup", "small", "big", "mark", "code", "pre", "kbd",
  "samp", "var", "blockquote", "q", "cite", "abbr", "address", "figure", "figcaption", "section", "article", "header",
  "footer", "nav", "main", "aside", "details", "summary", "time", "label", "input", "font", "center", "wbr", "ruby", "rt", "rp",
]);

const SVG_TAGS = new Set([
  "svg", "g", "path", "rect", "circle", "ellipse", "line", "polyline", "polygon", "text", "tspan", "defs",
  "lineargradient", "radialgradient", "stop", "title", "desc", "clippath", "mask", "pattern", "symbol", "marker",
]);
/** Tên đúng chữ hoa/thường của thẻ SVG khi ghi lại. */
const SVG_CASE: Record<string, string> = { lineargradient: "linearGradient", radialgradient: "radialGradient", clippath: "clipPath" };

const VOID = new Set(["br", "hr", "img", "meta", "col", "source", "input", "wbr"]);

const GLOBAL_ATTRS = new Set(["id", "class", "style", "title", "lang", "dir", "align", "valign", "width", "height", "hidden", "role", "translate"]);
const TAG_ATTRS: Record<string, string[]> = {
  a: ["href", "name"],
  img: ["src", "srcset", "alt", "loading", "border"],
  source: ["srcset", "type", "media"],
  ol: ["start", "type", "reversed"],
  ul: ["type"],
  li: ["value", "type"],
  td: ["colspan", "rowspan", "bgcolor", "nowrap", "headers", "scope"],
  th: ["colspan", "rowspan", "bgcolor", "nowrap", "headers", "scope"],
  table: ["border", "cellpadding", "cellspacing", "bgcolor", "summary"],
  tr: ["bgcolor"],
  col: ["span"],
  colgroup: ["span"],
  font: ["color", "face", "size"],
  time: ["datetime"],
  details: ["open"],
  meta: ["charset", "name", "content"],
  input: ["type", "checked", "disabled"],
  html: ["xmlns"],
  q: ["cite"],
  blockquote: ["cite"],
  del: ["datetime"],
  ins: ["datetime"],
  body: ["bgcolor"],
};
const SVG_ATTRS = new Set([
  "viewbox", "xmlns", "d", "fill", "stroke", "stroke-width", "x", "y", "x1", "y1", "x2", "y2", "cx", "cy", "r", "rx", "ry",
  "points", "transform", "opacity", "fill-opacity", "stroke-opacity", "stroke-linecap", "stroke-linejoin", "stroke-dasharray",
  "font-size", "font-family", "font-weight", "text-anchor", "dominant-baseline", "offset", "stop-color", "stop-opacity",
  "gradientunits", "gradienttransform", "preserveaspectratio", "fill-rule", "clip-rule", "clip-path", "mask", "dx", "dy",
  "patternunits", "markerwidth", "markerheight", "refx", "refy", "orient", "marker-end", "marker-start", "version",
]);
const SVG_ATTR_CASE: Record<string, string> = {
  viewbox: "viewBox", gradientunits: "gradientUnits", gradienttransform: "gradientTransform", preserveaspectratio: "preserveAspectRatio",
  patternunits: "patternUnits", markerwidth: "markerWidth", markerheight: "markerHeight", refx: "refX", refy: "refY",
};
const URL_ATTRS = new Set(["href", "src", "cite"]);

function esc(s: string): string {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}
function escAttr(s: string): string {
  return s.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}
function decode(s: string): string {
  return s.replace(/&(#x[0-9a-f]+|#\d+|amp|lt|gt|quot|apos|nbsp);?/gi, (m, e: string) => {
    const k = e.toLowerCase();
    if (k[0] === "#") {
      const cp = k[1] === "x" ? parseInt(k.slice(2), 16) : parseInt(k.slice(1), 10);
      return Number.isFinite(cp) && cp > 0 && cp < 0x110000 ? String.fromCodePoint(cp) : "";
    }
    return ({ amp: "&", lt: "<", gt: ">", quot: '"', apos: "'", nbsp: " " } as Record<string, string>)[k] ?? m;
  });
}

/** URL an toàn: không javascript:/vbscript:/data: ngoài ảnh/phông (đã giải mã thực thể và bỏ ký tự điều khiển). */
export function safeUrl(v: string): boolean {
  const s = decode(v).replace(/[\u0000- \u007f-\u009f]/g, "").toLowerCase();
  const m = /^([a-z][a-z0-9+.-]*):/.exec(s);
  if (!m) return true; // tương đối, #neo
  const scheme = m[1];
  if (scheme === "http" || scheme === "https" || scheme === "mailto" || scheme === "tel" || scheme === "blob") return true;
  if (scheme === "data") return /^data:(image\/(png|jpe?g|gif|webp|bmp|avif)|font\/)/.test(s);
  return false;
}

/** Giải mã escape CSS (\\75rl → url, \\@ → @) để bộ lọc không bị qua mặt. */
function decodeCssEscapes(css: string): string {
  return css.replace(/\\(?:([0-9a-fA-F]{1,6})[ \t\n\r\f]?|\r\n|([\s\S]))/g, (m, hex: string | undefined, ch: string | undefined) => {
    if (hex) {
      const cp = parseInt(hex, 16);
      return cp === 0 || cp > 0x10ffff || (cp >= 0xd800 && cp <= 0xdfff) ? "\ufffd" : String.fromCodePoint(cp);
    }
    if (ch === undefined || ch === "\n" || ch === "\r" || ch === "\f" || m === "\\\r\n") return "";
    return ch;
  });
}

/**
 * Làm sạch CSS: giải mã escape, bỏ @import, expression(), behavior, -moz-binding, image-set(), url() không phải data:.
 * Mọi ký tự `<` được thay bằng escape CSS `\\3c ` nên không thể đóng thẻ <style> (kể cả `</sty</stylele>`).
 * Lặp tới khi ổn định để chống lồng ghép.
 */
export function sanitizeCss(css: string): string {
  let cur = css;
  for (let i = 0; i < 5; i++) {
    const next = sanitizeCssOnce(cur);
    if (next === cur) break;
    cur = next;
  }
  return cur;
}

function sanitizeCssOnce(css: string): string {
  return decodeCssEscapes(decode(css).replace(/\u0000/g, ""))
    .replace(/\/\*[\s\S]*?(\*\/|$)/g, "")
    .replace(/@import[^;]*;?/gi, "")
    .replace(/@charset[^;]*;?/gi, "")
    .replace(/@namespace[^;]*;?/gi, "")
    .replace(/expression\s*\(/gi, "(")
    .replace(/(behavior|-moz-binding)\s*:[^;}]*/gi, "")
    .replace(/(-webkit-)?image-set\s*\(/gi, "none-blocked(")
    .replace(/url\s*\(\s*(['"]?)([^'")]*)\1\s*\)/gi, (_m, _q: string, u: string) => (/^data:(image|font)\//i.test(u.trim()) ? `\u0000("${u.trim().replace(/["\\<>]/g, "")}")` : "none"))
    .replace(/url\s*\(/gi, "none-blocked(")
    .replace(/\u0000\(/g, "url(")
    .replace(/javascript\s*:/gi, "")
    .replace(/</g, "\\3c ");
}

function serializeChildren(node: HTMLElement, ctx: { svg: boolean }): string {
  let out = "";
  for (const child of node.childNodes) out += serializeNode(child, ctx);
  return out;
}

function serializeNode(node: Node, ctx: { svg: boolean }): string {
  if (node instanceof TextNode) return esc(decode(node.rawText));
  if (!(node instanceof HTMLElement)) return "";
  const tag = (node.rawTagName || "").toLowerCase();
  if (!tag) return serializeChildren(node, ctx);
  if (DROP_SUBTREE.has(tag)) return "";
  if (tag === "meta" && node.getAttribute("http-equiv") !== undefined) return "";

  const inSvg = ctx.svg || tag === "svg";
  if (tag === "style") {
    // <style> trong SVG/MathML được trình duyệt phân tích như markup → bỏ hẳn.
    if (ctx.svg) return "";
    return `<style>${sanitizeCss(node.text)}</style>`;
  }
  const allowed = inSvg ? SVG_TAGS.has(tag) : HTML_TAGS.has(tag);
  if (!allowed) return serializeChildren(node, { svg: inSvg }); // thẻ lạ: giữ nội dung, bỏ thẻ
  if (tag === "title" || tag === "textarea") return `<${tag}>${esc(node.text)}</${tag}>`;

  let attrs = "";
  const extra = TAG_ATTRS[tag] ?? [];
  for (const [rawName, rawVal] of Object.entries(node.attributes)) {
    const name = rawName.toLowerCase();
    if (!/^[a-z][a-z0-9:_-]*$/.test(name)) continue;
    const val = String(rawVal ?? "");
    let ok = false;
    if (name.startsWith("on")) ok = false;
    else if (inSvg) ok = SVG_ATTRS.has(name) || GLOBAL_ATTRS.has(name) || name.startsWith("data-") || name.startsWith("aria-");
    else ok = GLOBAL_ATTRS.has(name) || extra.includes(name) || name.startsWith("data-") || name.startsWith("aria-");
    if (!ok) continue;
    if (tag === "input" && name === "type" && val.toLowerCase() !== "checkbox") continue;
    let v = val;
    if (URL_ATTRS.has(name) && !safeUrl(v)) continue;
    if (name === "srcset") {
      const parts = parseSrcset(v)
        .filter((c) => safeUrl(c.url))
        .map((c) => [c.url, c.desc].filter(Boolean).join(" "));
      if (!parts.length) continue;
      v = parts.join(", ");
    }
    if (name === "style") v = sanitizeCss(v);
    if (["fill", "stroke", "mask", "clip-path", "marker-end", "marker-start"].includes(name) && /url\s*\(/i.test(v) && !/^url\(\s*['"]?#/i.test(v)) continue;
    const outName = inSvg ? SVG_ATTR_CASE[name] ?? name : name;
    attrs += ` ${outName}="${escAttr(v)}"`;
  }
  if (tag === "input") attrs += " disabled";
  const outTag = inSvg ? SVG_CASE[tag] ?? tag : tag;
  if (VOID.has(tag) && !inSvg) return `<${outTag}${attrs}>`;
  return `<${outTag}${attrs}>${serializeChildren(node, { svg: inSvg })}</${outTag}>`;
}

/**
 * Làm sạch HTML cho preview/xuất: chỉ giữ thẻ/thuộc tính an toàn; bỏ script, handler on*, javascript:,
 * iframe/object/embed, base, meta http-equiv, link, @import, SVG hoạt ảnh, MathML.
 */
export function sanitizeHtml(html: string): string {
  // Bỏ khai báo doctype (và BOM) trước khi phân tích: node-html-parser coi nó là văn bản, nếu giữ lại sẽ
  // thành chữ "&lt;!doctype&gt;" đứng trước <html>, đẩy <head> (và thẻ CSP) ra ngoài phần head.
  const doctype = /^\uFEFF?\s*<!doctype html/i.test(html) ? "<!doctype html>" : "";
  const body = html.replace(/^\uFEFF?\s*<!doctype[^>]*>/i, "");
  const root = parse(body, { comment: false, lowerCaseTagName: false, blockTextElements: { script: true, noscript: true, style: true, textarea: true, xmp: true, plaintext: true, noembed: true, noframes: true } });
  return doctype + serializeChildren(root, { svg: false });
}

/** Tài nguyên ngoài/tương đối mà preview sẽ chặn (HTML-02). */
export function findExternalRefs(html: string): string[] {
  const root = parse(html, { comment: false, blockTextElements: { script: true, style: true } });
  const out = new Set<string>();
  for (const el of root.querySelectorAll("[src],[href],[srcset],[poster]")) {
    const tag = (el.rawTagName || "").toLowerCase();
    for (const a of ["src", "href", "poster"]) {
      const v = el.getAttribute(a);
      if (!v) continue;
      if (a === "href" && tag === "a") continue; // liên kết điều hướng, không tải
      if (/^(data:|blob:|#|about:)/i.test(v.trim())) continue;
      out.add(v.trim());
    }
    const srcset = el.getAttribute("srcset");
    if (srcset) srcset.split(",").map((s) => s.trim().split(/\s+/)[0]).filter((u) => u && !/^data:/i.test(u)).forEach((u) => out.add(u));
  }
  for (const st of root.querySelectorAll("style")) {
    for (const m of st.text.matchAll(/url\(\s*['"]?([^'")]+)['"]?\s*\)|@import\s+['"]([^'"]+)['"]/g)) {
      const u = (m[1] ?? m[2]).trim();
      if (!/^data:/i.test(u)) out.add(u);
    }
  }
  return [...out];
}

export const PREVIEW_CSP = "default-src 'none'; img-src data: blob:; style-src 'unsafe-inline'; font-src data:; media-src data: blob:";

/** Thẻ mở <head> thật (không khớp nhầm <header>). */
export const HEAD_OPEN = /<head(\s[^>]*)?>/i;

/** Tạo srcdoc cô lập cho iframe sandbox="" (không script, không mạng). */
export function previewDocument(html: string, opts: { baseCss?: string; isFragment?: boolean } = {}): string {
  const clean = sanitizeHtml(html);
  const csp = `<meta http-equiv="Content-Security-Policy" content="${PREVIEW_CSP}">`;
  const css = opts.baseCss ? `<style>${opts.baseCss}</style>` : "";
  const isFull = !opts.isFragment && /<html[\s>]/i.test(clean);
  if (isFull) {
    if (HEAD_OPEN.test(clean)) return clean.replace(HEAD_OPEN, (m) => `${m}${csp}${css}`);
    return clean.replace(/<html([^>]*)>/i, `<html$1><head>${csp}${css}</head>`);
  }
  return `<!doctype html><html lang="vi"><head><meta charset="utf-8">${csp}${css}</head><body>${clean}</body></html>`;
}

/** Lấy phần body (hoặc toàn bộ nếu là fragment). */
export function bodyOf(html: string): string {
  const m = /<body(?:\s[^>]*)?>([\s\S]*)<\/body>/i.exec(html);
  return m ? m[1] : html.replace(/<!doctype[^>]*>/i, "").replace(/<\/?(html|head)(\s[^>]*)?>/gi, "").replace(/<(title|meta|link)(\s[^>]*)?>(?:[^<]*<\/title>)?/gi, "");
}
