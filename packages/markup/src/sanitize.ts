import { parse, HTMLElement, type Node } from "node-html-parser";

const DROP_TAGS = new Set(["script", "iframe", "object", "embed", "base", "frame", "frameset", "applet", "portal", "noscript"]);
const URL_ATTRS = ["href", "src", "action", "formaction", "xlink:href", "poster", "background", "srcset", "data"];

function badUrl(v: string): boolean {
  const s = v.replace(/[\u0000- ]/g, "").toLowerCase();
  return s.startsWith("javascript:") || s.startsWith("vbscript:") || (s.startsWith("data:") && !s.startsWith("data:image/") && !s.startsWith("data:font/"));
}

function walk(node: Node) {
  if (!(node instanceof HTMLElement)) return;
  for (const child of [...node.childNodes]) {
    if (child instanceof HTMLElement) {
      const tag = (child.rawTagName || "").toLowerCase();
      if (DROP_TAGS.has(tag)) {
        child.remove();
        continue;
      }
      if (tag === "meta" && /refresh/i.test(child.getAttribute("http-equiv") ?? "")) {
        child.remove();
        continue;
      }
      for (const name of Object.keys(child.attributes)) {
        const lname = name.toLowerCase();
        const val = child.getAttribute(name) ?? "";
        if (lname.startsWith("on")) child.removeAttribute(name);
        else if (URL_ATTRS.includes(lname) && badUrl(val)) child.removeAttribute(name);
        else if (lname === "style" && /expression\s*\(|javascript:|url\s*\(\s*['"]?\s*javascript:/i.test(val)) child.removeAttribute(name);
      }
      walk(child);
    }
  }
}

/**
 * Làm sạch HTML cho preview/xuất: bỏ script, handler on*, javascript:, iframe/object/embed, base, meta refresh.
 * Nội dung tệp là đầu vào không tin cậy (NFR-06). Chạy được cả Node lẫn trình duyệt.
 */
export function sanitizeHtml(html: string): string {
  const root = parse(html, { comment: false, blockTextElements: { script: true, noscript: true, style: true, pre: true, textarea: true } });
  walk(root);
  return root.toString();
}

/** Tài nguyên ngoài/tương đối mà preview sẽ chặn (HTML-02). */
export function findExternalRefs(html: string): string[] {
  const root = parse(html, { comment: false, blockTextElements: { script: true, style: true, pre: true } });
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

/** Tạo srcdoc cô lập cho iframe sandbox="" (không script, không mạng). */
export function previewDocument(html: string, opts: { baseCss?: string; isFragment?: boolean } = {}): string {
  const clean = sanitizeHtml(html);
  const csp = `<meta http-equiv="Content-Security-Policy" content="${PREVIEW_CSP}">`;
  const css = opts.baseCss ? `<style>${opts.baseCss}</style>` : "";
  const isFull = !opts.isFragment && /<html[\s>]/i.test(clean);
  if (isFull) {
    if (/<head[^>]*>/i.test(clean)) return clean.replace(/<head([^>]*)>/i, `<head$1>${csp}${css}`);
    return clean.replace(/<html([^>]*)>/i, `<html$1><head>${csp}${css}</head>`);
  }
  return `<!doctype html><html lang="vi"><head><meta charset="utf-8">${csp}${css}</head><body>${clean}</body></html>`;
}

/** Lấy phần body (hoặc toàn bộ nếu là fragment). */
export function bodyOf(html: string): string {
  const m = /<body[^>]*>([\s\S]*)<\/body>/i.exec(html);
  return m ? m[1] : html.replace(/<!doctype[^>]*>/i, "").replace(/<\/?(html|head)[^>]*>/gi, "").replace(/<(title|meta|link)[^>]*>(?:[^<]*<\/title>)?/gi, "");
}
