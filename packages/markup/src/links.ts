import { parse, type HTMLElement } from "node-html-parser";

/**
 * Kiểm tra liên kết và tài nguyên (HTML-04). Renderer không có quyền đọc thư mục nên đường dẫn tương đối
 * chỉ được liệt kê với trạng thái "unchecked"; neo #id được kiểm tra với id/name có trong tài liệu.
 */
export type LinkKind = "anchor" | "relative" | "remote" | "data" | "mailto" | "other";
export type LinkStatus = "ok" | "missing" | "unchecked" | "blocked";

export interface LinkRef {
  kind: LinkKind;
  /** Thẻ và thuộc tính chứa liên kết: "a[href]", "img[src]", "css url()"… */
  where: string;
  url: string;
  status: LinkStatus;
  /** Tài nguyên được tải khi hiển thị (ảnh, CSS, script…) — khác với liên kết điều hướng. */
  asset: boolean;
  reason?: string;
}

function kindOf(url: string): LinkKind {
  const u = url.trim();
  if (u.startsWith("#")) return "anchor";
  if (/^data:/i.test(u)) return "data";
  if (/^(mailto|tel):/i.test(u)) return "mailto";
  if (/^(https?:)?\/\//i.test(u)) return "remote";
  if (/^[a-z][a-z0-9+.-]*:/i.test(u)) return "other";
  return "relative";
}

const ASSET_ATTRS: [string, string][] = [
  ["img", "src"],
  ["script", "src"],
  ["link", "href"],
  ["source", "src"],
  ["video", "src"],
  ["video", "poster"],
  ["audio", "src"],
  ["iframe", "src"],
  ["embed", "src"],
  ["object", "data"],
  ["input", "src"],
];

export function checkLinks(html: string): LinkRef[] {
  const root = parse(html, { comment: false, blockTextElements: { script: true, style: true } });
  const ids = new Set<string>();
  for (const el of root.querySelectorAll("[id],[name]")) {
    const id = el.getAttribute("id");
    const nm = el.getAttribute("name");
    if (id) ids.add(id);
    if (nm && (el.rawTagName || "").toLowerCase() === "a") ids.add(nm);
  }
  const out: LinkRef[] = [];
  const push = (where: string, url: string, asset: boolean) => {
    const u = url.trim();
    if (!u) return;
    const kind = kindOf(u);
    let status: LinkStatus = "unchecked";
    let reason: string | undefined;
    if (kind === "anchor") {
      const target = safeDecode(u.slice(1));
      status = target === "" || target === "top" || ids.has(target) ? "ok" : "missing";
      if (status === "missing") reason = `Không có phần tử id="${target}" trong trang`;
    } else if (kind === "data" || kind === "mailto") status = "ok";
    else if (kind === "remote") {
      status = asset ? "blocked" : "unchecked";
      reason = asset ? "Tài nguyên mạng bị chặn trong xem trước (không tự tải)" : "Liên kết ngoài — không tự kiểm tra (không truy cập mạng)";
    } else if (kind === "relative") reason = "Chưa kiểm tra (cần quyền đọc thư mục chứa tệp)";
    else {
      status = "blocked";
      reason = "Giao thức không được hỗ trợ";
    }
    out.push({ kind, where, url: u, status, asset, reason });
  };
  for (const a of root.querySelectorAll("a[href]")) push("a[href]", a.getAttribute("href") ?? "", false);
  for (const [tag, attr] of ASSET_ATTRS) for (const el of root.querySelectorAll(`${tag}[${attr}]`)) push(`${tag}[${attr}]`, el.getAttribute(attr) ?? "", tag !== "link" || /stylesheet|icon|preload/i.test(el.getAttribute("rel") ?? "stylesheet"));
  for (const el of root.querySelectorAll("[srcset]")) for (const c of parseSrcset(el.getAttribute("srcset") ?? "")) push(`${(el.rawTagName || "").toLowerCase()}[srcset]`, c.url, true);
  const css = [...root.querySelectorAll("style")].map((s) => s.text).join("\n") + "\n" + root.querySelectorAll("[style]").map((e) => e.getAttribute("style") ?? "").join("\n");
  for (const m of css.matchAll(/url\(\s*['"]?([^'")]+)['"]?\s*\)/g)) push("css url()", m[1], true);
  for (const m of css.matchAll(/@import\s+(?:url\()?['"]([^'"]+)['"]/g)) push("css @import", m[1], true);
  return out;
}

/** Danh sách tài nguyên (không trùng) cần cho trang hiển thị đầy đủ. */
export function listAssets(html: string): LinkRef[] {
  const seen = new Set<string>();
  return checkLinks(html).filter((l) => l.asset && l.kind !== "data" && !seen.has(l.url) && seen.add(l.url));
}

/**
 * Tách srcset theo chuẩn HTML: URL là dãy ký tự không trắng (có thể chứa dấu phẩy, vd. data:…;base64,…),
 * dấu phẩy cuối URL hoặc sau mô tả mới là ranh giới ứng viên.
 */
export function parseSrcset(v: string): { url: string; desc: string }[] {
  const out: { url: string; desc: string }[] = [];
  let i = 0;
  while (i < v.length) {
    while (i < v.length && /[\s,]/.test(v[i])) i++;
    if (i >= v.length) break;
    let j = i;
    while (j < v.length && !/\s/.test(v[j])) j++;
    let url = v.slice(i, j);
    let desc = "";
    if (url.endsWith(",")) {
      url = url.replace(/,+$/, "");
      i = j;
    } else {
      let k = j;
      let paren = 0;
      while (k < v.length && (v[k] !== "," || paren > 0)) {
        if (v[k] === "(") paren++;
        else if (v[k] === ")") paren = Math.max(0, paren - 1);
        k++;
      }
      desc = v.slice(j, k).trim();
      i = k + 1;
    }
    if (url) out.push({ url, desc });
  }
  return out;
}

/** Giải mã %XX; chuỗi hỏng (vd. "#%E0%A4%A") được giữ nguyên thay vì ném lỗi. */
function safeDecode(s: string): string {
  try {
    return decodeURIComponent(s);
  } catch {
    return s;
  }
}

const MIME_BY_EXT: Record<string, string> = {
  css: "text/css",
  png: "image/png",
  jpg: "image/jpeg",
  jpeg: "image/jpeg",
  gif: "image/gif",
  webp: "image/webp",
  svg: "image/svg+xml",
  avif: "image/avif",
  bmp: "image/bmp",
  ico: "image/x-icon",
  woff: "font/woff",
  woff2: "font/woff2",
  ttf: "font/ttf",
  otf: "font/otf",
  mp4: "video/mp4",
  webm: "video/webm",
  mp3: "audio/mpeg",
  ogg: "audio/ogg",
  wav: "audio/wav",
};

/** Đặt lại mime của data: URI theo phần mở rộng tệp (FileReader trả "application/octet-stream" hoặc rỗng cho .css trên một số hệ). */
export function fixDataUriMime(uri: string, fileName: string): string {
  const ext = /\.([a-z0-9]+)$/i.exec(fileName)?.[1]?.toLowerCase();
  const mime = ext ? MIME_BY_EXT[ext] : undefined;
  if (!mime) return uri;
  return uri.replace(/^data:[^;,]*/i, `data:${mime}`);
}

/** Ghép đường dẫn tương đối `rel` vào thư mục của `base` (cả hai đều tương đối với trang HTML). */
function resolveRelative(base: string, rel: string): string {
  if (/^([a-z][a-z0-9+.-]*:|\/|#)/i.test(rel)) return rel;
  const clean = base.split(/[?#]/)[0];
  const dir = clean.includes("/") ? clean.slice(0, clean.lastIndexOf("/") + 1) : "";
  const parts: string[] = [];
  let up = 0;
  for (const seg of (dir + rel).split("/")) {
    if (seg === "" || seg === ".") continue;
    if (seg === "..") {
      if (parts.length) parts.pop();
      else up++;
    } else parts.push(seg);
  }
  const tail = /\/$/.test(rel) ? "/" : "";
  return "../".repeat(up) + parts.join("/") + tail;
}

const CSS_URL = /url\(\s*(['"]?)([^'")]+)\1\s*\)/gi;

/** Giải mã data: URI văn bản (base64 hoặc %XX) thành chuỗi; trả undefined nếu không phải data:. */
function dataUriText(d: string): string | undefined {
  const m = /^data:[^,]*?(;base64)?,(.*)$/is.exec(d);
  if (!m) return undefined;
  try {
    return m[1] ? atobUtf8(m[2]) : decodeURIComponent(m[2]);
  } catch {
    return undefined;
  }
}

/**
 * Đóng gói HTML thành MỘT tệp: thay các tài nguyên người dùng đã chọn bằng data: URI.
 * Chỉ tài nguyên có trong `provided` được nhúng; tài nguyên còn lại giữ nguyên đường dẫn (báo lại cho người dùng).
 * Script không bao giờ được nhúng (giữ nguyên thẻ script nguồn nếu có — trình biên tập không chạy chúng).
 * url() chỉ được thay trong CSS thật (<style>, thuộc tính style) — không đụng tới script, văn bản, <pre>.
 */
export function bundleHtml(html: string, provided: Record<string, string>): { html: string; inlined: string[]; remaining: string[] } {
  const root = parse(html, { comment: true, blockTextElements: { script: true, style: true, pre: true, textarea: true } });
  const inlined = new Set<string>();
  const sub = (u: string | undefined) => {
    if (!u) return undefined;
    const key = u.trim();
    if (Object.prototype.hasOwnProperty.call(provided, key) && provided[key]) {
      inlined.add(key);
      return provided[key];
    }
    return undefined;
  };
  /** Thay url() trong CSS; `base` là đường dẫn tệp CSS (để giải url tương đối theo tệp CSS). */
  const rewriteCss = (css: string, base?: string) =>
    css.replace(CSS_URL, (m, _q: string, raw: string) => {
      const u = raw.trim();
      if (/^data:/i.test(u)) return m;
      const target = base ? resolveRelative(base, u) : u;
      const d = sub(target);
      if (d) return `url("${d.replace(/"/g, "%22")}")`;
      return target !== u ? `url("${target.replace(/"/g, "%22")}")` : m;
    });

  for (const [tag, attr] of ASSET_ATTRS) {
    if (tag === "script" || tag === "iframe" || tag === "embed" || tag === "object") continue;
    for (const el of root.querySelectorAll(`${tag}[${attr}]`) as HTMLElement[]) {
      const href = el.getAttribute(attr);
      const d = sub(href);
      if (!d) continue;
      if (tag === "link" && /stylesheet/i.test(el.getAttribute("rel") ?? "")) {
        // CSS: nhúng nội dung thành <style> bất kể mime của data URI; url() bên trong giải theo vị trí tệp CSS.
        const text = dataUriText(d);
        if (text !== undefined) {
          const media = el.getAttribute("media");
          const css = rewriteCss(text, href?.trim()).replace(/<\/style/gi, "<\\/style");
          el.replaceWith(`<style${media ? ` media="${media.replace(/[&"<>]/g, "")}"` : ""}>${css}</style>`);
          continue;
        }
      }
      el.setAttribute(attr, d);
    }
  }
  for (const el of root.querySelectorAll("[srcset]") as HTMLElement[]) {
    const v = el.getAttribute("srcset") ?? "";
    let changed = false;
    const parts = parseSrcset(v).map(({ url, desc }) => {
      const d = sub(url);
      if (d) changed = true;
      return [d ?? url, desc].filter(Boolean).join(" ");
    });
    if (changed) el.setAttribute("srcset", parts.join(", "));
  }
  for (const el of root.querySelectorAll("style") as HTMLElement[]) {
    const css = el.text;
    const next = rewriteCss(css);
    if (next !== css) el.set_content(next.replace(/<\/style/gi, "<\\/style"));
  }
  for (const el of root.querySelectorAll("[style]") as HTMLElement[]) {
    const css = el.getAttribute("style") ?? "";
    const next = rewriteCss(css);
    if (next !== css) el.setAttribute("style", next);
  }
  const out = root.toString();
  const remaining = listAssets(out)
    .filter((a) => a.kind === "relative" || a.kind === "remote")
    .map((a) => a.url);
  return { html: out, inlined: [...inlined], remaining };
}

function atobUtf8(b64: string): string {
  const bin = typeof atob === "function" ? atob(b64) : Buffer.from(b64, "base64").toString("binary");
  const bytes = Uint8Array.from(bin, (c) => c.charCodeAt(0));
  return new TextDecoder().decode(bytes);
}
