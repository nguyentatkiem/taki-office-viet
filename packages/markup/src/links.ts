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
      const target = decodeURIComponent(u.slice(1));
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
  for (const el of root.querySelectorAll("[srcset]")) for (const part of (el.getAttribute("srcset") ?? "").split(",")) push(`${(el.rawTagName || "").toLowerCase()}[srcset]`, part.trim().split(/\s+/)[0] ?? "", true);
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
 * Đóng gói HTML thành MỘT tệp: thay các tài nguyên người dùng đã chọn bằng data: URI.
 * Chỉ tài nguyên có trong `provided` được nhúng; tài nguyên còn lại giữ nguyên đường dẫn (báo lại cho người dùng).
 * Script không bao giờ được nhúng (giữ nguyên thẻ script nguồn nếu có — trình biên tập không chạy chúng).
 */
export function bundleHtml(html: string, provided: Record<string, string>): { html: string; inlined: string[]; remaining: string[] } {
  const root = parse(html, { comment: true, blockTextElements: { script: true, style: true, pre: true, textarea: true } });
  const inlined = new Set<string>();
  const sub = (u: string | undefined) => {
    if (!u) return undefined;
    const key = u.trim();
    if (provided[key]) {
      inlined.add(key);
      return provided[key];
    }
    return undefined;
  };
  for (const [tag, attr] of ASSET_ATTRS) {
    if (tag === "script" || tag === "iframe" || tag === "embed" || tag === "object") continue;
    for (const el of root.querySelectorAll(`${tag}[${attr}]`) as HTMLElement[]) {
      const d = sub(el.getAttribute(attr));
      if (!d) continue;
      if (tag === "link" && /stylesheet/i.test(el.getAttribute("rel") ?? "")) {
        // CSS: nhúng nội dung thành <style> (data URI dạng text/css được giải mã)
        const m = /^data:text\/css(;base64)?,(.*)$/s.exec(d);
        if (m) {
          const text = m[1] ? atobUtf8(m[2]) : decodeURIComponent(m[2]);
          el.replaceWith(`<style>${text.replace(/<\/style/gi, "<\\/style")}</style>`);
          continue;
        }
      }
      el.setAttribute(attr, d);
    }
  }
  let out = root.toString();
  out = out.replace(/url\(\s*(['"]?)([^'")]+)\1\s*\)/g, (m, _q: string, u: string) => {
    const d = sub(u);
    return d ? `url("${d}")` : m;
  });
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
