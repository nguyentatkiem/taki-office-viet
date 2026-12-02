import { promises as fsp } from "node:fs";
import path from "node:path";

/**
 * Giao thức app:// phục vụ giao diện (renderer) — thay cho file://.
 *
 * Lý do bảo mật: với file://, CSP 'self' khớp MỌI tệp trên đĩa, nên một lỗ chèn HTML trong tài liệu có thể chạy
 * script/tải ảnh từ tệp kẻ tấn công đặt sẵn (Downloads…). Với app://taki/, 'self' chỉ là thư mục renderer.
 */
export const APP_SCHEME = "app";
export const APP_HOST = "taki";
export const APP_ORIGIN = `${APP_SCHEME}://${APP_HOST}`;

const MIME: Record<string, string> = {
  ".html": "text/html; charset=utf-8",
  ".js": "text/javascript; charset=utf-8",
  ".mjs": "text/javascript; charset=utf-8",
  ".cjs": "text/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".map": "application/json; charset=utf-8",
  ".wasm": "application/wasm",
  ".svg": "image/svg+xml",
  ".png": "image/png",
  ".jpg": "image/jpeg",
  ".jpeg": "image/jpeg",
  ".gif": "image/gif",
  ".webp": "image/webp",
  ".ico": "image/x-icon",
  ".woff": "font/woff",
  ".woff2": "font/woff2",
  ".ttf": "font/ttf",
  ".otf": "font/otf",
  ".gz": "application/gzip",
  ".txt": "text/plain; charset=utf-8",
  ".bcmap": "application/octet-stream",
  ".pfb": "application/octet-stream",
};

/**
 * Ánh xạ URL app://taki/... sang tệp trong `root`. Trả null nếu URL sai host/scheme hoặc thoát ra ngoài `root`
 * (../, %2e%2e, đường dẫn tuyệt đối, ký tự NUL, dấu \ trên Windows).
 */
export function resolveAppUrl(rawUrl: string, root: string): string | null {
  let u: URL;
  try {
    u = new URL(rawUrl);
  } catch {
    return null;
  }
  if (u.protocol !== `${APP_SCHEME}:` || u.hostname !== APP_HOST) return null;
  let rel: string;
  try {
    rel = decodeURIComponent(u.pathname);
  } catch {
    return null;
  }
  if (rel.includes("\0") || rel.includes("\\")) return null;
  rel = rel.replace(/^\/+/, "") || "index.html";
  const base = path.resolve(root);
  const full = path.resolve(base, rel);
  const r = path.relative(base, full);
  if (!r || r.startsWith("..") || path.isAbsolute(r)) return null;
  return full;
}

export function mimeFor(file: string): string {
  return MIME[path.extname(file).toLowerCase()] ?? "application/octet-stream";
}

/** Bộ xử lý cho protocol.handle: chỉ đọc tệp thường trong `root` (không theo liên kết ra ngoài). */
export function appProtocolHandler(root: string) {
  const realRoot = fsp.realpath(root).catch(() => path.resolve(root));
  return async (req: Request): Promise<Response> => {
    const file = resolveAppUrl(req.url, root);
    if (!file) return new Response("Not found", { status: 404 });
    try {
      const [real, rr] = [await fsp.realpath(file), await realRoot];
      const rel = path.relative(rr, real);
      if (!rel || rel.startsWith("..") || path.isAbsolute(rel)) return new Response("Not found", { status: 404 });
      const st = await fsp.stat(real);
      if (!st.isFile()) return new Response("Not found", { status: 404 });
      const body = await fsp.readFile(real);
      return new Response(body, { status: 200, headers: { "content-type": mimeFor(real), "cache-control": "no-cache" } });
    } catch {
      return new Response("Not found", { status: 404 });
    }
  };
}
