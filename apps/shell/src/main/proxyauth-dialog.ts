import { BrowserWindow, session as electronSession } from "electron";
import { PROXY_CRED_MAX_BYTES, type ProxyPromptFn } from "./proxyauth";

/**
 * Hộp thoại đăng nhập proxy do tiến trình Main sở hữu (không qua renderer của ứng dụng):
 * cửa sổ riêng, phiên riêng chặn mọi mạng, tắt JavaScript; biểu mẫu gửi tới URL nội bộ `taki-proxy-auth:` và Main
 * chặn lại ở `will-navigate` (không bao giờ thật sự điều hướng). Mật khẩu chỉ tồn tại trong bộ nhớ Main.
 */

const esc = (s: string) => s.replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]!);

/** Chữ do proxy gửi (realm) là dữ liệu KHÔNG tin cậy: bỏ ký tự điều khiển/định hướng, cắt ngắn, hiển thị tách biệt. */
const cleanRealm = (r: string) => r.replace(/[\u0000-\u001f\u007f-\u009f\u200b-\u200f\u202a-\u202e\u2066-\u2069]/g, "").slice(0, 80);

export function proxyDialogHtml(o: { host: string; port: number; kind: string; realm?: string; retry: boolean; canRemember: boolean; error?: string }) {
  const title = o.kind === "socks5" ? "Proxy SOCKS cần đăng nhập" : "Proxy cần đăng nhập";
  return `<!doctype html><html lang="vi"><head><meta charset="utf-8">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; form-action taki-proxy-auth:">
<title>${title}</title><style>
body{font:14px system-ui,sans-serif;margin:0;padding:18px 20px;background:#fff;color:#1f2937}
h1{font-size:16px;margin:0 0 6px}p{margin:0 0 12px;color:#4b5563}label{display:block;margin:10px 0 4px;font-weight:600}
input[type=text],input[type=password]{width:100%;box-sizing:border-box;padding:7px 8px;border:1px solid #9ca3af;border-radius:6px;font:inherit}
.err{color:#b91c1c;font-weight:600}.row{display:flex;gap:8px;justify-content:flex-end;margin-top:16px}
button{padding:7px 14px;border-radius:6px;border:1px solid #9ca3af;background:#fff;font:inherit}button.pri{background:#1a5fd6;color:#fff;border-color:#1a5fd6}
.realm{font-size:12px;color:#6b7280;word-break:break-all}.chk{display:flex;align-items:center;gap:6px;margin-top:12px;font-weight:400}</style></head><body>
<form id="f" method="get" action="taki-proxy-auth:submit">
<h1>${title}</h1>
<p>Máy chủ proxy <b>${esc(o.host)}:${o.port}</b> yêu cầu tên đăng nhập để TAKI Office tải kho mẫu/gọi Trợ lý AI.</p>
${o.realm && cleanRealm(o.realm) ? `<p class="realm">Thông điệp do proxy cung cấp (chưa xác minh): <q>${esc(cleanRealm(o.realm))}</q></p>` : ""}
${o.error ? `<p class="err">${esc(o.error)}</p>` : o.retry ? '<p class="err">Tên đăng nhập hoặc mật khẩu không đúng — hãy nhập lại.</p>' : ""}
<label for="u">Tên đăng nhập</label><input id="u" name="u" type="text" autocomplete="username" autofocus maxlength="${PROXY_CRED_MAX_BYTES}">
<label for="p">Mật khẩu</label><input id="p" name="p" type="password" autocomplete="current-password" maxlength="${PROXY_CRED_MAX_BYTES}">
${o.canRemember ? '<label class="chk"><input type="checkbox" name="r" value="1" checked> Ghi nhớ trên máy này (mã hóa bằng kho bảo mật của hệ điều hành)</label>' : "<p>Thông tin chỉ được giữ đến khi thoát ứng dụng (máy chưa có kho bảo mật).</p>"}
<input type="hidden" name="a" value="ok">
</form>
<form id="c" method="get" action="taki-proxy-auth:submit"><input type="hidden" name="a" value="cancel"></form>
<div class="row"><button type="submit" form="c">Hủy</button><button class="pri" type="submit" form="f">Đăng nhập</button></div>
</body></html>`;
}

export function makeProxyPrompt(parent: () => BrowserWindow | null): ProxyPromptFn {
  return (info) =>
    new Promise((resolve) => {
      const ses = electronSession.fromPartition("taki-proxy-auth");
      ses.webRequest.onBeforeRequest((d, cb) => cb({ cancel: !(d.url.startsWith("data:") || d.url.startsWith("taki-proxy-auth:")) }));
      ses.setPermissionRequestHandler((_w, _p, cb) => cb(false));
      const owner = parent();
      const win = new BrowserWindow({
        width: 440,
        height: info.retry ? 380 : 350,
        resizable: false,
        minimizable: false,
        maximizable: false,
        modal: !!owner,
        parent: owner ?? undefined,
        title: "Đăng nhập proxy",
        autoHideMenuBar: true,
        show: false,
        webPreferences: { session: ses, javascript: false, sandbox: true, contextIsolation: true, nodeIntegration: false, webSecurity: true, spellcheck: false },
      });
      let settled = false;
      const done = (v: Parameters<typeof resolve>[0]) => {
        if (settled) return;
        settled = true;
        resolve(v);
        if (!win.isDestroyed()) win.destroy();
      };
      win.webContents.setWindowOpenHandler(() => ({ action: "deny" }));
      const onSubmit = (url: string) => {
        const q = new URL(url.replace(/^taki-proxy-auth:/, "http://x/")).searchParams;
        if (q.get("a") !== "ok") return done(null);
        const user = q.get("u") ?? "";
        const pass = q.get("p") ?? "";
        // Giới hạn theo BYTE (RFC 1929): ô nhập giới hạn ký tự, chữ có dấu có thể vượt 255 byte → hỏi lại, không cắt ngầm.
        const tooLong = Buffer.byteLength(user, "utf8") > PROXY_CRED_MAX_BYTES || Buffer.byteLength(pass, "utf8") > PROXY_CRED_MAX_BYTES;
        if (!user || tooLong) {
          void win.loadURL(`data:text/html;charset=utf-8,${encodeURIComponent(proxyDialogHtml({ ...info, error: user ? "Tên đăng nhập hoặc mật khẩu quá dài (tối đa 255 byte)." : "Hãy nhập tên đăng nhập." }))}`);
          return;
        }
        done({ user, pass, remember: info.canRemember && q.get("r") === "1" });
      };
      // Gửi biểu mẫu: bắt ở will-navigate; nếu Chromium coi lược đồ là giao thức ngoài thì bắt ở trình xử lý giao thức
      // riêng của phiên này (không đăng ký toàn cục).
      win.webContents.on("will-navigate", (e, url) => {
        e.preventDefault();
        if (url.startsWith("taki-proxy-auth:")) onSubmit(url);
      });
      if (!ses.protocol.isProtocolHandled("taki-proxy-auth")) {
        ses.protocol.handle("taki-proxy-auth", (req) => {
          for (const w of BrowserWindow.getAllWindows()) if (w.webContents.session === ses) w.emit("taki-proxy-submit", req.url);
          return new Response("", { status: 204 });
        });
      }
      (win as unknown as NodeJS.EventEmitter).on("taki-proxy-submit", (url: string) => onSubmit(url));
      win.on("closed", () => done(null));
      // Yêu cầu bị hủy (người dùng dừng, hết hạn) → đóng hộp thoại.
      if (info.signal?.aborted) return done(null);
      info.signal?.addEventListener("abort", () => done(null), { once: true });
      win.once("ready-to-show", () => win.show());
      void win.loadURL(`data:text/html;charset=utf-8,${encodeURIComponent(proxyDialogHtml(info))}`);
    });
}
