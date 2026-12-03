// E2E (Electron thật): hộp thoại "Đăng nhập proxy" do Main sở hữu (N2).
// Gõ phím thật vào cửa sổ: Enter = Đăng nhập (không phải Hủy), Tab→Hủy, hủy yêu cầu đóng hộp thoại, giới hạn 255 byte,
// realm do proxy gửi hiển thị như dữ liệu chưa xác minh (đã thoát HTML).
// Chạy: xvfb-run -a node tests/e2e/proxy-auth-dialog.mjs
import { execFileSync } from "node:child_process";
import { mkdtempSync, writeFileSync } from "node:fs";
import { createRequire } from "node:module";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";

const require = createRequire(import.meta.url);
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const esbuild = require("esbuild");
const electron = require("electron");

const dir = mkdtempSync(path.join(os.tmpdir(), "taki-proxy-dlg-"));
const entry = path.join(dir, "main.ts");
writeFileSync(
  entry,
  `
import { app, BrowserWindow } from "electron";
import { makeProxyPrompt } from ${JSON.stringify(path.join(root, "apps/shell/src/main/proxyauth-dialog.ts"))};
const mode = process.env.MODE!;
const out = (o: unknown) => { process.stdout.write("RESULT " + JSON.stringify(o) + "\\n"); };
app.whenReady().then(async () => {
  const ctrl = new AbortController();
  const p = makeProxyPrompt(() => null)({ key: "http:proxy.vidu.example:3128", kind: "http", host: "proxy.vidu.example", port: 3128, realm: 'Vung "<b>gia</b>"\\u202e', retry: false, canRemember: true, signal: ctrl.signal });
  setTimeout(() => {
    const w = BrowserWindow.getAllWindows()[0];
    const wc = w.webContents;
    w.focus(); wc.focus();
    const type = (s: string) => { for (const ch of s) wc.sendInputEvent({ type: "char", keyCode: ch }); };
    const key = (k: string) => { wc.sendInputEvent({ type: "keyDown", keyCode: k }); wc.sendInputEvent({ type: "char", keyCode: k === "Return" ? "\\r" : k === "Space" ? " " : "" }); wc.sendInputEvent({ type: "keyUp", keyCode: k }); };
    const html = () => decodeURIComponent(wc.getURL());
    if (mode === "enter") { type("nguoidung"); key("Tab"); type("matkhau-hu-cau"); key("Return"); }
    else if (mode === "cancel") { type("nguoidung"); key("Tab"); type("x"); key("Tab"); key("Tab"); key("Space"); }
    else if (mode === "abort") { ctrl.abort(); }
    else if (mode === "long") {
      type("đ".repeat(130)); key("Tab"); type("x"); key("Return");
      setTimeout(() => {
        const h = html();
        out({ tooLongShown: h.includes("quá dài (tối đa 255 byte)"), windows: BrowserWindow.getAllWindows().length });
        w.close();
      }, 1200);
    } else if (mode === "realm") {
      const h = html();
      out({ realmLabel: h.includes("do proxy cung cấp (chưa xác minh)"), rawTag: h.includes("<b>gia</b>"), escaped: h.includes("&lt;b&gt;gia&lt;/b&gt;"), bidi: h.includes("\\u202e") });
      w.close();
    }
  }, 1500);
  setTimeout(() => { out({ timeout: true }); app.exit(2); }, 8000);
  const r = await p;
  out({ final: r, windowsAfter: BrowserWindow.getAllWindows().length });
  setTimeout(() => app.exit(0), 100);
});
`,
);
const bundle = path.join(dir, "main.cjs");
esbuild.buildSync({ entryPoints: [entry], bundle: true, platform: "node", format: "cjs", external: ["electron"], outfile: bundle, logLevel: "silent" });

let fail = 0;
const check = (name, ok, extra = "") => {
  console.log(`${ok ? "PASS" : "FAIL"}  ${name}${extra ? ` — ${extra}` : ""}`);
  if (!ok) fail++;
};
function run(mode) {
  let txt = "";
  try {
    txt = execFileSync(electron, ["--no-sandbox", bundle], { env: { ...process.env, MODE: mode, ELECTRON_ENABLE_LOGGING: "0" }, encoding: "utf8", timeout: 20000 });
  } catch (e) {
    txt = String(e.stdout ?? "");
  }
  return txt
    .split("\n")
    .filter((l) => l.startsWith("RESULT "))
    .map((l) => JSON.parse(l.slice(7)));
}

const enter = run("enter");
check("Enter trong ô mật khẩu = Đăng nhập (không phải Hủy)", JSON.stringify(enter.at(-1)?.final) === JSON.stringify({ user: "nguoidung", pass: "matkhau-hu-cau", remember: true }), JSON.stringify(enter.at(-1)));
const cancel = run("cancel");
check("Tab tới nút Hủy + Space → null", cancel.at(-1)?.final === null, JSON.stringify(cancel.at(-1)));
const abort = run("abort");
check("Yêu cầu bị hủy → hộp thoại đóng, trả null", abort.some((x) => x.final === null && x.windowsAfter === 0), JSON.stringify(abort));
const long = run("long");
check("Tên > 255 byte → báo quá dài, vẫn mở hộp thoại, không trả thông tin bị cắt", long.some((x) => x.tooLongShown && x.windows === 1) && long.some((x) => x.final === null), JSON.stringify(long));
const realm = run("realm");
const rr = realm.find((x) => "realmLabel" in x) ?? {};
check("Realm hiển thị là dữ liệu do proxy cung cấp, đã thoát HTML, bỏ ký tự đảo chiều", rr.realmLabel && !rr.rawTag && rr.escaped && !rr.bidi, JSON.stringify(rr));

console.log(fail ? `\n${fail} kiểm tra hộp thoại proxy KHÔNG đạt` : "\nE2E hộp thoại đăng nhập proxy đạt");
process.exit(fail ? 1 : 0);
