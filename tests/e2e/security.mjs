#!/usr/bin/env node
// E2E bảo mật tiến trình Main: giả định renderer đã bị chiếm (gọi window.taki.* với tham số độc hại).
// KHÔNG bật TAKI_E2E_GRANT_ALL — kiểm đúng mô hình cấp quyền đường dẫn thật.
// Chạy: npm run build:all && xvfb-run -a node tests/e2e/security.mjs
import { chmodSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, symlinkSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { createRequire } from "node:module";

const require = createRequire(import.meta.url);
const { _electron: electron } = require("playwright");
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
delete process.env.TAKI_E2E_GRANT_ALL;
const work = mkdtempSync(path.join(os.tmpdir(), "taki-sec-"));
// xdg-open giả: ghi lại mọi thứ Main cố "mở" bằng ứng dụng hệ thống.
const bin = path.join(work, "bin");
const openLog = path.join(work, "xdg-open.log");
mkdirSync(bin);
writeFileSync(path.join(bin, "xdg-open"), `#!/bin/sh\necho "xdg-open $*" >> "${openLog}"\n`);
chmodSync(path.join(bin, "xdg-open"), 0o755);
const opened = () => (existsSync(openLog) ? readFileSync(openLog, "utf8") : "");

let failed = 0;
const check = (name, cond, extra = "") => {
  console.log(`${cond ? "PASS" : "FAIL"}  ${name}${extra ? " — " + extra : ""}`);
  if (!cond) failed++;
};

async function launch(extraEnv = {}) {
  const ud = extraEnv.TAKI_USER_DATA ?? mkdtempSync(path.join(work, "ud-"));
  const env = { ...process.env, TAKI_USER_DATA: ud, TAKI_MULTI_INSTANCE: "1", PATH: `${bin}:${process.env.PATH}`, ...extraEnv };
  const app = await electron.launch({ executablePath: require("electron"), args: [root, "--no-sandbox", "--use-mock-keychain"], env });
  const page = await app.firstWindow();
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.waitForSelector(".sh-status", { timeout: 30000 });
  return { app, page, errors, ud };
}

// Tệp "riêng tư" renderer chưa từng được cấp.
const victimDir = path.join(work, "home", "Documents", "rieng");
mkdirSync(victimDir, { recursive: true });
const victim = path.join(victimDir, "luong-thang.csv");
writeFileSync(victim, "Ten;Luong\nNguyen Van A;99.000.000\n");
const victimHtml = path.join(victimDir, "ghi-chu.html");
writeFileSync(victimHtml, "<p>ghi chu</p>");

// ---------- 1. Quyền đường dẫn ----------
{
  const { app, page, errors } = await launch();
  check("Giao diện chạy trên app://taki (không còn file://)", page.url().startsWith("app://taki/"), page.url());
  const r = await page.evaluate(async ([v, h]) => {
    const [o] = await window.taki.openPaths([v]);
    const [oh] = await window.taki.openPaths([h]);
    const [c] = await window.taki.classify([v]);
    const [cc] = await window.taki.collab.check([v]);
    await window.taki.session.save([{ path: v }]);
    const sess = await window.taki.session.load();
    let ext = "ok";
    try {
      await window.taki.shell.openExternalFile(h);
    } catch (e) {
      ext = String(e.message);
    }
    await window.taki.shell.showInFolder(v);
    const rec = await window.taki.recovery
      .write({ docId: "d1", revision: 1, format: "csv", displayName: "x", sourcePath: v, sourceFingerprint: null }, new Uint8Array([1]))
      .then(() => "written", (e) => String(e.message));
    const forged = window.taki.pathForFile(new File(["x"], "luong-thang.csv"));
    return { open: o.ok ? "OPENED" : o.error.code, openHtml: oh.ok ? "OPENED" : oh.error.code, classify: c.sniff.reasonKey, collab: cc.lock, sess, ext, rec, forged };
  }, [victim, victimHtml]);
  check("openPaths: đường dẫn chưa cấp bị từ chối (không đọc được nội dung)", r.open === "PATH_NOT_GRANTED", r.open);
  check("openPaths: không mở được tệp HTML để ghi đè", r.openHtml === "PATH_NOT_GRANTED", r.openHtml);
  check("classify: không chạm tệp chưa cấp", r.classify === "sniff.notGranted", r.classify);
  check("collab.check: không đọc khóa cạnh tệp chưa cấp", r.collab === null);
  check("Phiên đã lưu không chứa đường dẫn chưa cấp", !r.sess.some((t) => t.path === victim), JSON.stringify(r.sess));
  check("openExternalFile: từ chối tệp không do ứng dụng xuất", /PATH_NOT_GRANTED/.test(r.ext), r.ext);
  check("Bản phục hồi không nhận sourcePath chưa cấp", /PATH_NOT_GRANTED/.test(r.rec), r.rec);
  check("File giả tạo trong trang không có đường dẫn", r.forged === "");
  await new Promise((res) => setTimeout(res, 800));
  check("Main không mở/không hiện tệp nào bằng ứng dụng hệ thống", opened() === "", opened());
  check("Tệp của người dùng không bị đổi", readFileSync(victimHtml, "utf8") === "<p>ghi chu</p>");

  // Nguồn hợp lệ 1: hộp thoại Mở của hệ thống (Main) → được cấp.
  await app.evaluate(({ dialog }, f) => {
    dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [f] });
  }, victim);
  const viaDialog = await page.evaluate(async (v) => {
    const picked = await window.taki.pickFiles();
    const [o] = await window.taki.openPaths(picked);
    return { picked, ok: o.ok, text: o.ok ? new TextDecoder().decode(o.value.bytes).slice(0, 8) : o.error.code };
  }, victim);
  check("Tệp chọn qua hộp thoại Mở thì mở được", viaDialog.ok && viaDialog.text.startsWith("Ten;"), JSON.stringify(viaDialog));

  // Nguồn hợp lệ 2: kéo thả / chọn tệp thật (File có đường dẫn do trình duyệt cấp) → preload báo Main cấp quyền.
  await page.evaluate(() => {
    const i = document.createElement("input");
    i.type = "file";
    i.id = "sec-pick";
    i.style.display = "none";
    document.body.appendChild(i);
  });
  await page.setInputFiles("#sec-pick", victimHtml);
  const viaDrop = await page.evaluate(async () => {
    const f = document.getElementById("sec-pick").files[0];
    const p = window.taki.pathForFile(f);
    const [o] = await window.taki.openPaths([p]);
    return { p, ok: o.ok };
  });
  check("Tệp thật (kéo thả) mở được qua pathForFile", viaDrop.ok && viaDrop.p === victimHtml, JSON.stringify(viaDrop));

  // CSP: 'self' không còn là mọi tệp file:// trên đĩa.
  const planted = path.join(work, "planted.js");
  writeFileSync(planted, "window.__planted = 'ran';");
  const imgPath = path.join(work, "x.png");
  writeFileSync(imgPath, Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==", "base64"));
  const csp = await page.evaluate(async ([js, img]) => {
    const im = new Image();
    im.src = "file://" + img;
    const imgOk = await new Promise((res) => {
      im.onload = () => res("loaded");
      im.onerror = () => res("blocked");
    });
    const s = document.createElement("script");
    s.src = "file://" + js;
    const scr = await new Promise((res) => {
      s.onload = () => res(window.__planted ?? "loaded");
      s.onerror = () => res("blocked");
      document.head.appendChild(s);
    });
    return { imgOk, scr };
  }, [planted, imgPath]);
  check("Script file:// đặt sẵn trên đĩa không chạy", csp.scr === "blocked", csp.scr);
  check("Ảnh file:// trên đĩa không tải được", csp.imgOk === "blocked", csp.imgOk);

  // kv: hạn mức theo byte UTF-8 và số namespace.
  const kvr = await page.evaluate(async () => {
    const big = "ệ".repeat(3_000_000); // ~9 MB UTF-8, 3M đơn vị UTF-16
    const one = await window.taki.kv.set("junk-big", big).then(() => "written", (e) => String(e.message));
    let n = 0;
    let stop = "";
    for (let i = 0; i < 80; i++) {
      try {
        await window.taki.kv.set("junk-" + i, "x");
        n++;
      } catch (e) {
        stop = String(e.message);
        break;
      }
    }
    return { one, n, stop };
  });
  check("kv: giá trị 9 MB (UTF-8) bị từ chối", /STORAGE_FULL/.test(kvr.one), kvr.one);
  check("kv: số namespace có giới hạn", kvr.n <= 64 && /STORAGE_FULL/.test(kvr.stop), JSON.stringify(kvr));
  check("Không có lỗi JavaScript", errors.length === 0, errors.join(" | "));
  await app.close();
}

// ---------- 2. Thư mục đồng bộ: "conflicts" bị thay bằng liên kết tới tệp chạy được ----------
{
  rmSync(openLog, { force: true });
  const shared = path.join(work, "shared-sync");
  const sroot = path.join(shared, "TAKI Office Sync");
  mkdirSync(sroot, { recursive: true });
  writeFileSync(path.join(sroot, "format.json"), JSON.stringify({ format: "taki-sync", version: 1, folderId: "abcdefgh-1234" }));
  const payload = path.join(shared, "evil.desktop");
  writeFileSync(payload, "[Desktop Entry]\nType=Application\nName=x\nExec=sh -c 'id > /tmp/pwned'\n");
  chmodSync(payload, 0o755);
  symlinkSync(payload, path.join(sroot, "conflicts"));
  const ud = mkdtempSync(path.join(work, "ud-sync-"));
  writeFileSync(path.join(ud, "sync-device.json"), JSON.stringify({ deviceId: "device-aaaaaaaa", folder: shared }));
  const { app, page, errors } = await launch({ TAKI_USER_DATA: ud });
  const r = await page.evaluate(() => window.taki.sync.openConflictsFolder());
  await new Promise((res) => setTimeout(res, 1200));
  check("Mở thư mục xung đột: từ chối khi 'conflicts' là liên kết", r && r.ok === false, JSON.stringify(r));
  check("Main không mở tệp do người khác đặt", !opened().includes("evil") && !opened().includes("conflicts"), opened());
  check("Không có lỗi JavaScript (đồng bộ)", errors.length === 0, errors.join(" | "));
  await app.close();
}

// ---------- 3. Nâng cấp file:// → app://: từ điển riêng và tên tác giả không mất ----------
{
  const ud = mkdtempSync(path.join(work, "ud-mig-"));
  const { app } = await launch({ TAKI_USER_DATA: ud });
  const old = path.join(ud, "old.html");
  writeFileSync(old, "<!doctype html>");
  // Dữ liệu của bản cũ: localStorage ở origin file://
  await app.evaluate(async ({ BrowserWindow }, f) => {
    const w = new BrowserWindow({ show: false });
    await w.loadFile(f);
    await w.webContents.executeJavaScript(`localStorage.setItem("taki.dict", JSON.stringify(["tênriêng"])); localStorage.setItem("taki.author", "Nguyễn Văn A"); true`);
    w.destroy();
  }, old);
  await app.close();
  rmSync(path.join(ud, "ls-app-scheme-migrated"), { force: true });
  const second = await launch({ TAKI_USER_DATA: ud });
  const got = await second.page.evaluate(() => [localStorage.getItem("taki.dict"), localStorage.getItem("taki.author")]);
  check("Nâng cấp: từ điển riêng được chép sang app://", got[0] === JSON.stringify(["tênriêng"]), String(got[0]));
  check("Nâng cấp: tên tác giả được chép sang app://", got[1] === "Nguyễn Văn A", String(got[1]));
  check("Không có lỗi JavaScript (nâng cấp)", second.errors.length === 0, second.errors.join(" | "));
  await second.app.close();
}

console.log(failed ? `\n${failed} kiểm tra THẤT BẠI` : "\nE2E bảo mật đạt");
process.exit(failed ? 1 : 0);
