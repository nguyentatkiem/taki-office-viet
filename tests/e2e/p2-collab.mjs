#!/usr/bin/env node
// E2E COLLAB-01 (docs/P2_DAC_TA.md §4): hai phiên bản ứng dụng (TAKI_USER_DATA khác nhau = hai máy) cùng mở một tệp
// trên "thư mục dùng chung". Chạy sau build:all: xvfb-run -a node tests/e2e/p2-collab.mjs
import { existsSync, mkdirSync, mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { createRequire } from "node:module";

// Kiểm thử gửi đường dẫn trực tiếp (không qua hộp thoại Mở): bật móc cấp quyền — chỉ có tác dụng ở bản chưa đóng gói.
process.env.TAKI_E2E_GRANT_ALL ??= "1";

const require = createRequire(import.meta.url);
const { _electron: electron } = require("playwright");
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const shots = path.join(root, "tests/e2e/.tmp/p2-collab");
mkdirSync(shots, { recursive: true });
const work = mkdtempSync(path.join(os.tmpdir(), "taki-collab-"));
const shared = path.join(work, "Thư mục chung");
const outB = path.join(work, "out-b");
mkdirSync(shared);
mkdirSync(outB);
const doc = path.join(shared, "Kế hoạch tuần.md");
writeFileSync(doc, "# Kế hoạch tuần\n\nDòng gốc.\n");
const lockFile = path.join(shared, ".~taki-lock.Kế hoạch tuần.md.json");

let failed = 0;
const check = (name, cond, extra = "") => {
  console.log(`${cond ? "PASS" : "FAIL"}  ${name}${extra ? " — " + extra : ""}`);
  if (!cond) failed++;
};

async function launch(tag, extraEnv = {}) {
  const ud = path.join(work, `ud-${tag}`);
  mkdirSync(ud, { recursive: true });
  writeFileSync(path.join(ud, "settings.json"), JSON.stringify({ schemaVersion: 1, displayName: tag === "a" ? "Nguyễn Văn A" : "Trần Thị B" }));
  const app = await electron.launch({ executablePath: require("electron"), args: [root, "--no-sandbox", "--use-mock-keychain"], env: { ...process.env, TAKI_USER_DATA: ud, TAKI_MULTI_INSTANCE: "1", ...extraEnv } });
  const page = await app.firstWindow();
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.waitForSelector(".sh-status", { timeout: 30000 });
  const open = (p) => app.evaluate(({ BrowserWindow }, paths) => BrowserWindow.getAllWindows()[0].webContents.send("taki:event", { type: "open-paths", paths }), [p]);
  return { app, page, errors, open };
}

// Máy A mở để sửa → có tệp khóa
const A = await launch("a");
await A.open(doc);
await A.page.waitForSelector(".sh-status-path", { timeout: 20000 });
await A.page.waitForTimeout(800);
check("A mở tệp: ghi khóa cạnh tài liệu", existsSync(lockFile));
const lj = existsSync(lockFile) ? JSON.parse(readFileSync(lockFile, "utf8")) : {};
check("Khóa mang tên hiển thị của A", lj.user === "Nguyễn Văn A", JSON.stringify(lj));

// Máy B mở cùng tệp → hộp thoại
const B = await launch("b", { TAKI_E2E_SAVE_DIR: outB });
await B.open(doc);
const dlg = B.page.getByRole("dialog");
await dlg.waitFor({ timeout: 20000 });
const text = await dlg.innerText();
check("B thấy hộp thoại 'đang được sửa' kèm tên A", /Đang được Nguyễn Văn A sửa/.test(text), text.slice(0, 120));
check("Có Mở chỉ đọc / Mở bản sao / Vẫn sửa", ["Mở chỉ đọc", "Mở bản sao", "Vẫn sửa"].every((s) => text.includes(s)));
await B.page.screenshot({ path: path.join(shots, "b-dialog.png") });
await dlg.getByRole("button", { name: "Mở chỉ đọc" }).click();
await B.page.waitForSelector(".sh-chip.is-ro", { timeout: 20000 });
check("B mở chỉ đọc: thanh trạng thái báo Chỉ đọc", (await B.page.locator(".sh-chip.is-ro").count()) > 0);
check("B thấy 'Nguyễn Văn A đang sửa'", (await B.page.getByTestId("collab-presence").innerText().catch(() => "")).includes("Nguyễn Văn A đang sửa"));
check("Khóa của A vẫn nguyên (B không chiếm)", JSON.parse(readFileSync(lockFile, "utf8")).user === "Nguyễn Văn A");

// B sửa rồi Ctrl+S → Lưu thành (thư mục E2E), tệp gốc không đổi
await B.page.locator(".cm-content").first().click().catch(() => undefined);
await B.page.keyboard.type("Ghi chú của B. ");
// Ctrl+S trong ứng dụng thật đi qua phím tắt của menu hệ thống; phím giả lập của Playwright không tới được menu,
// nên bấm đúng mục menu "Lưu" (CmdOrCtrl+S) — cùng đường lệnh với phím tắt.
const clicked = await B.app.evaluate(({ Menu, BrowserWindow }) => {
  const find = (items) => {
    for (const it of items) {
      if (it.accelerator === "CmdOrCtrl+S") return it;
      const sub = it.submenu && find(it.submenu.items);
      if (sub) return sub;
    }
    return null;
  };
  const item = find(Menu.getApplicationMenu()?.items ?? []);
  const w = BrowserWindow.getAllWindows()[0];
  if (item) item.click(undefined, w, w.webContents);
  else w.webContents.send("taki:event", { type: "menu", command: "save" });
  return !!item;
});
check("Menu có mục Lưu (CmdOrCtrl+S)", clicked);
await B.page.waitForTimeout(1500);
const saved = path.join(outB, "Kế hoạch tuần.md");
check("Ctrl+S trên bản chỉ đọc → Lưu thành tệp khác", existsSync(saved));
check("Tệp gốc trên thư mục chung không bị B ghi đè", readFileSync(doc, "utf8") === "# Kế hoạch tuần\n\nDòng gốc.\n");
await B.page.screenshot({ path: path.join(shots, "b-readonly.png") });

// A đóng ứng dụng → khóa được xóa
await A.app.close();
check("A thoát: tệp khóa được xóa", !existsSync(lockFile));
check("Không có lỗi JavaScript (A)", A.errors.length === 0, A.errors.join(" | "));
check("Không có lỗi JavaScript (B)", B.errors.length === 0, B.errors.join(" | "));
await B.app.close();

console.log(failed ? `\n${failed} kiểm tra thất bại` : "\nCOLLAB E2E đạt");
process.exit(failed ? 1 : 0);
