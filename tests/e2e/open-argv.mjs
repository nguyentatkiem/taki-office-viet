#!/usr/bin/env node
// E2E CORE-01: mở tệp từ dòng lệnh / "Open With" lúc khởi động và từ phiên bản thứ hai.
// Hồi quy: trước đây hàng đợi mở tệp được đẩy khi trang vừa nạp, trước khi React đăng ký nhận sự kiện → tệp bị bỏ mất.
// Chạy: npm run build:all && xvfb-run -a node tests/e2e/open-argv.mjs
import { copyFileSync, mkdtempSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { createRequire } from "node:module";

const require = createRequire(import.meta.url);
const { _electron: electron } = require("playwright");
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const work = mkdtempSync(path.join(os.tmpdir(), "taki-argv-"));
let failed = 0;
const check = (name, cond, extra = "") => {
  console.log(`${cond ? "PASS" : "FAIL"}  ${name}${extra ? " — " + extra : ""}`);
  if (!cond) failed++;
};

const docx = path.join(work, "Báo giá.docx");
const xlsx = path.join(work, "Thu chi.xlsx");
copyFileSync(path.join(root, "taki/templates/bao-gia.docx"), docx);
copyFileSync(path.join(root, "taki/templates/thu-chi.xlsx"), xlsx);

// Không bật TAKI_E2E_GRANT_ALL: đường dẫn trên dòng lệnh phải tự được cấp quyền.
const app = await electron.launch({
  executablePath: require("electron"),
  args: [root, "--no-sandbox", "--use-mock-keychain", docx, xlsx],
  env: { ...process.env, TAKI_USER_DATA: path.join(work, "ud"), TAKI_MULTI_INSTANCE: "1", TAKI_E2E_GRANT_ALL: "" },
});
const page = await app.firstWindow();
// Lần đầu chạy, cửa sổ nạp trang tạm để chép localStorage rồi mới vào giao diện thật.
await page.waitForURL(/index\.html/, { timeout: 30000 });
await page.waitForSelector(".sh-status", { timeout: 30000 });
const errors = [];
page.on("pageerror", (e) => errors.push(e.message));
const tabs = () => page.evaluate(() => [...document.querySelectorAll(".sh-tab")].map((t) => t.textContent?.trim() ?? "")).catch(() => []);
const waitTabs = async (n, tries = 60) => {
  for (let i = 0; i < tries; i++) {
    if ((await tabs()).length >= n) return true;
    await page.waitForTimeout(250);
  }
  return false;
};
// Nhiều tệp: ứng dụng hiện hộp thoại "Mở nhiều tệp" để xác nhận (thiết kế có sẵn).
const dlg = page.getByRole("dialog", { name: "Mở nhiều tệp" });
await dlg.waitFor({ timeout: 20000 });
check("Hộp thoại Mở nhiều tệp liệt kê 2 tệp đã cấp quyền", (await dlg.getByRole("button", { name: "Mở 2 tệp" }).count()) === 1);
await dlg.getByRole("button", { name: "Mở 2 tệp" }).click();
check("Mở hai tệp từ dòng lệnh lúc khởi động", await waitTabs(3), JSON.stringify(await tabs()));
const names = (await tabs()).join("|");
check("Có tab Báo giá.docx và Thu chi.xlsx", names.includes("Báo giá.docx") && names.includes("Thu chi.xlsx"), names);

// Phiên bản thứ hai (Open With khi ứng dụng đang chạy): giả lập sự kiện second-instance.
const md = path.join(work, "Ghi chú.md");
(await import("node:fs")).writeFileSync(md, "# Ghi chú\n");
await app.evaluate(({ app: a }, p) => a.emit("second-instance", {}, [process.execPath, p], process.cwd()), md);
check("Mở tệp từ phiên bản thứ hai khi đang chạy", await waitTabs(4), JSON.stringify(await tabs()));
// Ảnh từ "Open With" cũng được nhận (chuyển thành PDF).
copyFileSync(path.join(root, "packages/pdf-ops/test/fixtures/ocr-vi.png"), path.join(work, "Ảnh scan.png"));
await app.evaluate(({ app: a }, p) => a.emit("second-instance", {}, [process.execPath, p], process.cwd()), path.join(work, "Ảnh scan.png"));
{ const ok = await waitTabs(5, 240); check("Mở ảnh từ Open With thành PDF", ok, JSON.stringify(await tabs()) + " " + (await page.evaluate(() => document.querySelector(".sh-toasts")?.textContent ?? "").catch(() => ""))); }
check("Không có lỗi JavaScript", errors.length === 0, errors.join(" | "));
await app.close();

console.log(failed ? `\n${failed} kiểm tra THẤT BẠI` : "\nE2E mở tệp từ dòng lệnh đạt");
process.exit(failed ? 1 : 0);
