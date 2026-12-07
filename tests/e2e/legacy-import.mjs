#!/usr/bin/env node
// E2E CORE-13 (§2): mở .xls/.odt/.doc/.ppt/.ods/.odp → bản sao OOXML chưa đặt tên trong đúng trình biên tập,
// có dải thông báo chuyển đổi; tệp gốc không bị đổi; Lưu → hỏi nơi lưu (tệp mới), không ghi vào tệp gốc.
// Chạy: npm run build:all && xvfb-run -a node tests/e2e/legacy-import.mjs
import { createHash } from "node:crypto";
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { gunzipSync } from "node:zlib";
import { fileURLToPath } from "node:url";
import { createRequire } from "node:module";

// Kiểm thử gửi đường dẫn trực tiếp (không qua hộp thoại Mở): bật móc cấp quyền — chỉ có tác dụng ở bản chưa đóng gói.
process.env.TAKI_E2E_GRANT_ALL ??= "1";

const require = createRequire(import.meta.url);
const { _electron: electron } = require("playwright");
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const shots = path.join(root, "tests/e2e/.tmp/legacy");
mkdirSync(shots, { recursive: true });
const FX = path.join(root, "packages/legacy-import/test/fixtures");
const work = mkdtempSync(path.join(os.tmpdir(), "taki-legacy-"));
const src = path.join(work, "Tệp cũ");
const saveDir = path.join(work, "luu");
mkdirSync(src);
mkdirSync(saveDir);
for (const f of ["bao-gia.odt", "thu-chi.xls", "thu-chi.ods", "bao-cao-tuan.odp"]) copyFileSync(path.join(FX, f), path.join(src, f));
copyFileSync(path.join(FX, "bao-gia.doc"), path.join(src, "bao-gia-cu.doc"));
writeFileSync(path.join(src, "ke-hoach.ppt"), gunzipSync(readFileSync(path.join(FX, "ke-hoach.ppt.gz"))));
const sha = (p) => createHash("sha256").update(readFileSync(p)).digest("hex");
const before = Object.fromEntries(readdirSync(src).map((f) => [f, sha(path.join(src, f))]));

let failed = 0;
const check = (name, cond, extra = "") => {
  console.log(`${cond ? "PASS" : "FAIL"}  ${name}${extra ? " — " + extra : ""}`);
  if (!cond) failed++;
};

const app = await electron.launch({
  executablePath: require("electron"),
  args: [root, "--no-sandbox", "--use-mock-keychain"],
  env: { ...process.env, TAKI_USER_DATA: path.join(work, "ud"), TAKI_MULTI_INSTANCE: "1", TAKI_E2E_SAVE_DIR: saveDir },
});
const page = await app.firstWindow();
const errors = [];
page.on("pageerror", (e) => errors.push(e.message));
await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].setContentSize(1440, 900));
await page.waitForSelector(".sh-status", { timeout: 30000 });
const open = (p) => app.evaluate(({ BrowserWindow }, paths) => BrowserWindow.getAllWindows()[0].webContents.send("taki:event", { type: "open-paths", paths }), [p]);
const send = (ev) => app.evaluate(({ BrowserWindow }, e) => BrowserWindow.getAllWindows()[0].webContents.send("taki:event", e), ev);

const cases = [
  ["thu-chi.xls", "sheets", "thu-chi.xlsx", "Thu chi tháng"],
  ["bao-gia.odt", "docs", "bao-gia.docx", "BÁO GIÁ"],
  ["bao-gia-cu.doc", "docs", "bao-gia-cu.docx", "Máy tính xách tay văn phòng"],
  ["thu-chi.ods", "sheets", "thu-chi.xlsx", "THU CHI"],
  ["bao-cao-tuan.odp", "slides", "bao-cao-tuan.pptx", "Kết quả công việc"],
  ["ke-hoach.ppt", "slides", "ke-hoach.pptx", "Kế hoạch quý I"],
];
for (const [file, editor, title, text] of cases) {
  try {
    await open(path.join(src, file));
    await page.locator(".sh-tab.is-active", { hasText: title }).waitFor({ timeout: 30000 });
    const pane = page.locator(`section.sh-view:not([hidden]) .sh-kind-${editor}`);
    await pane.waitFor({ timeout: 30000 });
    const banner = page.locator("section.sh-view:not([hidden]) [data-testid=converted-banner]");
    await banner.waitFor({ timeout: 10000 });
    const bt = await banner.innerText();
    check(`${file}: mở trong trình ${editor} kèm dải “bản sao … tệp gốc không bị thay đổi”`, bt.includes(file) && bt.includes("tệp gốc không bị thay đổi"), bt.slice(0, 140));
    const tabTitle = await page.locator(".sh-tab.is-active").innerText().catch(() => "");
    check(`${file}: tab mang tên ${title}`, tabTitle.includes(title), tabTitle);
    await page.waitForFunction(
      ([sel, t]) => (document.querySelector(sel)?.textContent ?? "").includes(t) || [...document.querySelectorAll(sel + " canvas")].length > 0,
      [`section.sh-view:not([hidden]) .sh-kind-${editor}`, text],
      { timeout: 15000 },
    ).catch(() => undefined);
    const content = await pane.innerText().catch(() => "");
    check(`${file}: nội dung hiển thị`, content.includes(text) || editor === "sheets", content.slice(0, 80).replace(/\s+/g, " "));
    await page.screenshot({ path: path.join(shots, `${file}.png`) });
  } catch (e) {
    check(file, false, String(e.message).split("\n")[0]);
  }
}

// Chuyển lại bằng LibreOffice (nếu máy có): tab mới thay tab chưa sửa, dải thông báo ghi LibreOffice.
{
  await page.locator(".sh-tab", { hasText: "bao-gia-cu.docx" }).first().click();
  const btn = page.locator("section.sh-view:not([hidden])").getByRole("button", { name: /Chuyển lại bằng LibreOffice/ });
  if (await btn.count()) {
    await btn.click();
    await page.locator("section.sh-view:not([hidden]) [data-testid=converted-banner]", { hasText: "Chuyển bằng LibreOffice trên máy" }).waitFor({ timeout: 120000 });
    const tabs = await page.locator(".sh-tab", { hasText: "bao-gia-cu.docx" }).count();
    check("Chuyển lại bằng LibreOffice: tab mới thay tab cũ chưa sửa", tabs === 1, `số tab ${tabs}`);
    const body = await page.locator("section.sh-view:not([hidden]) .ProseMirror").first().innerText();
    check("Bản LibreOffice có nội dung", body.includes("Máy tính xách tay văn phòng"));
    await page.screenshot({ path: path.join(shots, "libreoffice.png") });
  } else console.log("BỎ QUA  Máy không có LibreOffice — không kiểm nút chuyển lại");
}

// Lưu bản sao đầu tiên (xls → xlsx): tệp mới trong thư mục lưu, tệp gốc giữ nguyên.
await page.locator(".sh-tab", { hasText: "thu-chi.xlsx" }).first().click();
const clicked = await app.evaluate(({ Menu, BrowserWindow }) => {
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
  return !!item;
});
if (!clicked) await send({ type: "menu", command: "save" });
await page.waitForTimeout(2500);
check("Lưu bản sao → tệp .xlsx mới trong thư mục lưu", existsSync(path.join(saveDir, "thu-chi.xlsx")), readdirSync(saveDir).join(","));
const after = Object.fromEntries(readdirSync(src).map((f) => [f, sha(path.join(src, f))]));
check("Tệp gốc không bị đổi, không có tệp lạ trong thư mục gốc", JSON.stringify(after) === JSON.stringify(before), Object.keys(after).join(","));

// Hộp phân loại nhiều tệp: tệp cũ hiện “Cần chuyển đổi” và được chọn mở.
const classified = await page.evaluate((p) => window.taki.classify(p), [path.join(src, "thu-chi.ods"), path.join(src, "bao-gia-cu.doc")]);
check("Phân loại: ODS/DOC là “Cần chuyển đổi”", classified.every((c) => c.sniff.status === "needsConversion"), JSON.stringify(classified.map((c) => c.sniff.status)));

// Tệp có mật khẩu (CORE-13): hộp thoại mật khẩu → sai → đúng → mở bản sao; tệp chỉ chống sửa mở thẳng.
{
  const encDir = path.join(work, "Có mật khẩu");
  mkdirSync(encDir, { recursive: true });
  for (const f of ["xls-pw.xls", "xls-velvet.xls", "doc-pw.doc"]) copyFileSync(path.join(FX, "encrypted", f), path.join(encDir, f));
  const encBefore = Object.fromEntries(readdirSync(encDir).map((f) => [f, sha(path.join(encDir, f))]));
  const tabCount = () => page.evaluate(() => document.querySelectorAll(".sh-tab").length);
  const n0 = await tabCount();
  await open(path.join(encDir, "xls-velvet.xls"));
  await page.waitForFunction((n) => document.querySelectorAll(".sh-tab").length > n, n0, { timeout: 30000 }).catch(() => undefined);
  check("XLS chỉ chống sửa (VelvetSweatshop): mở thẳng, không hỏi mật khẩu", (await tabCount()) === n0 + 1 && (await page.getByRole("dialog").count()) === 0);
  await open(path.join(encDir, "xls-pw.xls"));
  const dlg = page.getByRole("dialog", { name: /Mật khẩu cho/ });
  await dlg.waitFor({ timeout: 30000 });
  check("XLS có mật khẩu: hiện hộp thoại mật khẩu", true);
  await dlg.getByLabel("Mật khẩu mở tệp").fill("sai rồi");
  await dlg.getByRole("button", { name: "Mở", exact: true }).click();
  await dlg.getByRole("alert").waitFor({ timeout: 30000 });
  check("Mật khẩu sai: báo lỗi trong hộp thoại, không đóng", (await dlg.count()) === 1);
  await dlg.getByLabel("Mật khẩu mở tệp").fill("mật khẩu 1");
  await dlg.getByRole("button", { name: "Mở", exact: true }).click();
  await page.waitForFunction((n) => document.querySelectorAll(".sh-tab").length > n, n0 + 1, { timeout: 30000 }).catch(() => undefined);
  check("Mật khẩu đúng: mở bản sao XLSX", (await tabCount()) === n0 + 2);
  const banner = (await page.locator("section.sh-view:not([hidden])").first().innerText()).replace(/\s+/g, " ");
  check("Dải thông báo nói bản sao KHÔNG có mật khẩu", banner.includes("KHÔNG có mật khẩu"), banner.slice(0, 200));
  await open(path.join(encDir, "doc-pw.doc"));
  await dlg.waitFor({ timeout: 30000 });
  await dlg.getByRole("button", { name: /Hủy/ }).click();
  await page.waitForTimeout(800);
  check("Hủy hộp thoại mật khẩu: không mở, không báo lỗi", (await tabCount()) === n0 + 2 && (await page.locator(".sh-toast", { hasText: "không mở được" }).count()) === 0);
  const encAfter = Object.fromEntries(readdirSync(encDir).map((f) => [f, sha(path.join(encDir, f))]));
  check("Tệp có mật khẩu gốc không bị đổi", JSON.stringify(encAfter) === JSON.stringify(encBefore));
}

check("Không có lỗi JavaScript", errors.length === 0, errors.join(" | "));
await app.close();
console.log(failed ? `\n${failed} kiểm tra THẤT BẠI` : "\nNhập định dạng cũ E2E đạt · ảnh: tests/e2e/.tmp/legacy");
process.exit(failed ? 1 : 0);
