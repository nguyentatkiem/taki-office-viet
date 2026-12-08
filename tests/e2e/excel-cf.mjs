#!/usr/bin/env node
// E2E XLS-07 · Định dạng có điều kiện dạng hình (thanh dữ liệu, bộ biểu tượng) trên ứng dụng thật:
// mở tệp hư cấu có sẵn thanh dữ liệu x14 (số âm, trục) → lưới hiển thị thanh/biểu tượng → thêm bộ biểu tượng,
// sửa thanh dữ liệu trong hộp thoại → lưu → đọc lại bằng ExcelJS/XML và LibreOffice (ODS có calcext:data-bar / icon-set).
// Chạy: npm run build:all && xvfb-run -a node tests/e2e/excel-cf.mjs
import { execFileSync } from "node:child_process";
import { mkdirSync, mkdtempSync, readFileSync, readdirSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { createRequire } from "node:module";

process.env.TAKI_E2E_GRANT_ALL ??= "1";

const require = createRequire(import.meta.url);
const { _electron: electron } = require("playwright");
const ExcelJS = require("exceljs");
const JSZip = require("jszip");
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const shots = path.join(root, "tests/e2e/.tmp/excel-cf");
mkdirSync(shots, { recursive: true });
const work = mkdtempSync(path.join(os.tmpdir(), "taki-cf-"));
let failed = 0;
const check = (name, cond, extra = "") => {
  console.log(`${cond ? "PASS" : "FAIL"}  ${name}${extra ? " — " + extra : ""}`);
  if (!cond) failed++;
};
const hasSoffice = (() => {
  try {
    execFileSync("soffice", ["--version"], { stdio: "ignore" });
    return true;
  } catch {
    return false;
  }
})();

// Tệp hư cấu: cột B lợi nhuận (có số âm) với thanh dữ liệu x14 (màu số âm, trục tự động); cột C điểm.
const file = path.join(work, "Lợi nhuận chi nhánh.xlsx");
{
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("Lợi nhuận");
  ws.addRow(["Chi nhánh", "Lợi nhuận", "Điểm"]);
  const rows = [["Hà Nội", 120], ["Đà Nẵng", -40], ["Huế", 60], ["Cần Thơ", -15], ["Hải Phòng", 90], ["Vinh", 10]];
  rows.forEach(([n, v], i) => ws.addRow([n, v, (i + 1) * 15]));
  ws.addConditionalFormatting({
    ref: "B2:B7",
    rules: [{ type: "dataBar", priority: 1, gradient: false, border: true, negativeBarColorSameAsPositive: false, axisPosition: "auto", cfvo: [{ type: "min" }, { type: "max" }], color: { argb: "FF638EC6" } }],
  });
  await wb.xlsx.writeFile(file);
}

const env = { ...process.env, TAKI_USER_DATA: path.join(work, "ud"), TAKI_MULTI_INSTANCE: "1", TAKI_E2E_SAVE_DIR: path.join(work, "out") };
const app = await electron.launch({ executablePath: require("electron"), args: [root, "--no-sandbox", "--use-mock-keychain"], env });
const page = await app.firstWindow();
const errors = [];
page.on("pageerror", (e) => errors.push(e.message));
await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].setContentSize(1440, 900));
await page.waitForSelector(".sh-status", { timeout: 30000 });
const send = (ev) => app.evaluate(({ BrowserWindow }, e) => BrowserWindow.getAllWindows()[0].webContents.send("taki:event", e), ev);
const view = () => page.locator("section.sh-view:not([hidden])");
const dirty = async () => (await page.locator(".sh-tab.is-active .sh-dirty").count()) === 1;
const gotoCell = async (ref) => {
  const nb = view().getByLabel("Hộp tên — gõ địa chỉ ô để nhảy tới");
  await nb.click();
  await nb.fill(ref);
  await nb.press("Enter");
  await page.waitForTimeout(150);
};
const step = async (name, fn) => {
  try {
    await fn();
  } catch (e) {
    check(name, false, String(e.message).split("\n")[0]);
    await page.screenshot({ path: path.join(shots, `loi-${name.replace(/\W+/g, "_")}.png`) }).catch(() => undefined);
  }
};

await send({ type: "open-paths", paths: [file] });
await view().locator(".xs-scroller").waitFor({ timeout: 20000 });

await step("Mở tệp: lưới vẽ thanh dữ liệu (âm/dương, trục)", async () => {
  await view().locator(".xs-databar").first().waitFor({ timeout: 5000 });
  check("Có 6 thanh dữ liệu", (await view().locator(".xs-databar").count()) === 6);
  check("Có trục cho số âm", (await view().locator(".xs-databar-axis").count()) > 0);
  check("Mở tệp không đánh dấu thay đổi", !(await dirty()));
  await page.screenshot({ path: path.join(shots, "thanh-du-lieu.png") });
});

await step("Thêm bộ biểu tượng cho cột Điểm; sửa thanh dữ liệu (tô đặc → chuyển màu)", async () => {
  await gotoCell("C2");
  await page.keyboard.press("Shift+ArrowDown");
  for (let i = 0; i < 4; i++) await page.keyboard.press("Shift+ArrowDown");
  await view().locator(".xs-tab", { hasText: "Trang đầu" }).click();
  await view().getByRole("button", { name: "Định dạng có điều kiện" }).first().click();
  const dlg = page.getByRole("dialog");
  await dlg.waitFor();
  await dlg.getByLabel("Quy tắc", { exact: true }).selectOption("iconSet");
  await dlg.getByLabel("Bộ biểu tượng", { exact: true }).selectOption("3Arrows");
  check("Xem trước 3 biểu tượng", (await dlg.locator('[aria-label="Xem trước bộ biểu tượng"] svg').count()) === 3);
  await dlg.getByRole("button", { name: "Thêm quy tắc" }).click();
  // Sửa quy tắc thanh dữ liệu có sẵn.
  await dlg.getByRole("button", { name: "Sửa", exact: true }).first().click();
  check("Sửa: hộp thoại nạp quy tắc thanh dữ liệu", (await dlg.getByLabel("Quy tắc", { exact: true }).inputValue()) === "dataBar");
  await dlg.getByLabel("Kiểu tô", { exact: true }).selectOption("g");
  await dlg.getByLabel("Trục", { exact: true }).selectOption("middle");
  await dlg.getByRole("button", { name: "Cập nhật quy tắc" }).click();
  await page.screenshot({ path: path.join(shots, "hop-thoai.png") });
  await dlg.getByRole("button", { name: "Áp dụng" }).click();
  await page.waitForTimeout(300);
  check("Lưới hiện biểu tượng cho 6 ô", (await view().locator(".xs-cficon svg").count()) === 6);
  check("Có thay đổi", await dirty());
  await page.screenshot({ path: path.join(shots, "bieu-tuong.png") });
});

await step("Lưu → đọc lại bằng ExcelJS/XML và LibreOffice", async () => {
  await send({ type: "menu", command: "save" });
  await page.waitForTimeout(500);
  const goOn = page.locator(".tk-modal button", { hasText: "Vẫn lưu" });
  if (await goOn.count()) await goOn.click();
  await page.waitForTimeout(1500);
  check("Lưu xong", !(await dirty()));
  const xml = await (await JSZip.loadAsync(readFileSync(file))).file("xl/worksheets/sheet1.xml").async("string");
  check("Có quy tắc iconSet 3Arrows cho C2:C7", /<conditionalFormatting sqref="C2:C7">[\s\S]*?<iconSet iconSet="3Arrows"/.test(xml));
  check("Thanh dữ liệu x14: chuyển màu, trục giữa, màu số âm", /<x14:dataBar[^>]*axisPosition="middle"/.test(xml) && !/<x14:dataBar[^>]*gradient="0"/.test(xml) && /<x14:negativeFillColor/.test(xml));
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(file);
  const cfs = wb.getWorksheet("Lợi nhuận").conditionalFormattings;
  check("ExcelJS đọc 2 vùng định dạng có điều kiện", cfs.length === 2, cfs.map((c) => c.ref).join(","));
  if (hasSoffice) {
    const out = mkdtempSync(path.join(os.tmpdir(), "taki-cf-lo-"));
    execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${out}/p`, "--convert-to", "ods", "--outdir", out, file], { stdio: "ignore", timeout: 120000 });
    const ods = readdirSync(out).find((n) => n.endsWith(".ods"));
    const content = ods ? await (await JSZip.loadAsync(readFileSync(path.join(out, ods)))).file("content.xml").async("string") : "";
    check("LibreOffice: thanh dữ liệu (calcext:data-bar, trục giữa)", /calcext:data-bar[^>]*calcext:axis-position="middle"/.test(content), (content.match(/<calcext:data-bar[^>]*>/) ?? [""])[0]);
    check("LibreOffice: bộ biểu tượng 3Arrows", /calcext:icon-set-type="3Arrows"/.test(content));
  }
});

check("Không có lỗi JavaScript", errors.length === 0, errors.join(" | "));
await Promise.race([app.close(), new Promise((r) => setTimeout(r, 5000))]);
try {
  app.process().kill("SIGKILL");
} catch {
  /* đã thoát */
}
console.log(failed ? `\n${failed} kiểm tra THẤT BẠI` : "\nE2E định dạng có điều kiện đạt");
process.exit(failed ? 1 : 0);
