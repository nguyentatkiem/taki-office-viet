#!/usr/bin/env node
// E2E XLS-10 · PivotTable trên ứng dụng thật: mở tệp dữ liệu hư cấu → Chèn → PivotTable → chọn trường → Tạo →
// lưu → đọc lại bằng ExcelJS và LibreOffice (nhận PivotTable thật) → chặn sửa ô PivotTable → sửa nguồn → Làm mới → Hoàn tác.
// Chạy: npm run build:all && xvfb-run -a node tests/e2e/pivot.mjs
import { execFileSync } from "node:child_process";
import { mkdirSync, mkdtempSync, readFileSync, readdirSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { createRequire } from "node:module";

// Kiểm thử gửi đường dẫn trực tiếp (không qua hộp thoại Mở): bật móc cấp quyền — chỉ có tác dụng ở bản chưa đóng gói.
process.env.TAKI_E2E_GRANT_ALL ??= "1";

const require = createRequire(import.meta.url);
const { _electron: electron } = require("playwright");
const ExcelJS = require("exceljs");
const JSZip = require("jszip");
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const shots = path.join(root, "tests/e2e/.tmp/pivot");
mkdirSync(shots, { recursive: true });
// DOCS_WORK: thư mục làm việc có tên tự nhiên khi chụp ảnh cho hướng dẫn (đường dẫn hiện trên thanh trạng thái).
const work = process.env.DOCS_WORK ? (mkdirSync(process.env.DOCS_WORK, { recursive: true }), process.env.DOCS_WORK) : mkdtempSync(path.join(os.tmpdir(), "taki-pivot-"));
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

// Dữ liệu bán hàng hư cấu.
const file = path.join(work, "Bán hàng.xlsx");
{
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("Dữ liệu");
  ws.addRow(["Vùng", "Sản phẩm", "Kênh", "Doanh thu"]);
  const reg = ["Hà Nội", "Đà Nẵng", "TP HCM"];
  const prod = ["Áo", "Quần", "Mũ"];
  for (let i = 1; i <= 30; i++) ws.addRow([reg[i % 3], prod[Math.floor(i / 3) % 3], i % 2 ? "Online" : "Cửa hàng", i * 100000]);
  await wb.xlsx.writeFile(file);
}
const totalOf = (reg) => {
  let s = 0;
  for (let i = 1; i <= 30; i++) if (["Hà Nội", "Đà Nẵng", "TP HCM"][i % 3] === reg) s += i * 100000;
  return s;
};

const env = { ...process.env, TAKI_USER_DATA: path.join(work, "ud"), TAKI_MULTI_INSTANCE: "1", TAKI_E2E_SAVE_DIR: path.join(work, "out") };
const app = await electron.launch({ executablePath: require("electron"), args: [root, "--no-sandbox", "--use-mock-keychain"], env });
const page = await app.firstWindow();
const errors = [];
page.on("pageerror", (e) => errors.push(e.message));
await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].setContentSize(1440, 900));
await page.waitForSelector(".sh-status", { timeout: 30000 });
const send = (ev) => app.evaluate(({ BrowserWindow }, e) => BrowserWindow.getAllWindows()[0].webContents.send("taki:event", e), ev);
const view = () => page.locator("section.sh-view:not([hidden])");
const ribbon = async (tab, label) => {
  await view().locator(".xs-tab", { hasText: tab }).click();
  await view().getByRole("button", { name: label }).first().click();
};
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
async function savedPivotSheet() {
  await send({ type: "menu", command: "save" });
  await page.waitForTimeout(500);
  const goOn = page.locator(".tk-modal button", { hasText: "Vẫn lưu" });
  if (await goOn.count()) await goOn.click();
  await page.waitForTimeout(1500);
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(file);
  return wb;
}
const rowOf = (ws, label) => {
  let found = null;
  ws.eachRow((row) => {
    if (row.getCell(1).value === label) found = row;
  });
  return found;
};

await send({ type: "open-paths", paths: [file] });
await view().locator(".xs-scroller").waitFor({ timeout: 20000 });

await step("Tạo PivotTable từ Chèn → PivotTable", async () => {
  await gotoCell("B2");
  await ribbon("Chèn", "PivotTable — tạo hoặc sửa bảng tổng hợp");
  const dlg = page.getByRole("dialog");
  await dlg.waitFor();
  check("Vùng nguồn tự mở rộng tới cả bảng", (await dlg.getByLabel("Vùng nguồn").inputValue()) === "'Dữ liệu'!$A$1:$D$31");
  await dlg.getByLabel("Vùng", { exact: true }).check(); // chữ → Hàng
  await dlg.getByLabel("Doanh thu", { exact: true }).check(); // số → Giá trị (Tổng)
  await dlg.getByLabel("Kênh", { exact: true }).check();
  await dlg.getByLabel("Chuyển Kênh sang vùng").selectOption("cols");
  await dlg.locator(".xs-pv-table").waitFor();
  check("Xem trước hiện bảng tổng hợp", (await dlg.locator(".xs-pv-table").innerText()).includes("Tổng cộng"));
  await page.screenshot({ path: path.join(shots, "hop-thoai.png") });
  await dlg.getByRole("button", { name: "Tạo" }).click();
  await view().locator(".xs-sheettab.is-active", { hasText: "Bảng tổng hợp" }).waitFor();
  check("PivotTable đặt ở trang tính mới “Bảng tổng hợp”", true);
  await page.screenshot({ path: path.join(shots, "da-tao.png") });
  // DOCS=1: cập nhật ảnh trong hướng dẫn sử dụng.
  if (process.env.DOCS) await page.screenshot({ path: path.join(root, "docs/images/109-excel-pivottable.png") });
});

await step("Lưu → PivotTable Excel thật, số đúng", async () => {
  const wb = await savedPivotSheet();
  const ws = wb.getWorksheet("Bảng tổng hợp");
  check("Có trang tính kết quả", !!ws);
  const hn = ws && rowOf(ws, "Hà Nội");
  const last = hn ? hn.cellCount : 0;
  check("Tổng cộng của Hà Nội đúng", hn && hn.getCell(last).value === totalOf("Hà Nội"), String(hn?.getCell(last).value));
  const zip = await JSZip.loadAsync(readFileSync(file));
  const names = Object.keys(zip.files);
  check("Tệp có pivotTable + pivotCache", names.some((n) => n.startsWith("xl/pivotTables/pivotTable")) && names.some((n) => n.startsWith("xl/pivotCache/pivotCacheDefinition")));
  if (hasSoffice) {
    const out = mkdtempSync(path.join(os.tmpdir(), "taki-pv-lo-"));
    execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${out}/p`, "--convert-to", "ods", "--outdir", out, file], { stdio: "ignore", timeout: 120000 });
    const ods = readdirSync(out).find((n) => n.endsWith(".ods"));
    const xml = ods ? await (await JSZip.loadAsync(readFileSync(path.join(out, ods)))).file("content.xml").async("string") : "";
    check("LibreOffice nhận PivotTable (data-pilot) với trường Vùng ở hàng", /<table:data-pilot-field table:source-field-name="Vùng" table:orientation="row"/.test(xml));
  }
});

await step("Ô PivotTable không sửa trực tiếp được", async () => {
  await gotoCell("B6");
  await page.keyboard.type("9");
  await page.locator(".sh-toast", { hasText: "PivotTable" }).first().waitFor({ timeout: 5000 });
  check("Báo dùng Sửa/Làm mới PivotTable", true);
  check("Thanh trạng thái hiện tên PivotTable", (await page.locator(".sh-status").innerText()).includes("PivotTable1"));
  await ribbon("Chèn", "Chèn hàng phía trên");
  await page.locator(".sh-toast", { hasText: "cắt ngang PivotTable" }).first().waitFor({ timeout: 5000 });
  check("Chặn chèn hàng cắt ngang PivotTable", true);
  await ribbon("Dữ liệu", "Làm mới mọi PivotTable");
  await page.locator(".sh-toast", { hasText: "không có thay đổi" }).first().waitFor({ timeout: 5000 });
  check("Làm mới khi nguồn không đổi: báo không có thay đổi", true);
});

await step("Sửa nguồn → Làm mới PivotTable → Hoàn tác", async () => {
  await view().locator(".xs-sheettab", { hasText: "Dữ liệu" }).click();
  await gotoCell("D4"); // hàng i=3 → Hà Nội
  await page.keyboard.type("1000000");
  await page.keyboard.press("Enter");
  await ribbon("Dữ liệu", "Làm mới mọi PivotTable");
  await page.locator(".sh-toast", { hasText: "Đã làm mới 1 PivotTable" }).waitFor({ timeout: 5000 });
  let wb = await savedPivotSheet();
  let hn = rowOf(wb.getWorksheet("Bảng tổng hợp"), "Hà Nội");
  check("Làm mới cập nhật tổng Hà Nội", hn.getCell(hn.cellCount).value === totalOf("Hà Nội") - 300000 + 1000000, String(hn.getCell(hn.cellCount).value));
  await send({ type: "menu", command: "undo" });
  await page.waitForTimeout(300);
  wb = await savedPivotSheet();
  hn = rowOf(wb.getWorksheet("Bảng tổng hợp"), "Hà Nội");
  check("Hoàn tác trả lại kết quả trước khi làm mới", hn.getCell(hn.cellCount).value === totalOf("Hà Nội"), String(hn.getCell(hn.cellCount).value));
});

await step("Mở lại tệp → PivotTable sửa được (Sửa PivotTable…)", async () => {
  await send({ type: "menu", command: "close-tab" });
  await page.waitForTimeout(800);
  const keep = page.locator(".tk-modal button", { hasText: /Không lưu|Bỏ/ });
  if (await keep.count()) await keep.first().click();
  await send({ type: "open-paths", paths: [file] });
  await view().locator(".xs-scroller").waitFor({ timeout: 20000 });
  await view().locator(".xs-sheettab", { hasText: "Bảng tổng hợp" }).click();
  await gotoCell("A6");
  await ribbon("Chèn", "PivotTable — tạo hoặc sửa bảng tổng hợp");
  const dlg = page.getByRole("dialog");
  await dlg.waitFor();
  check("Hộp thoại sửa PivotTable từ tệp", (await dlg.locator("h2").first().innerText()).includes("Sửa PivotTable"));
  await dlg.getByRole("button", { name: "Hủy" }).click();
});

await step("Trường tính toán + Hiển thị giá trị dạng % tổng chung → lưu → đọc lại", async () => {
  await gotoCell("A6");
  await ribbon("Chèn", "PivotTable — tạo hoặc sửa bảng tổng hợp");
  const dlg = page.getByRole("dialog");
  await dlg.waitFor();
  await dlg.getByLabel("Tên trường tính toán").fill("Có VAT");
  await dlg.getByLabel("Công thức trường tính toán").fill("'Doanh thu' / ");
  check("Công thức sai báo lỗi ngay", (await dlg.innerText()).includes("Công thức chưa kết thúc"));
  await dlg.getByLabel("Công thức trường tính toán").fill("'Doanh thu'*1,1");
  await dlg.getByRole("button", { name: "Thêm trường" }).click();
  await dlg.getByLabel("Hiển thị giá trị dạng cho Doanh thu").selectOption("percentOfTotal");
  await page.waitForTimeout(500);
  const prev = await dlg.locator(".xs-pv-table").innerText();
  check("Xem trước có cột trường tính toán", prev.includes("Tổng Có VAT"), prev.slice(0, 200));
  await page.screenshot({ path: path.join(shots, "truong-tinh-toan.png") });
  await dlg.getByRole("button", { name: "Cập nhật" }).click();
  await page.waitForTimeout(500);
  await savedPivotSheet();
  const zip = await JSZip.loadAsync(readFileSync(file));
  const cache = await zip.file(Object.keys(zip.files).find((n) => /pivotCacheDefinition\d*\.xml$/.test(n))).async("string");
  const table = await zip.file(Object.keys(zip.files).find((n) => /pivotTables\/pivotTable\d*\.xml$/.test(n))).async("string");
  check("pivotCache có cacheField công thức (databaseField=0)", /<cacheField name="Có VAT"[^>]*formula="(?:'|&apos;)Doanh thu(?:'|&apos;)\*1.1"[^>]*databaseField="0"/.test(cache), (cache.match(/<cacheField name="Có VAT"[^>]*>/) ?? [""])[0]);
  check("dataField Doanh thu showDataAs=percentOfTotal", /<dataField [^>]*showDataAs="percentOfTotal"/.test(table));
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(file);
  const ws = wb.getWorksheet("Bảng tổng hợp");
  const hn = rowOf(ws, "Hà Nội");
  const vals = hn ? hn.values.filter((v) => typeof v === "number") : [];
  // Nguồn đã sửa ở bước trước (D4: 300.000 → 1.000.000).
  const hnTotal = totalOf("Hà Nội") + 700000;
  const grand = 46500000 + 700000;
  check("Giá trị % tổng chung của Hà Nội đúng", vals.some((v) => Math.abs(v - hnTotal / grand) < 1e-9), JSON.stringify(vals));
  check("Giá trị trường tính toán (Hà Nội) = tổng × 1,1", vals.some((v) => Math.abs(v - hnTotal * 1.1) < 1e-6), JSON.stringify(vals));
  // Mở lại: PivotTable có trường tính toán vẫn sửa được.
  await send({ type: "menu", command: "close-tab" });
  await page.waitForTimeout(800);
  await send({ type: "open-paths", paths: [file] });
  await view().locator(".xs-scroller").waitFor({ timeout: 20000 });
  await view().locator(".xs-sheettab", { hasText: "Bảng tổng hợp" }).click();
  await gotoCell("A6");
  await ribbon("Chèn", "PivotTable — tạo hoặc sửa bảng tổng hợp");
  await dlg.waitFor();
  check("Mở lại: hộp thoại sửa có trường tính toán", (await dlg.innerText()).includes("Có VAT"));
  check("Mở lại: giữ % tổng chung", (await dlg.getByLabel("Hiển thị giá trị dạng cho Doanh thu").inputValue()) === "percentOfTotal");
  await dlg.getByRole("button", { name: "Hủy" }).click();
});

check("Không có lỗi JavaScript", errors.length === 0, errors.join(" | "));
await app.close();
console.log(failed ? `\n${failed} kiểm tra THẤT BẠI` : "\nPivotTable E2E đạt");
process.exit(failed ? 1 : 0);

