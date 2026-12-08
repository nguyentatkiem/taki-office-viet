#!/usr/bin/env node
// E2E giao diện thật trên Electron (QA-01, QA-08 một phần). Chạy: xvfb-run -a npm run test:e2e
import { mkdtempSync, mkdirSync, existsSync, readFileSync, rmSync, writeFileSync, copyFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { createRequire } from "node:module";
import { KEY } from "./keys.mjs";

// Kiểm thử gửi đường dẫn trực tiếp (không qua hộp thoại Mở): bật móc cấp quyền — chỉ có tác dụng ở bản chưa đóng gói.
process.env.TAKI_E2E_GRANT_ALL ??= "1";

const require = createRequire(import.meta.url);
const { _electron: electron } = require("playwright");
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const electronBin = require("electron");
const shots = path.join(root, "tests/e2e/.tmp/screenshots");
mkdirSync(shots, { recursive: true });
const userData = mkdtempSync(path.join(os.tmpdir(), "taki-e2e-ud-"));
const docs = mkdtempSync(path.join(os.tmpdir(), "taki-e2e-docs-"));
const saveDir = path.join(docs, "Đầu ra");
mkdirSync(saveDir);
let failed = 0;
const check = (name, cond, extra = "") => {
  console.log(`${cond ? "PASS" : "FAIL"}  ${name}${extra ? " — " + extra : ""}`);
  if (!cond) failed++;
};

// Fixture: mẫu + tệp tạo bằng CLI.
const fx = (n) => path.join(docs, n);
copyFileSync(path.join(root, "taki/templates/bao-gia.docx"), fx("Báo giá Phương Nam.docx"));
copyFileSync(path.join(root, "taki/templates/thu-chi.xlsx"), fx("Thu chi.xlsx"));
copyFileSync(path.join(root, "taki/templates/bao-cao-tuan.pptx"), fx("Báo cáo tuần.pptx"));
writeFileSync(fx("Ghi chú họp.md"), "# Ghi chú họp\n\n## 1. Mục tiêu\n\n- [x] Sao lưu dữ liệu\n- [ ] Kiểm tra hệ thống\n\n| Hạng mục | Giá trị |\n|---|---|\n| Môi trường | Sản xuất |\n");
writeFileSync(fx("Trang giới thiệu.html"), '<!doctype html><html lang="vi"><head><meta charset="utf-8"><title>Giới thiệu</title></head><body><h1>Xin chào</h1><img src="https://example.com/a.png"><script>document.title="HACK"</script></body></html>');
writeFileSync(fx("đơn hàng.csv"), "﻿Mã đơn;Ngày;Số tiền;Trạng thái\r\n00027;04/05/2026;1.250.000;Đã thanh toán\r\n00028;05/05/2026;300.000;Chờ\r\n");
// CSV nhiều cột chữ dài: bảng xem trước ở bước 3 rộng hơn cửa sổ (hồi quy: hộp thoại bị đẩy lệch, nút Nhập nằm ngoài màn hình).
writeFileSync(fx("đơn hàng rộng.csv"), "\uFEFF" + ["Mã đơn;Ngày đặt;Khách hàng;Sản phẩm;Số lượng;Đơn giá;Thành tiền;Trạng thái;Ghi chú", ...Array.from({ length: 6 }, (_, k) => `0002${k};0${k + 1}/05/2026;Công ty Cổ phần Phần mềm Trường Sơn chi nhánh ${k};Bàn làm việc gỗ sồi tự nhiên 1m4 kèm hộc tủ;12;3.450.000;41.400.000;Đã thanh toán;Giao tầng 3, liên hệ bảo vệ trước khi lên`)].join("\r\n") + "\r\n");
{
  const { PDFDocument, StandardFonts } = require("pdf-lib");
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  for (let i = 1; i <= 3; i++) pdf.addPage([595, 842]).drawText(`Trang ${i} - Ho so dao tao`, { x: 60, y: 760, size: 22, font });
  writeFileSync(fx("Hồ sơ đào tạo.pdf"), await pdf.save());
}
writeFileSync(fx("hong.docx"), "day khong phai docx");

const env = { ...process.env, TAKI_USER_DATA: userData, TAKI_MULTI_INSTANCE: "1", TAKI_E2E_SAVE_DIR: saveDir, ELECTRON_DISABLE_SECURITY_WARNINGS: "1" };
const launch = () => electron.launch({ executablePath: electronBin, args: [root, "--no-sandbox", "--use-mock-keychain"], env });
const openPaths = (app, paths) => app.evaluate(({ BrowserWindow }, p) => BrowserWindow.getAllWindows()[0].webContents.send("taki:event", { type: "open-paths", paths: p }), paths);
const menu = (app, command) => app.evaluate(({ BrowserWindow }, c) => BrowserWindow.getAllWindows()[0].webContents.send("taki:event", { type: "menu", command: c }), command);

let app = await launch();
let page = await app.firstWindow();
page.on("pageerror", (e) => console.log("  [pageerror]", e.message));
await page.setViewportSize({ width: 1440, height: 900 }).catch(() => undefined);
try {
  await page.waitForSelector(".hm-cards", { timeout: 20000 });
  check("Trang chủ hiển thị 6 thẻ định dạng", (await page.locator(".hm-card").count()) === 6);
  await page.screenshot({ path: path.join(shots, "01-trang-chu.png") });

  // Mở từng định dạng (QA-01)
  const cases = [
    ["Báo giá Phương Nam.docx", ".ProseMirror"],
    ["Thu chi.xlsx", ".xs-grid, [class*='xs-']"],
    ["Báo cáo tuần.pptx", "[class*='ps-']"],
    ["Hồ sơ đào tạo.pdf", "[class*='pf-'] canvas"],
    ["Trang giới thiệu.html", ".cm-editor"],
    ["Ghi chú họp.md", ".cm-editor"],
  ];
  for (const [name, sel] of cases) {
    await openPaths(app, [fx(name)]);
    const tab = page.locator(".sh-tab", { hasText: name });
    await tab.waitFor({ timeout: 15000 });
    const view = page.locator(`section.sh-view[aria-label="${name}"]`);
    const ok = await view.locator(sel).first().waitFor({ timeout: 20000 }).then(() => true, () => false);
    check(`Mở ${name}`, ok);
    await page.waitForTimeout(800);
    await page.screenshot({ path: path.join(shots, `02-${name.replace(/[^\w.]+/g, "_")}.png`) });
  }
  // Mở lại tệp đã mở → không tạo tab trùng
  await openPaths(app, [fx("Ghi chú họp.md")]);
  await page.waitForTimeout(600);
  check("Tệp đã mở không sinh tab trùng", (await page.locator(".sh-tab", { hasText: "Ghi chú họp.md" }).count()) === 1);

  // HTML: preview không chạy script, iframe sandbox
  const htmlView = page.locator('section.sh-view[aria-label="Trang giới thiệu.html"]');
  await page.locator(".sh-tab", { hasText: "Trang giới thiệu.html" }).click();
  const sandbox = await htmlView.locator("iframe").first().getAttribute("sandbox").catch(() => null);
  check("Preview HTML sandbox không cho script", sandbox !== null && !String(sandbox).includes("allow-scripts"), `sandbox="${sandbox}"`);

  // Markdown: sửa → dirty → Lưu (ghi vào tệp nguồn)
  await page.locator(".sh-tab", { hasText: "Ghi chú họp.md" }).click();
  const mdView = page.locator('section.sh-view[aria-label="Ghi chú họp.md"]');
  await mdView.locator(".cm-content").first().click();
  await page.keyboard.press(KEY.docEnd);
  await page.keyboard.type("\nDòng mới gõ tiếng Việt: Đã kiểm tra.");
  await page.waitForTimeout(300);
  check("Sửa làm tab có dấu chưa lưu", (await page.locator(".sh-tab.is-active .sh-dirty").count()) === 1);
  await menu(app, "save");
  await page.waitForTimeout(1200);
  const saved = readFileSync(fx("Ghi chú họp.md"), "utf8");
  check("Lưu ghi đúng nội dung vào tệp nguồn", saved.includes("Đã kiểm tra.") && saved.startsWith("# Ghi chú họp"));
  check("Sau khi lưu hết dấu chưa lưu", (await page.locator(".sh-tab.is-active .sh-dirty").count()) === 0);

  // DOCX: sửa + Lưu bản sao (FLOW-01): nguồn giữ nguyên byte, tab vẫn dirty
  const before = readFileSync(fx("Báo giá Phương Nam.docx"));
  await page.locator(".sh-tab", { hasText: "Báo giá Phương Nam.docx" }).click();
  const docView = page.locator('section.sh-view[aria-label="Báo giá Phương Nam.docx"]');
  await docView.locator(".ProseMirror").first().click();
  await page.keyboard.press(KEY.docStart);
  await page.keyboard.type("Kính gửi anh Nam. ");
  await menu(app, "save-copy");
  await page.waitForTimeout(800);
  const confirmBtn = page.locator(".tk-modal button", { hasText: "Lưu bản sao" });
  if (await confirmBtn.count()) await confirmBtn.first().click();
  await page.waitForTimeout(1500);
  const copyPath = path.join(saveDir, "Báo giá Phương Nam.docx");
  check("Lưu bản sao DOCX tạo tệp mới", existsSync(copyPath));
  check("Lưu bản sao giữ nguyên byte tệp nguồn", Buffer.compare(before, readFileSync(fx("Báo giá Phương Nam.docx"))) === 0);
  check("Tab nguồn vẫn còn thay đổi chưa lưu", (await page.locator(".sh-tab.is-active .sh-dirty").count()) === 1);

  // Xuất PDF từ Markdown
  await page.locator(".sh-tab", { hasText: "Ghi chú họp.md" }).click();
  await menu(app, "export-pdf");
  await page.waitForTimeout(3000);
  const pdfOut = path.join(saveDir, "Ghi chú họp.pdf");
  check("Xuất PDF từ Markdown", existsSync(pdfOut) && readFileSync(pdfOut).subarray(0, 5).toString() === "%PDF-");

  // Tệp hỏng: báo lỗi, không mở tab
  await openPaths(app, [fx("hong.docx")]);
  await page.waitForTimeout(1200);
  check("Tệp hỏng báo lỗi và không mở tab", (await page.locator(".sh-tab", { hasText: "hong.docx" }).count()) === 0 && (await page.locator(".sh-toast-error").count()) > 0);

  // CSV import wizard
  await openPaths(app, [fx("đơn hàng.csv")]);
  await page.waitForTimeout(1500);
  check("Mở CSV hiện trình nhập", (await page.locator(".tk-modal").count()) > 0);
  await page.screenshot({ path: path.join(shots, "03-nhap-csv.png") });
  await page.keyboard.press("Escape");

  // Bước 3 của trình nhập với bảng xem trước rộng: hộp thoại phải nằm trọn trong cửa sổ, nút Nhập bấm được.
  await openPaths(app, [fx("đơn hàng rộng.csv")]);
  await page.locator(".tk-modal", { hasText: "Nhập dữ liệu CSV" }).waitFor({ timeout: 15000 });
  await page.locator(".tk-modal button", { hasText: "Tiếp tục" }).click();
  await page.locator(".tk-modal button", { hasText: "Nhập dữ liệu" }).waitFor({ timeout: 10000 });
  await page.waitForTimeout(400);
  const csvGeo = await page.evaluate(() => {
    const m = document.querySelector(".tk-modal").getBoundingClientRect();
    const b = [...document.querySelectorAll(".tk-modal button")].find((x) => x.textContent.includes("Nhập dữ liệu")).getBoundingClientRect();
    return { vw: innerWidth, vh: innerHeight, left: m.left, right: m.right, bRight: b.right, bBottom: b.bottom };
  });
  check("Trình nhập CSV bước 3 nằm trọn trong cửa sổ", csvGeo.left >= 0 && csvGeo.right <= csvGeo.vw && csvGeo.bRight <= csvGeo.vw && csvGeo.bBottom <= csvGeo.vh, JSON.stringify(csvGeo));
  await page.screenshot({ path: path.join(shots, "03b-nhap-csv-buoc3.png") });
  await page.keyboard.press("Escape");

  // Đóng tab dirty → hỏi lưu (CORE-04)
  await page.locator(".sh-tab", { hasText: "Báo giá Phương Nam.docx" }).click();
  await menu(app, "close-tab");
  await page.waitForTimeout(500);
  check("Đóng tab chưa lưu hiện hộp thoại", (await page.locator(".tk-modal", { hasText: "Lưu thay đổi" }).count()) === 1);
  await page.screenshot({ path: path.join(shots, "04-dong-tab-chua-luu.png") });
  await page.locator(".tk-modal button", { hasText: "Hủy" }).click();
  check("Hủy đóng giữ tab", (await page.locator(".sh-tab", { hasText: "Báo giá Phương Nam.docx" }).count()) === 1);

  // Trang gần đây, kho mẫu, cài đặt
  await page.locator(".sh-tab-home").click();
  await page.locator(".hm-nav", { hasText: "Gần đây" }).click();
  await page.locator(".hm-search input").fill("bao gia");
  await page.waitForTimeout(300);
  check("Tìm gần đây không dấu khớp tên có dấu", (await page.locator(".hm-tr", { hasText: "Báo giá Phương Nam" }).count()) >= 1);
  await page.screenshot({ path: path.join(shots, "05-gan-day.png") });
  await page.locator(".hm-nav", { hasText: "Kho mẫu" }).click();
  check("Kho mẫu có 3 mẫu", (await page.locator(".hm-tpl").count()) === 3);
  await page.screenshot({ path: path.join(shots, "06-kho-mau.png") });
  await page.locator(".hm-nav", { hasText: "Cài đặt" }).first().click();
  await page.locator(".st-item", { hasText: "Claude Code" }).click();
  await page.waitForTimeout(800);
  check("Cài đặt hiển thị cấu hình MCP", (await page.locator(".ag-code pre").innerText()).includes("taki-office"));
  await page.screenshot({ path: path.join(shots, "07-cai-dat-mcp.png") });

  // Khôi phục sau khi app bị dừng giữa lúc dirty (CORE-06, QA-08)
  await page.locator(".st-item", { hasText: "Lưu và khôi phục" }).click();
  await page.locator('select[aria-label="Chu kỳ lưu bản nháp"]').selectOption("10");
  await page.locator(".sh-tab", { hasText: "Ghi chú họp.md" }).click();
  await mdView.locator(".cm-content").first().click();
  await page.keyboard.type("\nNội dung chưa lưu sẽ được khôi phục.");
  await page.waitForTimeout(14000);
  app.process().kill("SIGKILL");
  await new Promise((r) => setTimeout(r, 800));
  app = await launch();
  page = await app.firstWindow();
  const rec = await page.locator(".tk-modal", { hasText: "Khôi phục tài liệu" }).waitFor({ timeout: 15000 }).then(() => true, () => false);
  check("Sau khi dừng đột ngột hiện hộp thoại khôi phục", rec);
  await page.screenshot({ path: path.join(shots, "08-khoi-phuc.png") });
  if (rec) {
    await page.locator(".tk-modal button", { hasText: "Mở bản khôi phục" }).click();
    // Bản khôi phục mở trong thẻ mới, nạp không đồng bộ → chờ tới 10 giây thay vì đọc sau một khoảng cố định.
    let txt = "";
    for (let i = 0; i < 40 && !txt.includes("khôi phục"); i++) {
      await page.waitForTimeout(250);
      txt = await page.locator("section.sh-view:not([hidden]) .cm-content").first().innerText().catch(() => "");
    }
    check("Bản khôi phục chứa nội dung chưa lưu", txt.includes("khôi phục"), txt.slice(-120));
    check("Tệp nguồn chưa bị ghi đè bởi bản nháp", !readFileSync(fx("Ghi chú họp.md"), "utf8").includes("sẽ được khôi phục"));
  }
} catch (e) {
  console.error(e);
  failed++;
  await page.screenshot({ path: path.join(shots, "99-loi.png") }).catch(() => undefined);
} finally {
  // App chặn thoát khi còn tài liệu chưa lưu (đúng hành vi) — dừng tiến trình kiểm thử trực tiếp.
  try { app.process().kill("SIGKILL"); } catch {}
  await new Promise((r) => setTimeout(r, 1000));
  rmSync(userData, { recursive: true, force: true, maxRetries: 5, retryDelay: 300 });
  rmSync(docs, { recursive: true, force: true });
}
console.log(failed ? `\n${failed} kiểm tra E2E thất bại · ảnh: ${path.relative(root, shots)}` : `\nE2E đạt · ảnh chụp: ${path.relative(root, shots)}`);
process.exit(failed ? 1 : 0);
