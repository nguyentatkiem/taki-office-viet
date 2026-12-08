#!/usr/bin/env node
// E2E PDF-05 · PDF tìm kiếm được sau OCR, trên ứng dụng thật: PDF scan 2 trang (trang 2 xoay 90°) → OCR toàn bộ
// → Lưu PDF tìm kiếm được (bản sao). Kiểm bằng trình đọc ngoài (pdftotext) và pdf.js; tệp gốc không đổi.
// Chạy: npm run build:all && xvfb-run -a node tests/e2e/pdf-searchable.mjs   (cần LibreOffice để dựng ảnh scan)
import { execFileSync } from "node:child_process";
import { mkdirSync, mkdtempSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { createRequire } from "node:module";

// Kiểm thử gửi đường dẫn trực tiếp (không qua hộp thoại Mở): bật móc cấp quyền — chỉ có tác dụng ở bản chưa đóng gói.
process.env.TAKI_E2E_GRANT_ALL ??= "1";

const require = createRequire(import.meta.url);
const { _electron: electron } = require("playwright");
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const shots = path.join(root, "tests/e2e/.tmp/pdf-searchable");
mkdirSync(shots, { recursive: true });
const work = mkdtempSync(path.join(os.tmpdir(), "taki-pdfsearch-"));
const docs = path.join(work, "docs");
const out = path.join(work, "out");
mkdirSync(docs);
mkdirSync(out);
let failed = 0;
const check = (name, cond, extra = "") => {
  console.log(`${cond ? "PASS" : "FAIL"}  ${name}${extra ? " — " + extra : ""}`);
  if (!cond) failed++;
};

// Ảnh scan dựng bằng LibreOffice từ DOCX (chữ thật, không có lớp chữ trong PDF).
const { Document, Packer, Paragraph, TextRun } = require("docx");
const d = new Document({ sections: [{ children: ["CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", "Độc lập - Tự do - Hạnh phúc", "Biên bản họp tổ công tác"].map((t) => new Paragraph({ children: [new TextRun({ text: t, size: 40, font: "Times New Roman" })] })) }] });
writeFileSync(path.join(work, "scan.docx"), await Packer.toBuffer(d));
execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${work}/lo`, "--convert-to", "png", "--outdir", work, path.join(work, "scan.docx")], { stdio: "ignore", timeout: 120000 });
const pngName = readdirSync(work).find((n) => n.endsWith(".png"));
if (!pngName) throw new Error("Không dựng được ảnh scan (cần LibreOffice)");
const { PDFDocument, degrees } = require("pdf-lib");
const pdf = await PDFDocument.create();
const img = await pdf.embedPng(readFileSync(path.join(work, pngName)));
// Trang 1: bình thường. Trang 2: như máy scan lưu ảnh nằm ngang kèm /Rotate 90 — hiển thị đứng (chữ đọc được).
const p1 = pdf.addPage([img.width, img.height]);
p1.drawImage(img, { x: 0, y: 0, width: img.width, height: img.height });
const p2 = pdf.addPage([img.height, img.width]);
p2.drawImage(img, { x: img.height, y: 0, width: img.width, height: img.height, rotate: degrees(90) });
p2.setRotation(degrees(90));
const scanPdf = path.join(docs, "Biên bản scan.pdf");
writeFileSync(scanPdf, await pdf.save());
const original = readFileSync(scanPdf);

const env = { ...process.env, TAKI_USER_DATA: path.join(work, "ud"), TAKI_MULTI_INSTANCE: "1", TAKI_E2E_SAVE_DIR: out };
const app = await electron.launch({ executablePath: require("electron"), args: [root, "--no-sandbox", "--use-mock-keychain"], env });
const page = await app.firstWindow();
const errors = [];
page.on("pageerror", (e) => errors.push(e.message));
await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].setContentSize(1440, 900));
await page.waitForSelector(".sh-status", { timeout: 30000 });
await app.evaluate(({ BrowserWindow }, p) => BrowserWindow.getAllWindows()[0].webContents.send("taki:event", { type: "open-paths", paths: [p] }), scanPdf);

const v = page.locator('section.sh-view[aria-label="Biên bản scan.pdf"]');
try {
  await v.locator("canvas").first().waitFor({ timeout: 20000 });
  await v.locator("button", { hasText: "OCR" }).first().click();
  await v.getByLabel("Phạm vi trang").selectOption("all");
  await v.getByLabel("Định dạng đầu ra").selectOption("pdf");
  check("Có lựa chọn “PDF tìm kiếm được (bản sao)”", (await v.getByLabel("Định dạng đầu ra").inputValue()) === "pdf");
  await v.locator("button.tk-btn-primary", { hasText: /Nhận dạng/ }).first().click();
  await page.locator(".sh-status", { hasText: "2 trang đã nhận dạng" }).waitFor({ timeout: 180000 });
  const saveBtn = v.getByRole("button", { name: "Lưu PDF tìm kiếm được…" });
  await saveBtn.waitFor({ timeout: 20000 });
  await page.screenshot({ path: path.join(shots, "ocr-pdf.png") });
  await saveBtn.click();
  const target = path.join(out, "Biên bản scan-tim-kiem-duoc.pdf");
  for (let i = 0; i < 120; i++) {
    try {
      readFileSync(target);
      break;
    } catch {
      await page.waitForTimeout(500);
    }
  }
  const saved = readFileSync(target);
  const ext = execFileSync("pdftotext", ["-enc", "UTF-8", target, "-"]).toString("utf8");
  const pages = ext.split("\f").map((t) => t.replace(/\s+/g, " "));
  check("Trình đọc ngoài (pdftotext) tìm thấy chữ tiếng Việt trang 1", /CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM/.test(pages[0]), pages[0].slice(0, 80));
  check("Trang xoay 90° cũng có lớp chữ đúng", /CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM/.test(pages[1] ?? ""), (pages[1] ?? "").slice(0, 80));
  check("Có “Độc lập - Tự do - Hạnh phúc”", /Độc lập.{0,3}Tự do.{0,3}Hạnh phúc/.test(pages[0]));
  check("Tệp gốc không bị thay đổi", Buffer.compare(original, readFileSync(scanPdf)) === 0);
  check("Bản sao vẫn đủ 2 trang", (await PDFDocument.load(saved)).getPageCount() === 2);
} catch (e) {
  const toasts = await page.locator(".sh-toasts").innerText().catch(() => "");
  check("Luồng PDF tìm kiếm được", false, `${String(e.message).split("\n")[0]} · thông báo: ${toasts.replace(/\s+/g, " ").slice(0, 300)}`);
  await page.screenshot({ path: path.join(shots, "loi.png") }).catch(() => undefined);
}
check("Không có lỗi JavaScript", errors.length === 0, errors.join(" | "));
await app.close();
console.log(failed ? `\n${failed} kiểm tra THẤT BẠI` : "\nPDF tìm kiếm được E2E đạt");
process.exit(failed ? 1 : 0);
