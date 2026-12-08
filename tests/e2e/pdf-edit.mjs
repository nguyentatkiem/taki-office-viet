#!/usr/bin/env node
// E2E PDF-04 · Sửa đối tượng PDF có sẵn trên ứng dụng thật (không lớp phủ):
// PDF 2 dòng chữ Helvetica + 1 ảnh → “Sửa nội dung” → sửa dòng 1 thành chữ tiếng Việt (phông thay thế), xóa dòng 2,
// kéo ảnh sang chỗ khác → Hoàn tác/Làm lại → THÊM chữ tiếng Việt mới (phông đơn cách) + THÊM ảnh mới, sửa lại chữ đã thêm
// → Lưu bản sao → mở lại bản sao: chữ/ảnh đã thêm vẫn sửa được. Kiểm bằng trình đọc ngoài (pdftotext/pdfimages): chữ cũ
// biến mất khỏi luồng nội dung (không chỉ bị che), chữ mới tìm được, ảnh vẫn một, tệp gốc không đổi.
// Chạy: npm run build:all && xvfb-run -a node tests/e2e/pdf-edit.mjs
import { createHash } from "node:crypto";
import { execFileSync } from "node:child_process";
import { mkdirSync, mkdtempSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { createRequire } from "node:module";

process.env.TAKI_E2E_GRANT_ALL ??= "1";

const require = createRequire(import.meta.url);
const { _electron: electron } = require("playwright");
const { PDFDocument, StandardFonts, rgb } = require("pdf-lib");
const { createCanvas } = require("@napi-rs/canvas");
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const shots = path.join(root, "tests/e2e/.tmp/pdf-edit");
mkdirSync(shots, { recursive: true });
const work = mkdtempSync(path.join(os.tmpdir(), "taki-pdfedit-"));
const out = path.join(work, "out");
mkdirSync(out);
let failed = 0;
const check = (name, cond, extra = "") => {
  console.log(`${cond ? "PASS" : "FAIL"}  ${name}${extra ? " — " + extra : ""}`);
  if (!cond) failed++;
};
const sha = (f) => createHash("sha256").update(readFileSync(f)).digest("hex");

// PDF mẫu hư cấu: hai dòng chữ, một ảnh logo.
const src = path.join(work, "Bao gia mau.pdf");
{
  const doc = await PDFDocument.create();
  const page = doc.addPage([420, 300]);
  const f = await doc.embedFont(StandardFonts.Helvetica);
  page.drawText("Bao gia so 12", { x: 40, y: 240, size: 20, font: f });
  page.drawText("Dong can xoa", { x: 40, y: 200, size: 14, font: f, color: rgb(0.6, 0, 0) });
  const c = createCanvas(80, 50);
  const g = c.getContext("2d");
  g.fillStyle = "#1e6bd6";
  g.fillRect(0, 0, 80, 50);
  const img = await doc.embedPng(await c.encode("png"));
  page.drawImage(img, { x: 40, y: 60, width: 80, height: 50 });
  writeFileSync(src, await doc.save());
}
const before = sha(src);

const env = { ...process.env, TAKI_USER_DATA: path.join(work, "ud"), TAKI_MULTI_INSTANCE: "1", TAKI_E2E_SAVE_DIR: out };
const app = await electron.launch({ executablePath: require("electron"), args: [root, "--no-sandbox", "--use-mock-keychain"], env });
const page = await app.firstWindow();
const errors = [];
page.on("pageerror", (e) => errors.push(e.message));
await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].setContentSize(1440, 900));
await page.waitForSelector(".sh-status", { timeout: 30000 });
await app.evaluate(({ BrowserWindow }, p) => BrowserWindow.getAllWindows()[0].webContents.send("taki:event", { type: "open-paths", paths: p }), [src]);
const v = page.locator('section.sh-view[aria-label="Bao gia mau.pdf"]');
const toast = async () => (await page.locator(".sh-toasts").innerText().catch(() => "")).replace(/\s+/g, " ");
try {
  await v.locator("canvas").first().waitFor({ timeout: 30000 });
  const btn = v.getByRole("button", { name: "Sửa nội dung" });
  check("Nút “Sửa nội dung” bật", await btn.isEnabled());
  await btn.click();
  await v.locator(".pf-editobj.is-text").first().waitFor({ timeout: 15000 });
  check("Liệt kê 2 đoạn chữ + 1 ảnh có sẵn", (await v.locator(".pf-editobj.is-text").count()) === 2 && (await v.locator(".pf-editobj.is-image").count()) === 1);
  await page.screenshot({ path: path.join(shots, "che-do-sua.png") });

  // 1) Sửa chữ: tiếng Việt (Helvetica không có dấu → phông thay thế, cùng vị trí/cỡ).
  await v.getByRole("button", { name: "Chữ: Bao gia so 12" }).click();
  const input = v.getByLabel("Nội dung chữ");
  // Chữ gốc được đọc từ trang bất đồng bộ sau khi chọn — chờ tối đa 5 giây thay vì đọc ngay.
  let orig = "";
  for (let i = 0; i < 50 && orig !== "Bao gia so 12"; i++) {
    orig = await input.inputValue();
    if (orig !== "Bao gia so 12") await page.waitForTimeout(100);
  }
  check("Ô sửa mang sẵn chữ gốc", orig === "Bao gia so 12", orig);
  await input.fill("Báo giá số 12 — Hà Nội");
  await page.screenshot({ path: path.join(shots, "sua-chu.png") });
  await input.press("Enter");
  await v.getByRole("button", { name: "Chữ: Báo giá số 12 — Hà Nội" }).waitFor({ timeout: 15000 });
  check("Đã sửa chữ (đọc lại từ nội dung trang)", true);
  check("Báo dùng phông thay thế", /phông thay thế/.test(await toast()), (await toast()).slice(0, 200));

  // 2) Xóa dòng 2.
  await v.getByRole("button", { name: "Chữ: Dong can xoa" }).click();
  await v.getByRole("button", { name: "Xóa chữ" }).click();
  await page.waitForFunction(() => ![...document.querySelectorAll(".pf-editobj.is-text")].some((e) => e.getAttribute("aria-label") === "Chữ: Dong can xoa"), null, { timeout: 15000 });
  const left = await page.waitForFunction(() => document.querySelectorAll(".pf-editobj.is-text").length === 1, null, { timeout: 15000 }).then(() => true, () => false);
  check("Đã xóa dòng chữ", left, String(await v.locator(".pf-editobj.is-text").count()));

  // 3) Ảnh: chọn rồi kéo sang phải 120 px.
  const img = v.locator(".pf-editobj.is-image").first();
  await img.click();
  const b0 = await img.boundingBox();
  await page.mouse.move(b0.x + b0.width / 2, b0.y + b0.height / 2);
  await page.mouse.down();
  await page.mouse.move(b0.x + b0.width / 2 + 60, b0.y + b0.height / 2, { steps: 5 });
  await page.mouse.move(b0.x + b0.width / 2 + 120, b0.y + b0.height / 2, { steps: 5 });
  await page.mouse.up();
  await page.waitForTimeout(1500);
  const b1 = await v.locator(".pf-editobj.is-image").first().boundingBox();
  check("Ảnh đã dời sang phải ~120 px (nội dung trang viết lại)", b1 && Math.abs(b1.x - b0.x - 120) < 6 && Math.abs(b1.y - b0.y) < 6, JSON.stringify({ b0, b1 }));
  await page.screenshot({ path: path.join(shots, "di-chuyen-anh.png") });

  // Hoàn tác / làm lại dùng chung lịch sử của trình PDF.
  await v.getByRole("button", { name: "Hoàn tác" }).click();
  await page.waitForTimeout(1200);
  const bu = await v.locator(".pf-editobj.is-image").first().boundingBox();
  check("Hoàn tác đưa ảnh về chỗ cũ", bu && Math.abs(bu.x - b0.x) < 3, JSON.stringify(bu));
  await v.getByRole("button", { name: "Làm lại" }).click();
  await page.waitForTimeout(1200);

  // 4) Thêm chữ mới: bấm “Thêm chữ”, bấm vào chỗ trống trên trang, gõ tiếng Việt, chọn phông đơn cách.
  const cv = await v.locator(".pf-editlayer").first().boundingBox();
  await v.getByRole("button", { name: "Thêm chữ", exact: true }).click();
  await page.mouse.click(cv.x + cv.width * 0.6, cv.y + cv.height * 0.42);
  const dlg = v.getByRole("dialog", { name: "Thêm chữ" });
  await dlg.waitFor({ timeout: 5000 });
  await dlg.getByLabel("Chữ mới").fill("Ghi chú: Đã duyệt");
  await dlg.getByLabel("Phông chữ").selectOption("mono");
  await dlg.getByLabel("Cỡ chữ (pt)").fill("11");
  await page.screenshot({ path: path.join(shots, "them-chu.png") });
  await dlg.getByRole("button", { name: "Thêm chữ" }).click();
  await v.locator(".pf-editobj.is-added.is-text").first().waitFor({ timeout: 15000 });
  check("Thêm chữ: khung chữ đã thêm hiện (đọc lại từ nội dung trang)", (await v.locator(".pf-editobj.is-added.is-text").getAttribute("aria-label")) === "Chữ đã thêm: Ghi chú: Đã duyệt");

  // 5) Sửa chữ đã thêm (nhiều dòng, Ctrl+Enter).
  await v.locator(".pf-editobj.is-added.is-text").first().click();
  const ed = v.getByRole("dialog", { name: "Sửa chữ đã thêm" });
  await ed.getByLabel("Nội dung chữ đã thêm").fill("Ghi chú: Đã duyệt\nngày 02/12/2026");
  await ed.getByLabel("Nội dung chữ đã thêm").press("ControlOrMeta+Enter");
  await page.waitForFunction(() => /ngày 02\/12\/2026/.test(document.querySelector(".pf-editobj.is-added.is-text")?.getAttribute("aria-label") ?? ""), null, { timeout: 15000 });
  check("Sửa chữ đã thêm (2 dòng)", true);

  // 6) Thêm ảnh mới: bấm “Thêm ảnh”, bấm vào trang, chọn tệp PNG.
  const logo = path.join(work, "logo-moi.png");
  {
    const c = createCanvas(120, 60);
    const g = c.getContext("2d");
    g.fillStyle = "#2e7d32";
    g.fillRect(0, 0, 120, 60);
    writeFileSync(logo, await c.encode("png"));
  }
  await v.getByRole("button", { name: "Thêm ảnh", exact: true }).click();
  // Chờ chế độ "Thêm ảnh" bật hẳn (nút có thể bận sau lần sửa trước) rồi mới bấm lên trang.
  await v.locator('button[aria-pressed="true"]', { hasText: "Thêm ảnh" }).waitFor({ timeout: 15000 });
  // Lớp sửa cố ý bỏ qua cú bấm khi trình soạn còn bận nạp lại sau lần sửa trước → chờ hết bận, bấm lại nếu cần.
  let chooser = null;
  for (let i = 0; i < 6 && !chooser; i++) {
    await v.locator('button[aria-pressed="true"]:not([disabled])', { hasText: "Thêm ảnh" }).waitFor({ timeout: 15000 });
    const fc = page.waitForEvent("filechooser", { timeout: 3000 }).catch(() => null);
    await page.mouse.click(cv.x + cv.width * 0.55, cv.y + cv.height * 0.62);
    chooser = await fc;
  }
  if (!chooser) throw new Error("Không mở được hộp chọn ảnh sau 6 lần bấm");
  await chooser.setFiles(logo);
  await v.locator(".pf-editobj.is-added.is-image").first().waitFor({ timeout: 15000 });
  const ai = await v.locator(".pf-editobj.is-added.is-image").first().boundingBox();
  check("Thêm ảnh: giữ tỉ lệ 2:1", ai && Math.abs(ai.width / ai.height - 2) < 0.08, JSON.stringify(ai));
  await page.screenshot({ path: path.join(shots, "them-anh.png") });

  // Lưu bản sao và kiểm bằng poppler.
  await v.getByRole("button", { name: "Lưu bản sao" }).click();
  let target = null;
  for (let i = 0; i < 60 && !target; i++) {
    const f = readdirSync(out).find((n) => n.endsWith(".pdf"));
    if (f) target = path.join(out, f);
    else await page.waitForTimeout(500);
  }
  check("Đã lưu bản sao", !!target);
  if (target) {
    await page.waitForTimeout(800);
    const txt = execFileSync("pdftotext", [target, "-"]).toString();
    check("Bản sao: tìm được “Báo giá số 12 — Hà Nội”", txt.includes("Báo giá số 12 — Hà Nội"), txt.slice(0, 200));
    check("Bản sao: chữ cũ và dòng đã xóa không còn trong nội dung", !/Bao gia so 12|Dong can xoa/.test(txt));
    const imgs = execFileSync("pdfimages", ["-list", target]).toString().trim().split("\n").slice(2);
    const bbox = execFileSync("pdftotext", ["-bbox", target, "-"]).toString();
    const m = /xMin="([\d.]+)" yMin="([\d.]+)"[^>]*>Báo</.exec(bbox);
    check("Bản sao: chữ mới giữ vị trí dòng cũ (x≈40, đỉnh dòng≈ 300−240−cỡ)", m && Math.abs(Number(m[1]) - 40) < 1.5 && Math.abs(Number(m[2]) - 41) < 4, m ? `${m[1]},${m[2]}` : bbox.slice(0, 300));
    check("Bản sao: chữ thêm mới tìm được (pdftotext)", txt.includes("Ghi chú: Đã duyệt") && txt.includes("ngày 02/12/2026"), txt.slice(0, 300));
    check("Bản sao: 2 ảnh (ảnh gốc + ảnh thêm)", imgs.length === 2, imgs.join(" | "));
    const fonts = execFileSync("pdffonts", [target]).toString();
    check("Bản sao: phông chữ thêm mới được nhúng, có ToUnicode; không còn phông mồ côi", /JetBrainsMono\S*\s+CID TrueType\s+Identity-H\s+yes \w+\s+yes/.test(fonts) && fonts.match(/JetBrainsMono/g).length === 1, fonts);
    check("Bản sao: không dùng chú thích (Annots) để giả", !/\/Annots\s*\[\s*\d/.test(readFileSync(target, "latin1")));

    // Mở lại bản sao: nội dung đã thêm vẫn sửa được.
    await app.evaluate(({ BrowserWindow }, p) => BrowserWindow.getAllWindows()[0].webContents.send("taki:event", { type: "open-paths", paths: p }), [target]);
    const v2 = page.locator(`section.sh-view[aria-label="${path.basename(target)}"]`).nth(1);
    await v2.locator("canvas").first().waitFor({ timeout: 30000 });
    await v2.getByRole("button", { name: "Sửa nội dung" }).click();
    await v2.locator(".pf-editobj.is-added").first().waitFor({ timeout: 15000 });
    check("Mở lại bản sao: chữ + ảnh đã thêm sửa được", (await v2.locator(".pf-editobj.is-added.is-text").count()) === 1 && (await v2.locator(".pf-editobj.is-added.is-image").count()) === 1);
    await page.screenshot({ path: path.join(shots, "mo-lai.png") });
  }
} catch (e) {
  check("Luồng sửa PDF", false, String(e).slice(0, 400));
  await page.screenshot({ path: path.join(shots, "loi.png") }).catch(() => {});
}
check("Tệp gốc không bị thay đổi", sha(src) === before);
check("Không có lỗi JavaScript", errors.length === 0, errors.join(" | "));
// Tài liệu đang mở còn thay đổi chưa lưu (đã lưu bản sao) → hộp hỏi khi đóng: không chờ.
await Promise.race([app.close(), new Promise((r) => setTimeout(r, 5000))]);
app.process().kill();
console.log(failed ? `\n${failed} kiểm tra THẤT BẠI` : "\nSửa đối tượng PDF E2E đạt");
process.exit(failed ? 1 : 0);
