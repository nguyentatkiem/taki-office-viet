#!/usr/bin/env node
// E2E thao tác sâu từng trình biên tập: tạo mới → gõ tiếng Việt → lưu → đọc lại bằng LibreOffice/pdf-lib độc lập.
import { mkdtempSync, mkdirSync, existsSync, readFileSync, rmSync, writeFileSync, readdirSync } from "node:fs";
import { execFileSync } from "node:child_process";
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
const shots = path.join(root, "tests/e2e/.tmp/editors");
mkdirSync(shots, { recursive: true });
const userData = mkdtempSync(path.join(os.tmpdir(), "taki-ed-ud-"));
const docs = mkdtempSync(path.join(os.tmpdir(), "taki-ed-docs-"));
const saveDir = path.join(docs, "out");
mkdirSync(saveDir);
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
/** Chuyển tệp bằng LibreOffice (bộ đọc độc lập) và trả nội dung văn bản. */
function libre(file, to) {
  const outDir = mkdtempSync(path.join(os.tmpdir(), "taki-lo-"));
  execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${outDir}/profile`, "--convert-to", to, "--outdir", outDir, file], { stdio: "ignore", timeout: 120000 });
  const f = readdirSync(outDir).find((n) => !n.startsWith("profile"));
  const out = f ? path.join(outDir, f) : null;
  if (!out) return "";
  return to.startsWith("pdf") ? execFileSync("pdftotext", ["-layout", out, "-"]).toString() : readFileSync(out, "utf8");
}

const env = { ...process.env, TAKI_USER_DATA: userData, TAKI_MULTI_INSTANCE: "1", TAKI_E2E_SAVE_DIR: saveDir };
const app = await electron.launch({ executablePath: require("electron"), args: [root, "--no-sandbox", "--use-mock-keychain"], env });
const page = await app.firstWindow();
const errors = [];
page.on("pageerror", (e) => errors.push(e.message));
page.on("console", (m) => m.type() === "error" && errors.push(m.text()));
const menu = (c) => app.evaluate(({ BrowserWindow }, cmd) => BrowserWindow.getAllWindows()[0].webContents.send("taki:event", { type: "menu", command: cmd }), c);
const openPaths = (p) => app.evaluate(({ BrowserWindow }, ps) => BrowserWindow.getAllWindows()[0].webContents.send("taki:event", { type: "open-paths", paths: ps }), p);
const activeView = () => page.locator("section.sh-view:not([hidden])");
const dirty = async () => (await page.locator(".sh-tab.is-active .sh-dirty").count()) === 1;
async function saveAs(name) {
  await menu("save");
  await page.waitForTimeout(400);
  // Hộp thoại cảnh báo trước khi lưu (nếu có) → Vẫn lưu
  const goOn = page.locator(".tk-modal button", { hasText: "Vẫn lưu" });
  if (await goOn.count()) await goOn.click();
  await page.waitForTimeout(1500);
  return path.join(saveDir, name);
}

try {
  await page.waitForSelector(".hm-cards", { timeout: 20000 });

  // ---------- WORD ----------
  await page.locator(".hm-card", { hasText: "Tài liệu văn bản" }).click();
  const pm = activeView().locator(".ProseMirror");
  await pm.waitFor({ timeout: 15000 });
  check("Tài liệu mới chưa bị đánh dấu thay đổi", !(await dirty()));
  await pm.click();
  await page.keyboard.type("Biên bản cuộc họp dự án");
  await page.keyboard.press("Enter");
  await page.keyboard.press("ControlOrMeta+b");
  await page.keyboard.type("Thời gian:");
  await page.keyboard.press("ControlOrMeta+b");
  await page.keyboard.type(" 09:30, ngày 15/01/2026 — Đà Nẵng.");
  check("Gõ trong Word → có thay đổi chưa lưu", await dirty());
  const bold = await pm.locator("strong").count();
  check("Ctrl+B tạo chữ đậm", bold >= 1);
  // Undo/redo
  await page.waitForTimeout(800); // tách nhóm hoàn tác như người gõ thật
  await page.keyboard.type(" XÓA");
  await page.keyboard.press("ControlOrMeta+z");
  const afterUndo = await pm.innerText();
  check("Ctrl+Z chỉ hoàn tác cụm vừa gõ", !afterUndo.includes("XÓA") && afterUndo.includes("Đà Nẵng"), JSON.stringify(afterUndo.slice(-30)));
  const docxOut = await saveAs("Văn bản mới.docx");
  check("Lưu DOCX mới qua Lưu thành", existsSync(docxOut));
  check("Sau khi lưu không còn dấu chưa lưu (Word)", !(await dirty()));
  if (hasSoffice && existsSync(docxOut)) {
    const txt = libre(docxOut, "txt:Text (encoded):UTF8");
    check("LibreOffice đọc DOCX: đủ chữ tiếng Việt", txt.includes("Biên bản cuộc họp dự án") && txt.includes("Đà Nẵng"), JSON.stringify(txt.slice(0, 80)));
  }
  await page.screenshot({ path: path.join(shots, "word.png") });

  // ---------- EXCEL ----------
  await page.locator(".sh-tab-home").click();
  await page.locator(".hm-card", { hasText: "Bảng tính" }).click();
  const grid = activeView().locator(".xs-scroller");
  await grid.waitFor({ timeout: 15000 });
  const sink = activeView().locator("textarea.xs-editor");
  await sink.focus();
  for (const v of ["1.250.000", "300000", "00027", "=SUM(A1:A2)", "15/01/2026", "Hà Nội"]) {
    await page.keyboard.type(v);
    await page.keyboard.press("Enter");
  }
  await page.waitForTimeout(300);
  check("Gõ trong Excel → có thay đổi chưa lưu", await dirty());
  await page.keyboard.press(KEY.docStart);
  await page.waitForTimeout(200);
  const status = await page.locator(".sh-status").innerText();
  const xlsxOut = await saveAs("Bảng tính mới.xlsx");
  check("Lưu XLSX mới", existsSync(xlsxOut));
  if (hasSoffice && existsSync(xlsxOut)) {
    const csv = libre(xlsxOut, 'csv:Text - txt - csv (StarCalc):44,34,76,1,,0,false,true,false,false,false');
    const rows = csv.trim().split(/\r?\n/);
    check("LibreOffice: số 1.250.000 lưu là số", /^1250000$|^"?1,?250,?000"?$|1250000/.test(rows[0]), rows[0]);
    check("LibreOffice: công thức SUM = 1.550.000", rows[3]?.includes("1550000") || rows[3]?.includes("1,550,000"), rows[3]);
    check("LibreOffice: mã 00027 giữ số 0", rows[2]?.includes("00027"), rows[2]);
    check("LibreOffice: ngày 15/01/2026 đúng ngày", /2026|46037/.test(rows[4] ?? "") && /15|46037/.test(rows[4] ?? ""), rows[4]);
    check("LibreOffice: chữ tiếng Việt", rows[5]?.includes("Hà Nội"), rows[5]);
  }
  void status;
  await page.screenshot({ path: path.join(shots, "excel.png") });

  // ---------- POWERPOINT ----------
  await page.locator(".sh-tab-home").click();
  await page.locator(".hm-card", { hasText: "Trình chiếu" }).click();
  const slide = activeView().locator(".ps-stage .ps-slide").first();
  await slide.waitFor({ timeout: 15000 });
  check("Trình chiếu mới chưa bị đánh dấu thay đổi", !(await dirty()));
  // Nhấp đúp vào ô tiêu đề và gõ
  const titleHint = activeView().locator(".ps-placeholder", { hasText: "thêm tiêu đề" });
  check("Ô tiêu đề có lời nhắc riêng", (await titleHint.count()) === 1);
  await titleHint.dblclick({ force: true });
  await page.waitForTimeout(200);
  await page.keyboard.type("Báo cáo quý I/2026");
  await page.keyboard.press("Escape");
  await page.waitForTimeout(200);
  // Thêm hộp văn bản: tự vào chế độ sửa, gõ ngay
  await activeView().locator(".ps-ribbon button", { hasText: "Văn bản" }).first().click();
  await page.waitForTimeout(300);
  await page.keyboard.type("Doanh thu quý I tăng 15%");
  await page.keyboard.press("Escape");
  await page.waitForTimeout(300);
  const overlaps = await page.evaluate(() => {
    const els = [...document.querySelectorAll("section.sh-view:not([hidden]) .ps-stage .ps-shape")].map((e) => e.getBoundingClientRect());
    let n = 0;
    for (let a = 0; a < els.length; a++) for (let b = a + 1; b < els.length; b++) if (els[a].left < els[b].right && els[a].right > els[b].left && els[a].top < els[b].bottom && els[a].bottom > els[b].top) n++;
    return n;
  });
  check("Hộp văn bản mới không đè lên tiêu đề/phụ đề", overlaps === 0, `chồng lấn: ${overlaps}`);
  check("Thêm/sửa chữ trong slide → có thay đổi", await dirty());
  const pptxOut = await saveAs("Trình chiếu mới.pptx");
  check("Lưu PPTX mới", existsSync(pptxOut));
  if (hasSoffice && existsSync(pptxOut)) {
    const txt = libre(pptxOut, "pdf");
    check("LibreOffice đọc PPTX: có tiêu đề và hộp chữ vừa gõ", txt.includes("Doanh thu quý I tăng 15%") && txt.includes("Báo cáo quý I/2026"), JSON.stringify(txt.trim().slice(0, 120)));
  }
  await page.screenshot({ path: path.join(shots, "slides.png") });
  // Trình chiếu
  await menu("noop");

  // ---------- HTML ----------
  await page.locator(".sh-tab-home").click();
  await page.locator(".hm-card", { hasText: "Trang web HTML" }).click();
  const cm = activeView().locator(".cm-content").first();
  await cm.waitFor({ timeout: 15000 });
  check("HTML mới chưa bị đánh dấu thay đổi", !(await dirty()));
  await cm.click();
  await page.keyboard.press(KEY.docEnd);
  await page.keyboard.type("<!-- ghi chú: Trang chủ công ty -->");
  check("Gõ trong HTML → thay đổi", await dirty());
  const htmlOut = await saveAs("Trang mới.html");
  check("Lưu HTML giữ nội dung gõ", existsSync(htmlOut) && readFileSync(htmlOut, "utf8").includes("ghi chú: Trang chủ công ty"));

  // ---------- PDF ----------
  const { PDFDocument, StandardFonts, degrees } = require("pdf-lib");
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  for (let i = 1; i <= 4; i++) pdf.addPage([595, 842]).drawText(`Page ${i}`, { x: 60, y: 760, size: 28, font });
  const pdfIn = path.join(docs, "Tài liệu 4 trang.pdf");
  writeFileSync(pdfIn, await pdf.save());
  await openPaths([pdfIn]);
  const pdfView = page.locator('section.sh-view[aria-label="Tài liệu 4 trang.pdf"]');
  await pdfView.locator("canvas").first().waitFor({ timeout: 20000 });
  check("PDF mở chưa bị đánh dấu thay đổi", !(await dirty()));
  await pdfView.locator("button", { hasText: "Tổ chức trang" }).first().click();
  await page.waitForTimeout(800);
  const cards = pdfView.locator(".pf-org-grid > *");
  check("Tổ chức trang hiện 4 trang", (await cards.count()) === 4, String(await cards.count()));
  await cards.nth(1).click();
  await pdfView.locator("button", { hasText: "Xoay phải" }).first().click();
  await page.waitForTimeout(800);
  check("Xoay trang → có thay đổi", await dirty());
  await page.screenshot({ path: path.join(shots, "pdf-organizer.png") });
  await menu("save-copy");
  await page.waitForTimeout(400);
  const goCopy = page.locator(".tk-modal button", { hasText: "Lưu bản sao" });
  if (await goCopy.count()) await goCopy.first().click();
  await page.waitForTimeout(1500);
  const pdfCopy = path.join(saveDir, "Tài liệu 4 trang.pdf");
  if (existsSync(pdfCopy)) {
    const re = await PDFDocument.load(readFileSync(pdfCopy));
    const rots = re.getPages().map((p) => p.getRotation().angle);
    check("Bản sao PDF: chỉ trang 2 xoay 90°", JSON.stringify(rots) === "[0,90,0,0]", JSON.stringify(rots));
    const orig = await PDFDocument.load(readFileSync(pdfIn));
    check("PDF gốc không đổi", orig.getPages().every((p) => p.getRotation().angle === 0));
  } else check("Lưu bản sao PDF", false);
  void degrees;

  // ---------- Bảng lệnh (CORE-12) ----------
  await page.keyboard.press("Alt+q");
  const pal = page.locator(".cp");
  check("Alt+Q mở bảng lệnh", await pal.waitFor({ timeout: 5000 }).then(() => true, () => false));
  await page.keyboard.type("luu ban sao");
  check("Tìm lệnh không dấu", (await pal.locator(".cp-item", { hasText: "Lưu bản sao" }).count()) >= 1);
  await page.keyboard.press("Escape");
  check("Esc đóng bảng lệnh", (await pal.count()) === 0);

  // ---------- Lịch sử phiên bản (CORE-12) ----------
  await page.locator(".sh-tab", { hasText: "Trang mới.html" }).click();
  const cm2 = activeView().locator(".cm-content").first();
  await cm2.click();
  await page.keyboard.press(KEY.docEnd);
  await page.keyboard.type("<!-- lần sửa thứ hai -->");
  await menu("save");
  await page.waitForTimeout(1200);
  await menu("history");
  const hist = page.locator(".tk-modal", { hasText: "Lịch sử phiên bản" });
  await hist.waitFor({ timeout: 5000 }).catch(() => undefined);
  check("Lịch sử có bản trước lần lưu", (await hist.locator(".hi-item").count()) >= 1);
  await hist.locator("button", { hasText: "Mở thành bản sao" }).first().click().catch(() => undefined);
  await page.waitForTimeout(1500);
  check("Mở phiên bản cũ thành tab mới", (await page.locator(".sh-tab", { hasText: "phiên bản" }).count()) === 1);

  // ---------- Theme tối ----------
  await page.locator(".sh-tab-home").click();
  await page.locator(".hm-nav", { hasText: "Cài đặt" }).first().click();
  await page.locator(".st-seg button", { hasText: "Tối" }).click();
  await page.waitForTimeout(400);
  const bg = await page.evaluate(() => getComputedStyle(document.body).backgroundColor);
  check("Chế độ tối đổi nền", bg !== "rgb(246, 246, 243)", bg);
  await page.locator(".hm-nav", { hasText: "Trang chủ" }).click();
  await page.screenshot({ path: path.join(shots, "dark-home.png") });
  await page.locator(".sh-tab", { hasText: "Văn bản mới" }).click();
  await page.waitForTimeout(400);
  await page.screenshot({ path: path.join(shots, "dark-word.png") });
  await page.locator(".sh-tab", { hasText: "Bảng tính mới" }).click();
  await page.waitForTimeout(400);
  await page.screenshot({ path: path.join(shots, "dark-excel.png") });

  // ---------- Khung hẹp (thu nhỏ cửa sổ) ----------
  await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].setSize(800, 600));
  await page.waitForTimeout(600);
  const overflow = await page.evaluate(() => document.documentElement.scrollWidth > window.innerWidth + 2);
  check("Cửa sổ 800×600 không cuộn ngang toàn trang", !overflow);
  await page.screenshot({ path: path.join(shots, "narrow.png") });

  const real = errors.filter((e) => !/Autofill|DevTools|net::ERR|favicon/i.test(e));
  check("Không có lỗi JavaScript trong renderer", real.length === 0, real.slice(0, 5).join(" | "));
} catch (e) {
  console.error(e);
  failed++;
  await page.screenshot({ path: path.join(shots, "99-loi.png") }).catch(() => undefined);
} finally {
  try {
    app.process().kill("SIGKILL");
  } catch {}
  await new Promise((r) => setTimeout(r, 1000));
  rmSync(userData, { recursive: true, force: true, maxRetries: 5, retryDelay: 300 });
  if (!process.env.KEEP) rmSync(docs, { recursive: true, force: true });
  else console.log("docs:", docs);
}
console.log(failed ? `\n${failed} kiểm tra thất bại` : "\nĐạt toàn bộ");
process.exit(failed ? 1 : 0);
