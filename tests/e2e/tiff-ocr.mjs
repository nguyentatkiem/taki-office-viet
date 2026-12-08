#!/usr/bin/env node
// E2E PDF-05 · TIFF fax nhiều trang → PDF → OCR có chỉnh nghiêng, trên ứng dụng thật:
// TIFF 2 trang CCITT G4 1 bit (trang 1 thẳng, trang 2 nghiêng 7°) mở trực tiếp → PDF 2 trang chưa đặt tên →
// OCR toàn bộ với “Chỉnh nghiêng” (bật sẵn) + “Làm thẳng trang trong bản sao” → Lưu PDF tìm kiếm được.
// Kiểm bằng trình đọc ngoài (pdftotext, pdfimages); TIFF gốc không đổi.
// Phần 2: TIFF JPEG kiểu mới (nén 7) và TIFF PlanarConfiguration 2 (ImageMagick) → PDF → OCR → PDF tìm kiếm được.
// Chạy: npm run build:all && xvfb-run -a node tests/e2e/tiff-ocr.mjs   (cần python3 + Pillow có libtiff)
import { createHash } from "node:crypto";
import { execFileSync } from "node:child_process";
import { mkdirSync, mkdtempSync, readFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { createRequire } from "node:module";

process.env.TAKI_E2E_GRANT_ALL ??= "1";

const require = createRequire(import.meta.url);
const { _electron: electron } = require("playwright");
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const shots = path.join(root, "tests/e2e/.tmp/tiff-ocr");
mkdirSync(shots, { recursive: true });
const work = mkdtempSync(path.join(os.tmpdir(), "taki-tiffocr-"));
const docs = path.join(work, "Bản fax");
const out = path.join(work, "out");
mkdirSync(docs);
mkdirSync(out);
let failed = 0;
const check = (name, cond, extra = "") => {
  console.log(`${cond ? "PASS" : "FAIL"}  ${name}${extra ? " — " + extra : ""}`);
  if (!cond) failed++;
};
const sha = (f) => createHash("sha256").update(readFileSync(f)).digest("hex");

// Ảnh chữ tiếng Việt hư cấu (fixture của pdf-ops) → fax G4 hai trang; trang 2 nghiêng 7°.
const tif = path.join(docs, "Biên bản fax.tif");
execFileSync("python3", [
  "-c",
  `
import sys
from PIL import Image
src = Image.open(sys.argv[1]).convert("L")
src = src.resize((src.width * 2, src.height * 2), Image.LANCZOS)
pad = Image.new("L", (src.width + 400, src.height + 600), 255)
pad.paste(src, (200, 200))
p1 = pad.point(lambda v: 255 if v > 150 else 0).convert("1")
p2 = pad.rotate(7, resample=Image.BICUBIC, expand=False, fillcolor=255).point(lambda v: 255 if v > 150 else 0).convert("1")
p1.save(sys.argv[2], format="TIFF", compression="group4", dpi=(200, 200), save_all=True, append_images=[p2])
`,
  path.join(root, "packages/pdf-ops/test/fixtures/ocr-vi.png"),
  tif,
]);
const before = sha(tif);

const env = { ...process.env, TAKI_USER_DATA: path.join(work, "ud"), TAKI_MULTI_INSTANCE: "1", TAKI_E2E_SAVE_DIR: out };
const app = await electron.launch({ executablePath: require("electron"), args: [root, "--no-sandbox", "--use-mock-keychain"], env });
const page = await app.firstWindow();
const errors = [];
page.on("pageerror", (e) => errors.push(e.message));
await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].setContentSize(1440, 900));
await page.waitForSelector(".sh-status", { timeout: 30000 });

const cls = await page.evaluate((p) => window.taki.classify(p), [tif]);
check("Phân loại: TIFF là ảnh “Cần chuyển đổi” (mở thành PDF)", cls[0].sniff.status === "needsConversion" && cls[0].sniff.reasonKey === "sniff.image", JSON.stringify(cls[0].sniff));

await app.evaluate(({ BrowserWindow }, p) => BrowserWindow.getAllWindows()[0].webContents.send("taki:event", { type: "open-paths", paths: p }), [tif]);
const v = page.locator('section.sh-view[aria-label$=".pdf"]').first();
try {
  await v.locator("canvas").first().waitFor({ timeout: 60000 });
  const status = await page.locator(".sh-status").innerText();
  check("TIFF 2 trang mở thành PDF 2 trang", /\/\s*2\b|2 trang/.test(status) || (await v.locator(".pf-thumb, [data-page]").count()) >= 2, status.replace(/\s+/g, " ").slice(0, 160));
  await page.screenshot({ path: path.join(shots, "tiff-thanh-pdf.png") });

  await v.locator("button", { hasText: "OCR" }).first().click();
  await v.getByLabel("Phạm vi trang").selectOption("all");
  await v.getByLabel("Định dạng đầu ra").selectOption("pdf");
  check("“Chỉnh nghiêng” bật sẵn", await v.getByLabel(/Chỉnh nghiêng/).isChecked());
  await v.getByLabel("Làm thẳng trang trong bản sao").check();
  await v.locator("button.tk-btn-primary", { hasText: /Nhận dạng/ }).first().click();
  await page.locator(".sh-status", { hasText: "2 trang đã nhận dạng" }).waitFor({ timeout: 300000 });
  const toast = await page.locator(".sh-toasts").innerText().catch(() => "");
  check("Báo trang nghiêng đã được chỉnh thẳng", /1 trang nghiêng đã được chỉnh thẳng/.test(toast), toast.replace(/\s+/g, " ").slice(0, 200));
  check("Nhãn “Chỉnh nghiêng (1 trang)”", /Chỉnh nghiêng \(1 trang\)/.test(await v.locator(".pf-ocr-check", { hasText: "Chỉnh nghiêng" }).first().innerText()));
  await page.screenshot({ path: path.join(shots, "ocr-chinh-nghieng.png") });

  await v.getByRole("button", { name: "Lưu PDF tìm kiếm được…" }).click();
  let target = null;
  for (let i = 0; i < 120 && !target; i++) {
    const f = require("node:fs").readdirSync(out).find((n) => n.endsWith(".pdf"));
    if (f) target = path.join(out, f);
    else await page.waitForTimeout(500);
  }
  check("Đã lưu PDF tìm kiếm được", !!target);
  if (target) {
    await page.waitForTimeout(1000);
    const all = execFileSync("pdftotext", ["-raw", target, "-"]).toString().split("\f").map((t) => t.replace(/\s+/g, " "));
    check("Trang 1 (thẳng) tìm được “Cộng hòa Xã hội Chủ nghĩa Việt Nam”", /Cộng hòa Xã hội Chủ nghĩa Việt Nam/.test(all[0]), all[0].slice(0, 120));
    check("Trang 2 (nghiêng 7°) tìm được “Cộng hòa Xã hội Chủ nghĩa Việt Nam”", /Cộng hòa Xã hội Chủ nghĩa Việt Nam/.test(all[1] ?? ""), (all[1] ?? "").slice(0, 120));
    check("Trang 2: “Độc lập”", /Độc lập/.test(all[1] ?? ""));
    const imgs = execFileSync("pdfimages", ["-list", target]).toString().trim().split("\n").slice(2);
    check("Bản sao: trang 2 thay bằng ảnh đã làm thẳng (JPEG), trang 1 giữ ảnh fax 1 bit", imgs.length === 2 && /gray\s+1\s+1\s/.test(imgs[0]) && /jpeg/.test(imgs[1]), imgs.join(" | "));
  }
} catch (e) {
  check("Luồng TIFF → PDF → OCR", false, String(e).slice(0, 300));
  await page.screenshot({ path: path.join(shots, "loi.png") }).catch(() => {});
}

// Phần 2: TIFF nén JPEG kiểu mới (nén 7, YCbCr) và TIFF PlanarConfiguration 2 → PDF → OCR.
const jtif = path.join(docs, "Ảnh chụp JPEG.tif");
const ptif = path.join(docs, "Scan tách mặt phẳng.tif");
execFileSync("python3", [
  "-c",
  `
import sys
from PIL import Image
src = Image.open(sys.argv[1]).convert("RGB")
src = src.resize((src.width * 2, src.height * 2), Image.LANCZOS)
pad = Image.new("RGB", (src.width + 400, src.height + 400), (255, 255, 255))
pad.paste(src, (200, 200))
pad.save(sys.argv[2], format="TIFF", compression="jpeg", quality=92, dpi=(200, 200))
pad.save(sys.argv[3] + ".png")
`,
  path.join(root, "packages/pdf-ops/test/fixtures/ocr-vi.png"),
  jtif,
  ptif,
]);
let havePlanar = true;
try {
  execFileSync("convert", [ptif + ".png", "-type", "TrueColor", "-interlace", "plane", "-define", "tiff:predictor=2", "-compress", "LZW", "-density", "200", "-units", "PixelsPerInch", ptif]);
} catch {
  havePlanar = false;
}
const ocrSave = async (label, file) => {
  const tabs0 = await page.locator(".sh-tab").count();
  await app.evaluate(({ BrowserWindow }, p) => BrowserWindow.getAllWindows()[0].webContents.send("taki:event", { type: "open-paths", paths: p }), [file]);
  await page.waitForFunction((n) => document.querySelectorAll(".sh-tab").length > n, tabs0, { timeout: 60000 });
  const vv = page.locator('section.sh-view[aria-label$=".pdf"]').last();
  await vv.locator("canvas").first().waitFor({ timeout: 60000 });
  check(`${label}: mở thành PDF`, true);
  await page.screenshot({ path: path.join(shots, `${label.replace(/\W+/g, "-")}.png`) });
  await vv.locator("button", { hasText: "OCR" }).first().click();
  await vv.getByLabel("Định dạng đầu ra").selectOption("pdf");
  await vv.locator("button.tk-btn-primary", { hasText: /Nhận dạng/ }).first().click();
  await vv.getByRole("button", { name: "Lưu PDF tìm kiếm được…" }).waitFor({ timeout: 300000 });
  await page.waitForFunction(() => !document.querySelector(".pf-ocr-progress"), null, { timeout: 300000 }).catch(() => {});
  const fs = require("node:fs");
  const before2 = new Set(fs.readdirSync(out));
  await vv.getByRole("button", { name: "Lưu PDF tìm kiếm được…" }).click();
  let t = null;
  for (let i = 0; i < 120 && !t; i++) {
    const f = fs.readdirSync(out).find((n) => n.endsWith(".pdf") && !before2.has(n));
    if (f) t = path.join(out, f);
    else await page.waitForTimeout(500);
  }
  if (!t) return check(`${label}: lưu PDF tìm kiếm được`, false);
  await page.waitForTimeout(800);
  const txt = execFileSync("pdftotext", ["-raw", t, "-"]).toString().replace(/\s+/g, " ");
  check(`${label}: OCR tìm được “Cộng hòa Xã hội Chủ nghĩa Việt Nam”`, /Cộng hòa Xã hội Chủ nghĩa Việt Nam/.test(txt), txt.slice(0, 160));
};
try {
  await ocrSave("TIFF JPEG (nén 7)", jtif);
  if (havePlanar) await ocrSave("TIFF PlanarConfiguration 2", ptif);
  else console.log("BỎ QUA  TIFF PlanarConfiguration 2 — không có ImageMagick");
} catch (e) {
  check("Luồng TIFF JPEG / tách mặt phẳng", false, String(e).slice(0, 300));
  await page.screenshot({ path: path.join(shots, "loi-2.png") }).catch(() => {});
}
check("TIFF gốc không bị thay đổi", sha(tif) === before);
check("Không có lỗi JavaScript", errors.length === 0, errors.join(" | "));
await app.close();
console.log(failed ? `\n${failed} kiểm tra THẤT BẠI` : "\nTIFF → PDF → OCR chỉnh nghiêng E2E đạt");
process.exit(failed ? 1 : 0);
