#!/usr/bin/env node
// E2E PDF-05 · Mở ảnh thành PDF và OCR tự nhận hướng trang, trên ứng dụng thật:
// 4 ảnh (PNG thẳng, PNG scan nằm ngang không có thông tin xoay, WebP, JPEG điện thoại có EXIF hướng 6) mở cùng lúc
// → một PDF 4 trang chưa đặt tên → OCR toàn bộ, tự dò hướng → Lưu PDF tìm kiếm được, “Tự xoay trang theo chữ”.
// Kiểm bằng trình đọc ngoài (pdftotext) + pdf-lib; ảnh gốc không đổi; TIFF hỏng/BigTIFF bị từ chối có lý do.
// Chạy: npm run build:all && xvfb-run -a node tests/e2e/ocr-image.mjs   (cần LibreOffice để dựng ảnh chữ)
import { createHash } from "node:crypto";
import zlib from "node:zlib";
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
const { createCanvas, loadImage } = require("@napi-rs/canvas");
const { PDFDocument } = require("pdf-lib");
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const shots = path.join(root, "tests/e2e/.tmp/ocr-image");
mkdirSync(shots, { recursive: true });
const work = mkdtempSync(path.join(os.tmpdir(), "taki-ocrimg-"));
const docs = path.join(work, "Ảnh chụp");
const out = path.join(work, "out");
mkdirSync(docs);
mkdirSync(out);
let failed = 0;
const check = (name, cond, extra = "") => {
  console.log(`${cond ? "PASS" : "FAIL"}  ${name}${extra ? " — " + extra : ""}`);
  if (!cond) failed++;
};
const sha = (f) => createHash("sha256").update(readFileSync(f)).digest("hex");

// Ảnh chữ tiếng Việt dựng bằng LibreOffice (dữ liệu hư cấu).
const { Document, Packer, Paragraph, TextRun } = require("docx");
const d = new Document({ sections: [{ children: ["CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", "Độc lập - Tự do - Hạnh phúc", "Biên bản họp tổ công tác"].map((t) => new Paragraph({ children: [new TextRun({ text: t, size: 40, font: "Times New Roman" })] })) }] });
writeFileSync(path.join(work, "scan.docx"), await Packer.toBuffer(d));
execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${work}/lo`, "--convert-to", "png", "--outdir", work, path.join(work, "scan.docx")], { stdio: "ignore", timeout: 120000 });
const pngName = readdirSync(work).find((n) => n.endsWith(".png"));
if (!pngName) throw new Error("Không dựng được ảnh (cần LibreOffice)");
const base = await loadImage(readFileSync(path.join(work, pngName)));
const rot = (deg) => {
  const swap = deg % 180 !== 0;
  const c = createCanvas(swap ? base.height : base.width, swap ? base.width : base.height);
  const g = c.getContext("2d");
  g.fillStyle = "#fff";
  g.fillRect(0, 0, c.width, c.height);
  g.translate(c.width / 2, c.height / 2);
  g.rotate((deg * Math.PI) / 180);
  g.drawImage(base, -base.width / 2, -base.height / 2);
  return c;
};
/** Chèn APP1 EXIF chỉ có thẻ hướng (Orientation) vào JPEG. */
const withOrientation = (jpeg, o) => {
  const tiff = Buffer.alloc(8 + 2 + 12 + 4);
  tiff.write("MM", 0, "ascii");
  tiff.writeUInt16BE(42, 2);
  tiff.writeUInt32BE(8, 4);
  tiff.writeUInt16BE(1, 8);
  tiff.writeUInt16BE(0x0112, 10);
  tiff.writeUInt16BE(3, 12);
  tiff.writeUInt32BE(1, 14);
  tiff.writeUInt16BE(o, 18);
  const payload = Buffer.concat([Buffer.from("Exif\0\0", "binary"), tiff]);
  const seg = Buffer.alloc(4);
  seg.writeUInt16BE(0xffe1, 0);
  seg.writeUInt16BE(payload.length + 2, 2);
  return Buffer.concat([jpeg.subarray(0, 2), seg, payload, jpeg.subarray(2)]);
};
const files = {
  a: path.join(docs, "Trang 1.png"),
  b: path.join(docs, "Trang 2 nằm ngang.png"),
  c: path.join(docs, "Trang 3.webp"),
  d: path.join(docs, "Trang 4 điện thoại.jpg"),
  tif: path.join(docs, "Bản scan cũ.tif"),
  big: path.join(docs, "Bản scan BigTIFF.tif"),
};
writeFileSync(files.a, await rot(0).encode("png"));
writeFileSync(files.b, await rot(90).encode("png")); // máy scan lưu ảnh nằm ngang, không có thông tin xoay
writeFileSync(files.c, await rot(0).encode("webp"));
// Điện thoại lưu điểm ảnh xoay 270° và ghi EXIF hướng 6 (hiển thị = xoay 90° theo chiều kim đồng hồ → đứng thẳng).
writeFileSync(files.d, withOrientation(Buffer.from(await rot(270).encode("jpeg", 92)), 6));
writeFileSync(files.tif, Buffer.from([0x49, 0x49, 42, 0, 8, 0, 0, 0, 0, 0]));
writeFileSync(files.big, Buffer.from([0x49, 0x49, 43, 0, 8, 0, 0, 0, 16, 0, 0, 0, 0, 0, 0, 0]));
const before = Object.fromEntries(Object.entries(files).map(([k, f]) => [k, sha(f)]));

const env = { ...process.env, TAKI_USER_DATA: path.join(work, "ud"), TAKI_MULTI_INSTANCE: "1", TAKI_E2E_SAVE_DIR: out };
const app = await electron.launch({ executablePath: require("electron"), args: [root, "--no-sandbox", "--use-mock-keychain"], env });
const page = await app.firstWindow();
const errors = [];
page.on("pageerror", (e) => errors.push(e.message));
await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].setContentSize(1440, 900));
await page.waitForSelector(".sh-status", { timeout: 30000 });
const open = (paths) => app.evaluate(({ BrowserWindow }, p) => BrowserWindow.getAllWindows()[0].webContents.send("taki:event", { type: "open-paths", paths: p }), paths);

// Phân loại: ảnh “Cần chuyển đổi”; TIFF hỏng / BigTIFF bị từ chối có lý do (TIFF thường: xem tiff-ocr.mjs).
const cls = await page.evaluate((p) => window.taki.classify(p), [files.a, files.c, files.tif, files.big]);
check("Phân loại: PNG/WebP là ảnh mở thành PDF", cls[0].sniff.status === "needsConversion" && cls[0].sniff.reasonKey === "sniff.image" && cls[1].sniff.status === "needsConversion");
check("Phân loại: TIFF hỏng → không đọc được; BigTIFF → kiểu TIFF chưa hỗ trợ", cls[2].sniff.status === "unsupported" && cls[2].sniff.reasonKey === "sniff.imageCorrupt" && cls[3].sniff.status === "unsupported" && cls[3].sniff.reasonKey === "sniff.imageTiff", JSON.stringify(cls.slice(2).map((c) => c.sniff.reasonKey)));

await open([files.a, files.b, files.c, files.d]);
// Nhiều tệp: hộp “Mở nhiều tệp” phân loại trước (ảnh = “Cần chuyển đổi”) rồi mới mở.
await page.getByRole("button", { name: "Mở 4 tệp" }).click({ timeout: 20000 });
const v = page.locator('section.sh-view[aria-label="Trang 1 (+3 ảnh).pdf"]');
try {
  await v.locator("canvas").first().waitFor({ timeout: 30000 });
  check("Bốn ảnh mở thành MỘT PDF chưa đặt tên", (await page.locator(".sh-tab", { hasText: ".pdf" }).count()) === 1);
  check("Dải thông báo chuyển đổi nêu tệp ảnh gốc giữ nguyên", ((await page.getByTestId("converted-banner").first().innerText()) ?? "").includes("tệp gốc không bị thay đổi"));
  await page.screenshot({ path: path.join(shots, "anh-thanh-pdf.png") });

  await v.locator("button", { hasText: "OCR" }).first().click();
  await v.getByLabel("Phạm vi trang").selectOption("all");
  await v.getByLabel("Định dạng đầu ra").selectOption("pdf");
  check("“Tự nhận hướng trang” bật sẵn", await v.getByLabel("Tự nhận hướng trang").isChecked());
  await v.getByLabel(/Tự xoay trang theo chữ/).check();
  await v.locator("button.tk-btn-primary", { hasText: /Nhận dạng/ }).first().click();
  await page.locator(".sh-status", { hasText: "4 trang đã nhận dạng" }).waitFor({ timeout: 300000 });
  const toast = await page.locator(".sh-toasts").innerText().catch(() => "");
  check("Báo trang nằm ngang đã được tự xoay để đọc", /1 trang nằm ngang\/ngược đã được tự xoay/.test(toast), toast.replace(/\s+/g, " ").slice(0, 200));
  await page.screenshot({ path: path.join(shots, "ocr-tu-xoay.png") });
  await v.getByRole("button", { name: "Lưu PDF tìm kiếm được…" }).click();
  const target = path.join(out, "Trang 1 (+3 ảnh)-tim-kiem-duoc.pdf");
  for (let i = 0; i < 120; i++) {
    try {
      readFileSync(target);
      break;
    } catch {
      await page.waitForTimeout(500);
    }
  }
  const saved = await PDFDocument.load(readFileSync(target));
  check("Bản sao đủ 4 trang", saved.getPageCount() === 4);
  const txt = execFileSync("pdftotext", ["-enc", "UTF-8", target, "-"]).toString("utf8").split("\f").map((t) => t.replace(/\s+/g, " "));
  const heading = /CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM/;
  check("Trang 1 (PNG) tìm kiếm được", heading.test(txt[0]), txt[0].slice(0, 60));
  check("Trang 2 (scan nằm ngang) được nhận đúng hướng, tìm kiếm được", heading.test(txt[1] ?? ""), (txt[1] ?? "").slice(0, 60));
  check("Trang 3 (WebP) tìm kiếm được", heading.test(txt[2] ?? ""), (txt[2] ?? "").slice(0, 60));
  check("Trang 4 (JPEG EXIF 6) hiển thị đứng và tìm kiếm được", heading.test(txt[3] ?? ""), (txt[3] ?? "").slice(0, 60));
  const p4 = saved.getPage(3).getSize();
  check("Trang 4 khổ đứng theo EXIF", p4.height > p4.width, JSON.stringify(p4));
  check("“Tự xoay trang theo chữ”: trang 2 được đặt /Rotate 270 trên bản sao", saved.getPage(1).getRotation().angle === 270, String(saved.getPage(1).getRotation().angle));
  check("Trang thẳng sẵn không bị xoay", [0, 2, 3].every((i) => saved.getPage(i).getRotation().angle === 0));
} catch (e) {
  const toasts = await page.locator(".sh-toasts").innerText().catch(() => "");
  check("Luồng ảnh → PDF → OCR", false, `${String(e.message).split("\n")[0]} · thông báo: ${toasts.replace(/\s+/g, " ").slice(0, 300)}`);
  await page.screenshot({ path: path.join(shots, "loi.png") }).catch(() => undefined);
}

// Ảnh thù địch: PNG động lớn (pdf-lib giải mã mọi khung) và GIF có khung 30.000 × 30.000 trong màn hình 1 × 1.
// Main phải luôn trả lời IPC (đọc/đặt ảnh chạy trong worker), ảnh động mở được khung đầu, GIF bị từ chối trước khi giải mã.
{
  const chunk = (type, data) => {
    const l = Buffer.alloc(4);
    l.writeUInt32BE(data.length);
    const td = Buffer.concat([Buffer.from(type), data]);
    const c = Buffer.alloc(4);
    c.writeUInt32BE(zlib.crc32(td) >>> 0);
    return Buffer.concat([l, td, c]);
  };
  const W = 3000, N = 25;
  const ih = Buffer.alloc(13);
  ih.writeUInt32BE(W);
  ih.writeUInt32BE(W, 4);
  ih[8] = 8;
  ih[9] = 6;
  const ac = Buffer.alloc(8);
  ac.writeUInt32BE(N + 1);
  const fctl = (seq) => {
    const d = Buffer.alloc(26);
    d.writeUInt32BE(seq);
    d.writeUInt32BE(W, 4);
    d.writeUInt32BE(W, 8);
    d.writeUInt16BE(1, 20);
    d.writeUInt16BE(10, 22);
    return chunk("fcTL", d);
  };
  const frame = zlib.deflateSync(Buffer.alloc((W * 4 + 1) * W));
  const parts = [Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), chunk("IHDR", ih), chunk("acTL", ac), fctl(0), chunk("IDAT", frame)];
  for (let i = 0, seq = 1; i < N; i++, seq += 2) {
    const sq = Buffer.alloc(4);
    sq.writeUInt32BE(seq + 1);
    parts.push(fctl(seq), chunk("fdAT", Buffer.concat([sq, frame])));
  }
  parts.push(chunk("IEND", Buffer.alloc(0)));
  const apng = path.join(docs, "Ảnh động.png");
  writeFileSync(apng, Buffer.concat(parts));
  const lsd = Buffer.alloc(7);
  lsd.writeUInt16LE(1);
  lsd.writeUInt16LE(1, 2);
  lsd[4] = 0x80;
  const id = Buffer.alloc(10);
  id[0] = 0x2c;
  id.writeUInt16LE(30000, 5);
  id.writeUInt16LE(30000, 7);
  const gifBomb = path.join(docs, "Ảnh GIF lạ.gif");
  writeFileSync(gifBomb, Buffer.concat([Buffer.from("GIF89a"), lsd, Buffer.from([0, 0, 0, 255, 255, 255]), id, Buffer.from([2, 2, 0x44, 0x01, 0, 0x3b])]));
  const measure = (p) =>
    page.evaluate(async (p) => {
      let maxLag = 0, stop = false;
      const pinger = (async () => {
        while (!stop) {
          const t = performance.now();
          await window.taki.info();
          maxLag = Math.max(maxLag, performance.now() - t);
          await new Promise((r) => setTimeout(r, 50));
        }
      })();
      const t0 = performance.now();
      const res = await window.taki.openPaths([p]);
      stop = true;
      await pinger;
      return { ms: Math.round(performance.now() - t0), maxLag: Math.round(maxLag), ok: res[0].ok, detail: res[0].ok ? null : res[0].error.detail };
    }, p);
  const ra = await measure(apng);
  check("PNG động 3000×3000×26 khung: mở được (khung đầu), Main vẫn trả lời", ra.ok && ra.maxLag < 500 && ra.ms < 30000, JSON.stringify(ra));
  const rg = await measure(gifBomb);
  check("GIF khung 30.000×30.000: bị từ chối trước khi giải mã, Main vẫn trả lời", !rg.ok && rg.detail === "sniff.imageTooLarge" && rg.maxLag < 500, JSON.stringify(rg));
}

// BigTIFF mở trực tiếp → thông báo lỗi có lý do, không mở tab.
await open([files.big]);
await page.waitForTimeout(1500);
const t2 = await page.locator(".sh-toasts").innerText().catch(() => "");
check("Mở BigTIFF: báo kiểu TIFF chưa hỗ trợ", /TIFF này chưa được hỗ trợ/.test(t2), t2.replace(/\s+/g, " ").slice(0, 200));
check("Ảnh gốc không bị thay đổi", Object.entries(files).every(([k, f]) => sha(f) === before[k]));
check("Không có lỗi JavaScript", errors.length === 0, errors.join(" | "));
await app.close();
console.log(failed ? `\n${failed} kiểm tra THẤT BẠI` : "\nẢnh → PDF và OCR tự nhận hướng E2E đạt");
process.exit(failed ? 1 : 0);
