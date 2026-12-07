#!/usr/bin/env node
// Đo thời gian mở tệp lớn (NFR-02) trên app thật. Môi trường CI/container — chỉ mang tính tham khảo.
import { mkdtempSync, writeFileSync, rmSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { createRequire } from "node:module";

// Kiểm thử gửi đường dẫn trực tiếp (không qua hộp thoại Mở): bật móc cấp quyền — chỉ có tác dụng ở bản chưa đóng gói.
process.env.TAKI_E2E_GRANT_ALL ??= "1";
const require = createRequire(import.meta.url);
const { _electron: electron } = require("playwright");
const ExcelJS = require("exceljs");
const { PDFDocument, StandardFonts } = require("pdf-lib");
const { Document, Packer, Paragraph, HeadingLevel } = require("docx");
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const dir = mkdtempSync(path.join(os.tmpdir(), "taki-perf-"));
const ud = mkdtempSync(path.join(os.tmpdir(), "taki-perf-ud-"));

const wb = new ExcelJS.Workbook();
const ws = wb.addWorksheet("Dữ liệu");
for (let r = 1; r <= 10000; r++) ws.addRow(Array.from({ length: 20 }, (_, c) => (c === 0 ? `SP${String(r).padStart(5, "0")}` : r * c)));
ws.getCell("V1").value = { formula: "SUM(B1:B10000)" };
writeFileSync(path.join(dir, "lon.xlsx"), Buffer.from(await wb.xlsx.writeBuffer()));
const pdf = await PDFDocument.create();
const f = await pdf.embedFont(StandardFonts.Helvetica);
for (let i = 1; i <= 100; i++) pdf.addPage([595, 842]).drawText(`Trang ${i}`, { x: 60, y: 760, size: 24, font: f });
writeFileSync(path.join(dir, "lon.pdf"), await pdf.save());
const paras = [];
for (let i = 0; i < 30 * 12; i++) paras.push(new Paragraph(i % 12 === 0 ? { text: `Mục ${i / 12 + 1}`, heading: HeadingLevel.HEADING_1 } : { text: "Đoạn văn mẫu tiếng Việt có dấu đầy đủ để đo hiệu năng hiển thị và soạn thảo trang. ".repeat(4) }));
writeFileSync(path.join(dir, "lon.docx"), await Packer.toBuffer(new Document({ sections: [{ children: paras }] })));

const app = await electron.launch({ executablePath: require("electron"), args: [root, "--no-sandbox", "--use-mock-keychain"], env: { ...process.env, TAKI_USER_DATA: ud, TAKI_MULTI_INSTANCE: "1" } });
const t0 = Date.now();
const page = await app.firstWindow();
await page.waitForSelector(".hm-cards");
console.log(`Home khởi động: ${Date.now() - t0} ms`);
const open = (p) => app.evaluate(({ BrowserWindow }, x) => BrowserWindow.getAllWindows()[0].webContents.send("taki:event", { type: "open-paths", paths: [x] }), p);
for (const [name, sel] of [["lon.xlsx", ".xs-scroller"], ["lon.pdf", "canvas"], ["lon.docx", ".ProseMirror"]]) {
  const s = Date.now();
  await open(path.join(dir, name));
  await page.locator(`section.sh-view[aria-label="${name}"] ${sel}`).first().waitFor({ timeout: 60000 });
  console.log(`Mở ${name}: ${Date.now() - s} ms`);
}
// Độ trễ gõ trong Word
await page.locator('section.sh-view[aria-label="lon.docx"] .ProseMirror').click();
const lat = [];
for (let i = 0; i < 20; i++) {
  const s = Date.now();
  await page.keyboard.type("a");
  await page.evaluate(() => new Promise((r) => requestAnimationFrame(() => r(null))));
  lat.push(Date.now() - s);
}
lat.sort((a, b) => a - b);
console.log(`Gõ Word 30 trang: p50 ${lat[10]} ms · p95 ${lat[18]} ms`);
try { app.process().kill("SIGKILL"); } catch {}
await new Promise((r) => setTimeout(r, 800));
rmSync(dir, { recursive: true, force: true });
rmSync(ud, { recursive: true, force: true, maxRetries: 5 });
