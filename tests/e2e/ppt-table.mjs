#!/usr/bin/env node
// E2E sửa ô bảng PowerPoint trong ứng dụng thật: mở tệp có bảng → sửa ô, Tab sang ô kế, gộp ô, chèn hàng,
// hoàn tác → lưu đè → đọc lại bằng python-pptx/LibreOffice (bộ đọc độc lập); chèn bảng mới vào bản trình chiếu mới.
// Chạy: npm run build:all && xvfb-run -a node tests/e2e/ppt-table.mjs
import { execFileSync } from "node:child_process";
import { existsSync, mkdirSync, mkdtempSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { createRequire } from "node:module";

// Kiểm thử gửi đường dẫn trực tiếp (không qua hộp thoại Mở): bật móc cấp quyền — chỉ có tác dụng ở bản chưa đóng gói.
process.env.TAKI_E2E_GRANT_ALL ??= "1";

const require = createRequire(import.meta.url);
const { _electron: electron } = require("playwright");
const JSZip = require("jszip");
const PptxGenJS = require("pptxgenjs");
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const shots = path.join(root, "tests/e2e/.tmp/ppt-table");
mkdirSync(shots, { recursive: true });
const work = mkdtempSync(path.join(os.tmpdir(), "taki-ppt-table-"));
const saveDir = path.join(work, "out");
mkdirSync(saveDir);
let failed = 0;
const check = (name, cond, extra = "") => {
  console.log(`${cond ? "PASS" : "FAIL"}  ${name}${extra ? " — " + extra : ""}`);
  if (!cond) failed++;
};
const has = (cmd, args) => {
  try {
    execFileSync(cmd, args, { stdio: "ignore" });
    return true;
  } catch {
    return false;
  }
};
const SOFFICE = has("soffice", ["--version"]);
const PYPPTX = has("python3", ["-c", "import pptx"]);
function libreText(file) {
  const dir = mkdtempSync(path.join(os.tmpdir(), "taki-lo-"));
  execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${dir}/profile`, "--convert-to", "pdf", "--outdir", dir, file], { stdio: "ignore", timeout: 120000 });
  const f = readdirSync(dir).find((n) => n.endsWith(".pdf"));
  return f ? execFileSync("pdftotext", ["-layout", path.join(dir, f), "-"]).toString() : "";
}
function pyTable(file) {
  const py = `
import json, sys
from pptx import Presentation
p = Presentation(sys.argv[1])
t = [sh for sh in p.slides[0].shapes if sh.has_table][0].table
print(json.dumps([[{"text": c.text, "origin": c.is_merge_origin, "spanned": c.is_spanned, "span": [c.span_height, c.span_width]} for c in r.cells] for r in t.rows]))
`;
  return JSON.parse(execFileSync("python3", ["-c", py, file]).toString());
}
const cellXml = async (file, idx) => {
  const xml = await (await JSZip.loadAsync(readFileSync(file))).file("ppt/slides/slide1.xml").async("string");
  return (xml.match(/<a:tc[ >][\s\S]*?<\/a:tc>/g) ?? [])[idx];
};

// ---- tệp mẫu hư cấu ----
const Ctor = PptxGenJS.default ?? PptxGenJS;
const p = new Ctor();
p.layout = "LAYOUT_WIDE";
p.addSlide().addTable(
  [
    [{ text: "Chi nhánh" }, { text: "Doanh thu" }, { text: "Ghi chú" }],
    [{ text: "Hà Nội" }, { text: "1.250.000" }, { text: "Ổn định" }],
    [{ text: "Đà Nẵng" }, { text: "980.000" }, { text: "Tăng" }],
  ],
  { x: 1, y: 1, w: 9, colW: [3, 3, 3], fontSize: 16 },
);
const file = path.join(work, "Báo cáo bảng.pptx");
writeFileSync(file, Buffer.from(await p.write({ outputType: "nodebuffer" })));
const untouchedBefore = await cellXml(file, 2); // ô (0,2) "Ghi chú"

const env = { ...process.env, TAKI_USER_DATA: path.join(work, "ud"), TAKI_MULTI_INSTANCE: "1", TAKI_E2E_SAVE_DIR: saveDir };
const app = await electron.launch({ executablePath: require("electron"), args: [root, "--no-sandbox", "--use-mock-keychain"], env });
const page = await app.firstWindow();
const errors = [];
page.on("pageerror", (e) => errors.push(e.message));
page.on("console", (m) => m.type() === "error" && errors.push(m.text()));
await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].setContentSize(1440, 900));
const send = (ev) => app.evaluate(({ BrowserWindow }, e) => BrowserWindow.getAllWindows()[0].webContents.send("taki:event", e), ev);
const menu = (c) => send({ type: "menu", command: c });
const view = () => page.locator("section.sh-view:not([hidden])");
const cell = (r, c) => view().locator(`.ps-stage td[data-r="${r}"][data-c="${c}"]`);
const dirty = async () => (await page.locator(".sh-tab.is-active .sh-dirty").count()) === 1;

try {
  await page.waitForSelector(".hm-cards", { timeout: 30000 });
  await send({ type: "open-paths", paths: [file] });
  await view().locator(".ps-stage td").first().waitFor({ timeout: 30000 });
  check("Mở tệp có bảng: không đánh dấu thay đổi", !(await dirty()));
  check("Không còn cảnh báo 'nội dung ô chưa sửa được'", !(await view().locator(".tk-banner", { hasText: "chưa sửa được" }).count()));

  // Chọn bảng rồi nhấp đúp vào ô (1,1) để sửa
  await cell(1, 1).click();
  await cell(1, 1).dblclick();
  const ed = view().locator(".ps-cell-edit");
  await ed.waitFor({ timeout: 5000 });
  check("Nhấp đúp vào ô mở vùng sửa chữ", (await ed.count()) === 1);
  await page.keyboard.press("ControlOrMeta+a");
  await page.keyboard.type("1.300.000 đ");
  await page.keyboard.press("Tab");
  await page.waitForTimeout(200);
  check("Tab sang ô kế (1,2) và vẫn đang sửa", (await cell(1, 2).locator(".ps-cell-edit").count()) === 1);
  await page.keyboard.press("ControlOrMeta+a");
  await page.keyboard.type("Tăng nhẹ");
  await page.keyboard.press("Escape");
  await page.waitForTimeout(200);
  check("Esc thoát sửa; ô hiển thị chữ mới", (await cell(1, 1).innerText()).includes("1.300.000 đ") && (await cell(1, 2).innerText()).includes("Tăng nhẹ"));
  check("Có thay đổi", await dirty());

  // Tab Bảng: chọn 2 ô hàng 2 rồi gộp
  const tabBtn = view().locator(".ps-tab", { hasText: "Bảng" });
  check("Hiện tab ngữ cảnh 'Bảng' khi chọn bảng", (await tabBtn.count()) === 1);
  await tabBtn.click();
  await cell(2, 0).click();
  await cell(2, 1).click({ modifiers: ["Shift"] });
  check("Shift+nhấp chọn nhiều ô", (await view().locator(".ps-stage td.is-cell-sel").count()) === 2);
  await view().locator(".ps-ribbon button", { hasText: "Gộp ô" }).click();
  await page.waitForTimeout(200);
  check("Gộp ô: ô neo colSpan=2", (await cell(2, 0).getAttribute("colspan")) === "2" && (await cell(2, 1).count()) === 0);
  await menu("undo");
  await page.waitForTimeout(200);
  check("Hoàn tác gộp ô", (await cell(2, 1).count()) === 1);
  await menu("redo");
  await page.waitForTimeout(200);
  check("Làm lại gộp ô", (await cell(2, 1).count()) === 0);
  await cell(2, 0).click();
  await view().locator(".ps-ribbon button", { hasText: "Chèn hàng dưới" }).click();
  await page.waitForTimeout(200);
  check("Chèn hàng dưới: bảng có 4 hàng", (await view().locator(".ps-stage .ps-table tr").count()) === 4);
  await cell(3, 0).dblclick();
  await view().locator(".ps-cell-edit").waitFor({ timeout: 5000 });
  await page.keyboard.type("Cần Thơ");
  await page.keyboard.press("Escape");
  await page.waitForTimeout(200);
  // Tô nền ô
  await cell(3, 0).click();
  await view().locator('input[aria-label="Màu nền ô"]').evaluate((el) => {
    const set = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, "value").set;
    set.call(el, "#c6efce");
    el.dispatchEvent(new Event("input", { bubbles: true }));
    el.dispatchEvent(new Event("change", { bubbles: true }));
  });
  await page.waitForTimeout(200);
  await page.screenshot({ path: path.join(shots, "bang-sua.png") });

  await menu("save");
  await page.waitForTimeout(400);
  const goOn = page.locator(".tk-modal button", { hasText: "Vẫn lưu" });
  if (await goOn.count()) await goOn.click();
  await page.waitForTimeout(1500);
  check("Lưu đè xong (hết dấu thay đổi)", !(await dirty()));
  check("Ô không sửa (0,2) giữ nguyên XML từng byte", (await cellXml(file, 2)) === untouchedBefore);
  if (PYPPTX) {
    const t = pyTable(file);
    check("python-pptx: 4 hàng × 3 cột", t.length === 4 && t.every((r) => r.length === 3));
    check("python-pptx: ô đã sửa", t[1][1].text === "1.300.000 đ" && t[1][2].text === "Tăng nhẹ", JSON.stringify(t[1]));
    check("python-pptx: ô gộp (2,0) span 1×2", t[2][0].origin && t[2][0].span[1] === 2 && t[2][1].spanned, JSON.stringify(t[2]));
    check("python-pptx: hàng chèn có chữ", t[3][0].text === "Cần Thơ");
  }
  if (SOFFICE) {
    const txt = libreText(file);
    check("LibreOffice hiển thị chữ trong bảng", txt.includes("1.300.000") && txt.includes("Cần Thơ") && txt.includes("Đà Nẵng"));
  }

  // ---- Rà soát: lệnh không đổi gì, kéo bảng màu, Tab ra khỏi bảng ----
  await view().locator(".ps-tab", { hasText: "Bảng" }).click();
  await cell(0, 0).click();
  await view().locator('.ps-ribbon button[aria-label="Căn trái"]').first().click();
  await page.waitForTimeout(200);
  check("Lệnh không đổi gì (căn trái ô vốn căn trái) không đánh dấu thay đổi", !(await dirty()));
  const bg0 = await cell(0, 0).evaluate((el) => getComputedStyle(el).backgroundColor);
  await view().locator('input[aria-label="Màu nền ô"]').evaluate(async (el) => {
    const set = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, "value").set;
    for (const v of ["#ff0000", "#ee1100", "#dd2200", "#cc3300", "#bb4400"]) {
      set.call(el, v);
      el.dispatchEvent(new Event("input", { bubbles: true }));
      await new Promise((r) => setTimeout(r, 30));
    }
  });
  await page.waitForTimeout(200);
  check("Kéo bảng màu: ô đổi màu", (await cell(0, 0).evaluate((el) => getComputedStyle(el).backgroundColor)) !== bg0);
  await menu("undo");
  await page.waitForTimeout(200);
  check("Kéo bảng màu nhiều lần = một bước hoàn tác", (await cell(0, 0).evaluate((el) => getComputedStyle(el).backgroundColor)) === bg0);
  await cell(3, 2).click();
  await page.keyboard.press("Tab");
  await page.waitForTimeout(100);
  check("Tab ở ô cuối (chế độ chọn ô) đưa tiêu điểm ra khỏi bảng", !(await page.evaluate(() => !!document.activeElement?.closest(".ps-stage"))));

  // ---- Bảng mới trong bản trình chiếu mới ----
  await page.locator(".sh-tab-home").click();
  await page.locator(".hm-card", { hasText: "Trình chiếu" }).click();
  await view().locator(".ps-stage .ps-slide").first().waitFor({ timeout: 20000 });
  await view().locator(".ps-tab", { hasText: "Chèn" }).click();
  await view().locator(".ps-ribbon button", { hasText: "Bảng" }).first().click();
  await view().locator('button[aria-label="Bảng 2 hàng × 3 cột"]').click();
  await view().locator(".ps-cell-edit").waitFor({ timeout: 5000 });
  check("Chèn bảng 2×3 và vào sửa ô đầu", (await view().locator(".ps-stage .ps-table td").count()) === 6);
  await page.keyboard.type("Sản phẩm");
  await page.keyboard.press("Tab");
  await page.keyboard.type("Số lượng");
  await page.keyboard.press("Escape");
  await page.waitForTimeout(200);
  await menu("save");
  await page.waitForTimeout(400);
  if (await goOn.count()) await goOn.click();
  await page.waitForTimeout(1500);
  const out = path.join(saveDir, "Trình chiếu mới.pptx");
  check("Lưu bản trình chiếu mới có bảng", existsSync(out));
  if (existsSync(out) && PYPPTX) {
    const t = pyTable(out);
    check("python-pptx: bảng mới 2×3 có chữ", t.length === 2 && t[0].length === 3 && t[0][0].text === "Sản phẩm" && t[0][1].text === "Số lượng", JSON.stringify(t[0]));
  }
  if (existsSync(out) && SOFFICE) check("LibreOffice đọc bảng mới", libreText(out).includes("Số lượng"));
  await page.screenshot({ path: path.join(shots, "bang-moi.png") });

  // ---- Kiểu bảng: thư viện kiểu dựng sẵn + tùy chọn kiểu ----
  const bg = (r, c) => cell(r, c).evaluate((el) => getComputedStyle(el).backgroundColor);
  await cell(0, 0).click();
  await view().locator(".ps-tab", { hasText: "Bảng" }).click();
  const head0 = await bg(0, 0);
  await view().locator(".ps-ribbon button", { hasText: "Tất cả kiểu" }).click();
  const gallery = view().locator('[role="dialog"][aria-label="Thư viện kiểu bảng"]');
  await gallery.waitFor({ timeout: 5000 });
  check("Thư viện có 70 kiểu dựng sẵn", (await gallery.locator(".ps-tstyle").count()) >= 70);
  await page.screenshot({ path: path.join(shots, "thu-vien-kieu.png") });
  await gallery.locator('button[aria-label="Kiểu bảng: Kiểu vừa 2 – Nhấn 2"]').click();
  await page.waitForTimeout(200);
  const head2 = await bg(0, 0);
  check("Đổi kiểu: màu hàng tiêu đề đổi theo màu nhấn 2", head2 !== head0 && head2 !== "rgba(0, 0, 0, 0)", `${head0} → ${head2}`);
  await view().getByLabel("Cột đầu", { exact: true }).check();
  await page.waitForTimeout(200);
  check("Bật 'Cột đầu': ô cột đầu tô như tiêu đề", (await bg(1, 0)) === head2 && (await bg(1, 1)) !== head2);
  await view().getByLabel("Hàng xen kẽ", { exact: true }).uncheck();
  await page.waitForTimeout(200);
  check("Tắt 'Hàng xen kẽ' vẫn giữ nền thân bảng", (await bg(1, 1)) !== "rgba(0, 0, 0, 0)");
  await menu("save");
  await page.waitForTimeout(400);
  if (await goOn.count()) await goOn.click();
  await page.waitForTimeout(1500);
  {
    const xml = await (await JSZip.loadAsync(readFileSync(out))).file("ppt/slides/slide1.xml").async("string");
    check("Lưu tableStyleId Kiểu vừa 2 – Nhấn 2", xml.includes("<a:tableStyleId>{21E4AEA4-8DFA-4A89-87EB-49C32662AFE0}</a:tableStyleId>"));
    const tblPr = (xml.match(/<a:tblPr[^>]*>/) ?? [""])[0];
    check("tblPr: firstCol=1, không bandRow", tblPr.includes('firstCol="1"') && !tblPr.includes('bandRow="1"'), tblPr);
    if (PYPPTX) {
      const flags = JSON.parse(execFileSync("python3", ["-c", "import sys, json\nfrom pptx import Presentation\nt=[s for s in Presentation(sys.argv[1]).slides[0].shapes if s.has_table][0].table\nprint(json.dumps([t.first_row, t.first_col, t.horz_banding]))", out]).toString());
      check("python-pptx đọc cờ kiểu bảng", JSON.stringify(flags) === "[true,true,false]", JSON.stringify(flags));
    }
  }

  // ---- Dán bảng sang bản trình chiếu khác: giữ diện mạo ----
  await cell(0, 1).click();
  await page.keyboard.press("ControlOrMeta+c");
  await page.waitForTimeout(200);
  await page.locator(".sh-tab", { hasText: "Báo cáo bảng" }).click();
  await view().locator(".ps-stage td").first().waitFor({ timeout: 10000 });
  const tablesBefore = await view().locator(".ps-stage .ps-table").count();
  await view().locator(".ps-stage .ps-slide").first().click({ position: { x: 20, y: 20 } });
  await page.keyboard.press("ControlOrMeta+v");
  await page.waitForTimeout(400);
  const tables = view().locator(".ps-stage .ps-table");
  check("Dán bảng sang bản trình chiếu khác", (await tables.count()) === tablesBefore + 1);
  const pastedHead = await tables.last().locator('td[data-r="0"][data-c="1"]').evaluate((el) => getComputedStyle(el).backgroundColor);
  check("Bảng dán giữ màu tiêu đề của bản nguồn", pastedHead === head2, `${pastedHead} vs ${head2}`);
  await page.screenshot({ path: path.join(shots, "dan-bang.png") });
  await menu("save");
  await page.waitForTimeout(400);
  if (await goOn.count()) await goOn.click();
  await page.waitForTimeout(1500);
  if (PYPPTX) {
    const fills = JSON.parse(execFileSync("python3", ["-c", `
import sys, json
from pptx import Presentation
ts = [s for s in Presentation(sys.argv[1]).slides[0].shapes if s.has_table]
c = ts[-1].table.cell(0, 1)
sid = ts[-1].table._tbl.tblPr.find('{http://schemas.openxmlformats.org/drawingml/2006/main}tableStyleId')
print(json.dumps([len(ts), str(c.fill.fore_color.rgb) if c.fill.type == 1 else None, sid.text if sid is not None else None]))
`, file]).toString());
    const hex = head2.match(/\d+/g).slice(0, 3).map((n) => Number(n).toString(16).padStart(2, "0")).join("").toUpperCase();
    // Theme hai tệp khác nhau → kiểu được "nướng" thành nền trực tiếp; cùng theme → giữ tableStyleId dựng sẵn.
    check("python-pptx: bảng dán giữ diện mạo (nền tiêu đề trực tiếp đúng màu hoặc cùng kiểu dựng sẵn)", fills[0] === 2 && (fills[1] === hex || (fills[1] === null && fills[2] === "{21E4AEA4-8DFA-4A89-87EB-49C32662AFE0}")), JSON.stringify(fills) + " " + hex);
  }

  // ---- Bảng tạm hệ thống: dán bảng / slide sang PHIÊN BẢN ỨNG DỤNG KHÁC; dán ảnh từ ứng dụng khác (HTML/PNG) ----
  {
    const p2 = new Ctor();
    p2.layout = "LAYOUT_WIDE";
    p2.addSlide().addText("Bản đích", { x: 1, y: 0.5, w: 6, h: 1, fontSize: 28 });
    const file2 = path.join(work, "Bản đích.pptx");
    writeFileSync(file2, Buffer.from(await p2.write({ outputType: "nodebuffer" })));
    // Chép bảng lần nữa ở cửa sổ 1 (ghi định dạng Taki lên bảng tạm hệ thống). Tab đang mở là "Báo cáo bảng":
    // bảng ĐẦU là bảng gốc chưa có kiểu, bảng CUỐI là bảng vừa dán mang màu tiêu đề head2 → chép bảng cuối.
    await view().locator(".ps-stage .ps-table").last().locator('td[data-r="0"][data-c="1"]').click();
    await page.keyboard.press("ControlOrMeta+c");
    await page.waitForTimeout(300);
    const formats = await app.evaluate(({ clipboard }) => clipboard.availableFormats());
    check("Bảng tạm hệ thống có HTML + văn bản (+ dữ liệu riêng)", formats.includes("text/html") && formats.includes("text/plain"), JSON.stringify(formats));
    const env2 = { ...process.env, TAKI_USER_DATA: path.join(work, "ud2"), TAKI_MULTI_INSTANCE: "1", TAKI_E2E_SAVE_DIR: saveDir };
    const app2 = await electron.launch({ executablePath: require("electron"), args: [root, "--no-sandbox", "--use-mock-keychain"], env: env2 });
    try {
      const pg2 = await app2.firstWindow();
      pg2.on("pageerror", (e) => errors.push("[2] " + e.message));
      await app2.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].setContentSize(1440, 900));
      await pg2.waitForSelector(".hm-cards", { timeout: 30000 });
      await app2.evaluate(({ BrowserWindow }, e) => BrowserWindow.getAllWindows()[0].webContents.send("taki:event", e), { type: "open-paths", paths: [file2] });
      const v2 = () => pg2.locator("section.sh-view:not([hidden])");
      await v2().locator(".ps-stage .ps-slide").first().waitFor({ timeout: 30000 });
      await v2().locator(".ps-stage .ps-slide").first().click({ position: { x: 20, y: 20 } });
      await pg2.keyboard.press("ControlOrMeta+v");
      await pg2.waitForTimeout(600);
      const t2 = v2().locator(".ps-stage .ps-table");
      check("Dán bảng sang phiên bản ứng dụng khác (bảng tạm hệ thống)", (await t2.count()) === 1);
      if (await t2.count()) {
        const bg = await t2.first().locator('td[data-r="0"][data-c="1"]').evaluate((el) => getComputedStyle(el).backgroundColor);
        check("Bảng dán ở phiên bản khác giữ màu tiêu đề", bg === head2, `${bg} vs ${head2}`);
      }
      // Slide: chép ở thanh slide cửa sổ 1, dán ở thanh slide cửa sổ 2.
      await view().locator(".ps-thumbs li").first().click();
      await view().locator(".ps-thumbs").focus();
      await page.keyboard.press("ControlOrMeta+c");
      await page.waitForTimeout(300);
      const before = await v2().locator(".ps-thumbs li").count();
      await v2().locator(".ps-thumbs li").first().click();
      await v2().locator(".ps-thumbs").focus();
      await pg2.keyboard.press("ControlOrMeta+v");
      await pg2.waitForTimeout(800);
      check("Dán slide sang phiên bản ứng dụng khác", (await v2().locator(".ps-thumbs li").count()) === before + 1, `${before} → ${await v2().locator(".ps-thumbs li").count()} ${await pg2.locator(".sh-toasts").innerText().catch(() => "")} | ${await page.locator(".sh-toasts").innerText().catch(() => "")}`);
      check("Slide dán có bảng", (await v2().locator(".ps-stage .ps-table").count()) >= 1);
      // Ảnh từ ứng dụng khác (giả lập PowerPoint: HTML có ảnh data:, hoặc ảnh PNG trên bảng tạm).
      const PNG = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAFklEQVR4nGP8z8DAwMDAxMDAwMDAAAANHQEDasKb6QAAAABJRU5ErkJggg==";
      const imgs = async () => v2().locator(".ps-stage img").count();
      const i0 = await imgs();
      await app2.evaluate(({ clipboard }, png) => clipboard.write({ html: `<html><body><img src="${png}"></body></html>`, text: "" }), PNG);
      await v2().locator(".ps-stage .ps-slide").first().click({ position: { x: 20, y: 20 } });
      await pg2.keyboard.press("ControlOrMeta+v");
      await pg2.waitForTimeout(800);
      check("Dán ảnh từ HTML của ứng dụng khác", (await imgs()) === i0 + 1, `${i0} → ${await imgs()}`);
      await app2.evaluate(({ clipboard, nativeImage }, png) => clipboard.writeImage(nativeImage.createFromDataURL(png)), PNG);
      await v2().locator(".ps-stage .ps-slide").first().click({ position: { x: 20, y: 20 } });
      await pg2.keyboard.press("ControlOrMeta+v");
      await pg2.waitForTimeout(800);
      check("Dán ảnh PNG từ bảng tạm hệ thống", (await imgs()) === i0 + 2, `${i0} → ${await imgs()}`);
      // Định dạng Taki hỏng/giả mạo: từ chối, không chèn gì.
      const n0 = await v2().locator(".ps-stage .ps-shape").count();
      await pg2.evaluate(() => {
        const dt = new DataTransfer();
        dt.setData("application/x-taki-slides+json", JSON.stringify({ v: 1, app: "taki-slides", origin: "x", kind: "shapes", size: { cx: 1, cy: 1 }, shapes: [{ id: "a", kind: "image", name: "x", x: 0, y: 0, w: 1, h: 1, rot: 0, editable: true, image: { dataUri: "https://example.invalid/a.png" } }] }));
        document.querySelector("section.sh-view:not([hidden]) .ps-stage").dispatchEvent(new ClipboardEvent("paste", { clipboardData: dt, bubbles: true, cancelable: true }));
      });
      await pg2.waitForTimeout(300);
      check("Từ chối dữ liệu bảng tạm có ảnh tham chiếu ngoài", (await v2().locator(".ps-stage .ps-shape").count()) === n0);
      // Nút "Dán" trên ruy-băng (không phải Ctrl+V): Main đọc bảng tạm hệ thống cho cửa sổ đang có tiêu điểm.
      {
        const p3 = new Ctor();
        p3.layout = "LAYOUT_WIDE";
        p3.addSlide().addText("Khối màu cam", { x: 1, y: 1, w: 4, h: 1.5, fontSize: 24, color: "FFFFFF", fill: { color: "FF8800" }, line: { color: "1F4E79", width: 2 } });
        const file3 = path.join(work, "Khối màu.pptx");
        writeFileSync(file3, Buffer.from(await p3.write({ outputType: "nodebuffer" })));
        await send({ type: "open-paths", paths: [file3] });
        const src = view().locator(".ps-stage .ps-shape", { hasText: "Khối màu cam" }).first();
        await src.waitFor({ timeout: 30000 });
        await src.click({ force: true });
        await page.keyboard.press("ControlOrMeta+c");
        await page.waitForTimeout(300);
        // Cửa sổ 2 có tiêu điểm (người dùng chuyển cửa sổ); bảng tạm trong bộ nhớ của tiến trình 2 không có hình này.
        await app2.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].focus());
        await v2().locator(".ps-tab", { hasText: "Trang đầu" }).click();
        await v2().locator(".ps-stage .ps-slide").first().click({ position: { x: 20, y: 20 } });
        const cam = () => v2().locator(".ps-stage .ps-shape", { hasText: "Khối màu cam" });
        const c0 = await cam().count();
        await v2().locator(".ps-ribbon button.ps-big", { hasText: "Dán" }).click();
        await pg2.waitForTimeout(800);
        check("Nút Dán (ruy-băng) dán hình chép ở phiên bản ứng dụng khác", (await cam().count()) === c0 + 1, `${c0} → ${await cam().count()} ${await pg2.locator(".sh-toasts").innerText().catch(() => "")}`);
        if ((await cam().count()) > c0) {
          const st = await cam().last().locator("[data-shape] > div").first().evaluate((el) => {
            const cs = getComputedStyle(el);
            return { bg: cs.backgroundColor, border: cs.borderTopColor };
          });
          check("Hình dán bằng nút Dán giữ màu nền và viền", st.bg === "rgb(255, 136, 0)" && st.border === "rgb(31, 78, 121)", JSON.stringify(st));
          const fg = await cam().last().getByText("Khối màu cam").first().evaluate((el) => getComputedStyle(el).color).catch(() => "");
          check("Hình dán bằng nút Dán giữ màu chữ", fg === "rgb(255, 255, 255)", fg);
        }
        // Ảnh PNG trên bảng tạm hệ thống → nút Dán chèn ảnh.
        await app2.evaluate(({ clipboard, nativeImage }, png) => clipboard.writeImage(nativeImage.createFromDataURL(png)), PNG);
        const i1 = await imgs();
        await v2().locator(".ps-stage .ps-slide").first().click({ position: { x: 20, y: 20 } });
        await v2().locator(".ps-ribbon button.ps-big", { hasText: "Dán" }).click();
        await pg2.waitForTimeout(800);
        check("Nút Dán (ruy-băng) dán ảnh PNG từ bảng tạm hệ thống", (await imgs()) === i1 + 1, `${i1} → ${await imgs()}`);
        // Chỉ có văn bản → hộp chữ.
        await app2.evaluate(({ clipboard }) => clipboard.writeText("Ghi chú dán bằng ruy-băng"));
        await v2().locator(".ps-stage .ps-slide").first().click({ position: { x: 20, y: 20 } });
        await v2().locator(".ps-ribbon button.ps-big", { hasText: "Dán" }).click();
        await pg2.waitForTimeout(600);
        check("Nút Dán (ruy-băng) tạo hộp chữ từ văn bản trên bảng tạm", (await v2().locator(".ps-stage .ps-shape", { hasText: "Ghi chú dán bằng ruy-băng" }).count()) === 1);
        // Không có thao tác thật của người dùng trong ~2 giây gần nhất (script trong trang tự gọi cầu nối): Main từ chối.
        await pg2.waitForTimeout(2600);
        const noGesture = await pg2.evaluate(async () => {
          const r = await window.taki.clipboard.readForPaste();
          return r.ok ? "ok" : r.error.code;
        });
        check("Main từ chối đọc bảng tạm khi không có thao tác phím/chuột gần đây", noGesture === "PERMISSION_DENIED", noGesture);
        // Cửa sổ không có tiêu điểm: Main từ chối đọc (gọi thẳng cầu nối từ cửa sổ 2 khi cửa sổ 2 bị làm mờ).
        await app2.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].blur());
        const denied = await pg2.evaluate(async () => {
          const r = await window.taki.clipboard.readForPaste();
          return r.ok ? "ok" : r.error.code;
        });
        const focusedNow = await app2.evaluate(({ BrowserWindow }) => !!BrowserWindow.getFocusedWindow());
        // Không có trình quản lý cửa sổ (xvfb trần) blur() có thể không đổi tiêu điểm thật — chỉ kiểm khi cửa sổ thật sự mất tiêu điểm.
        if (!focusedNow) check("Main từ chối đọc bảng tạm cho cửa sổ không có tiêu điểm", denied === "PERMISSION_DENIED", denied);
        else console.log("SKIP  Từ chối khi không có tiêu điểm — blur() không đổi tiêu điểm dưới xvfb (đã có unit test)");
        await app2.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].focus());
      }
      await pg2.screenshot({ path: path.join(shots, "dan-phien-ban-khac.png") });
    } finally {
      await Promise.race([app2.close(), new Promise((r) => setTimeout(r, 5000))]);
      try {
        app2.process().kill("SIGKILL");
      } catch {
        /* đã thoát */
      }
    }
  }
} catch (e) {
  check("Kịch bản chạy hết", false, String(e.message).split("\n")[0]);
  await page.screenshot({ path: path.join(shots, "loi.png") }).catch(() => undefined);
}
check("Không có lỗi JavaScript", errors.length === 0, errors.join(" | "));
// Tài liệu đầu còn thay đổi chưa lưu (sau hoàn tác) → đóng thẳng tiến trình, không chờ hộp thoại hỏi lưu.
await Promise.race([app.close(), new Promise((r) => setTimeout(r, 5000))]);
try {
  app.process().kill("SIGKILL");
} catch {
  /* đã thoát */
}
console.log(failed ? `\n${failed} kiểm tra THẤT BẠI` : "\nE2E bảng PowerPoint đạt");
process.exit(failed ? 1 : 0);
