#!/usr/bin/env node
// E2E các tính năng P1 trên ứng dụng thật: công cụ tiếng Việt, điền mẫu, đối soát, OCR, Excel biểu đồ,
// Word theo dõi thay đổi, Markdown công thức, PowerPoint chuyển tiếp. Chạy: xvfb-run -a node tests/e2e/p1.mjs
import { execFileSync } from "node:child_process";
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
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
const shots = path.join(root, "tests/e2e/.tmp/p1");
mkdirSync(shots, { recursive: true });
const work = mkdtempSync(path.join(os.tmpdir(), "taki-p1-"));
const docs = path.join(work, "docs");
const out = path.join(work, "out");
mkdirSync(docs);
mkdirSync(out);
let failed = 0;
const check = (name, cond, extra = "") => {
  console.log(`${cond ? "PASS" : "FAIL"}  ${name}${extra ? " — " + extra : ""}`);
  if (!cond) failed++;
};

// PDF scan (chỉ ảnh) có chữ tiếng Việt để thử OCR thật.
let scanPdf = null;
try {
  const { Document, Packer, Paragraph, TextRun } = require("docx");
  const d = new Document({ sections: [{ children: ["CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", "Độc lập - Tự do - Hạnh phúc", "Biên bản họp tổ công tác"].map((t) => new Paragraph({ children: [new TextRun({ text: t, size: 40, font: "Times New Roman" })] })) }] });
  writeFileSync(path.join(work, "scan.docx"), await Packer.toBuffer(d));
  execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${work}/lo`, "--convert-to", "png", "--outdir", work, path.join(work, "scan.docx")], { stdio: "ignore", timeout: 120000 });
  const png = readdirSync(work).find((n) => n.endsWith(".png"));
  if (png) {
    const { PDFDocument } = require("pdf-lib");
    const pdf = await PDFDocument.create();
    const img = await pdf.embedPng(readFileSync(path.join(work, png)));
    const page = pdf.addPage([img.width, img.height]);
    page.drawImage(img, { x: 0, y: 0, width: img.width, height: img.height });
    scanPdf = path.join(docs, "Bản scan.pdf");
    writeFileSync(scanPdf, await pdf.save());
  }
} catch (e) {
  console.warn("Không tạo được PDF scan:", e.message);
}
copyFileSync(path.join(root, "taki/templates/thu-chi.xlsx"), path.join(docs, "Thu chi.xlsx"));
writeFileSync(path.join(docs, "Ghi chú.md"), "# Công thức\n\nĐoạn mở đầu.\n");

const env = { ...process.env, TAKI_USER_DATA: path.join(work, "ud"), TAKI_MULTI_INSTANCE: "1", TAKI_E2E_SAVE_DIR: out };
const app = await electron.launch({ executablePath: require("electron"), args: [root, "--no-sandbox", "--use-mock-keychain"], env });
const page = await app.firstWindow();
const errors = [];
page.on("pageerror", (e) => errors.push(e.message));
await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].setContentSize(1440, 900));
const send = (e) => app.evaluate(({ BrowserWindow }, ev) => BrowserWindow.getAllWindows()[0].webContents.send("taki:event", ev), e);
const view = () => page.locator("section.sh-view:not([hidden])");
const DOC_NAMES = { "vntext.png": "90-cong-cu-tieng-viet.png", "profile-step2.png": "91-ho-so-dien-mau.png", "recon.png": "92-doi-soat.png", "ocr.png": "93-pdf-ocr.png", "excel-chart.png": "94-excel-phan-tich.png", "word-track.png": "95-word-theo-doi-thay-doi.png", "markdown-math.png": "96-markdown-cong-thuc.png", "pptx-design.png": "97-powerpoint-thiet-ke.png" };
const shot = async (n) => {
  await page.addStyleTag({ content: ".sh-toasts{visibility:hidden!important}" }).catch(() => undefined);
  await page.screenshot({ path: path.join(shots, n) });
  if (process.env.DOCS && DOC_NAMES[n]) await page.screenshot({ path: path.join(root, "docs/images", DOC_NAMES[n]) });
  await page.evaluate(() => document.querySelectorAll("style").forEach((s) => s.textContent?.includes(".sh-toasts{visibility:hidden") && s.remove())).catch(() => undefined);
};
const step = async (name, fn) => {
  try {
    await fn();
  } catch (e) {
    check(name, false, String(e.message).split("\n")[0]);
    await shot(`loi-${name.replace(/\W+/g, "_")}.png`).catch(() => undefined);
    for (let i = 0; i < 3; i++) await page.locator(".tk-modal button[data-close]").first().click({ timeout: 500 }).catch(() => undefined);
  }
};

await page.waitForSelector(".hm-cards", { timeout: 20000 });

await step("Công cụ tiếng Việt", async () => {
  await page.locator(".hm-nav", { hasText: "Công cụ" }).click();
  await page.locator(".hm-tool.is-live", { hasText: "Công cụ tiếng Việt" }).click();
  const ta = view().locator('textarea[aria-label="Dán văn bản cần chuyển"]');
  await ta.waitFor({ timeout: 15000 });
  await ta.fill("C«ng ty Cæ phÇn Ph¸t triÓn Gi¶i ph¸p TAKI");
  await page.waitForTimeout(800);
  const body = await view().innerText();
  check("TCVN3 → Unicode: “Công ty Cổ phần Phát triển Giải pháp”", body.includes("Công ty Cổ phần Phát triển Giải pháp"), body.match(/Công ty[^\n]{0,40}/)?.[0]);
  check("Tự nhận diện TCVN3", /TCVN3/.test(body));
  await shot("vntext.png");
});

await step("Điền mẫu từ Kho mẫu", async () => {
  await page.locator(".sh-tab-home").click();
  await page.locator(".hm-nav", { hasText: "Kho mẫu" }).click();
  await page.locator(".hm-tpl", { hasText: "Báo giá" }).locator("button", { hasText: "Sử dụng" }).click();
  await page.waitForTimeout(1500);
  check("“Sử dụng” mở công cụ Hồ sơ và điền mẫu", (await page.locator(".sh-tab", { hasText: "Hồ sơ và điền mẫu" }).count()) === 1);
  const v = view();
  const fill = async (label, value) => {
    const inp = v.getByLabel(label).first();
    if (await inp.count()) await inp.fill(value);
    else console.warn("  (không thấy ô)", String(label));
  };
  await fill(/^Tên doanh nghiệp/, "Công ty TNHH Minh An");
  await fill(/^Mã số thuế/, "0100123456");
  await fill(/^Địa chỉ/, "Số 1 Tràng Tiền, Hoàn Kiếm, Hà Nội");
  await fill(/^Hiệu lực đến/, "31/12/2026");
  await fill(/^Kính gửi/, "Công ty Cổ phần Phương Nam");
  await page.waitForTimeout(600);
  await shot("profile-step2.png");
  for (let i = 0; i < 2; i++) {
    const next = v.locator("button", { hasText: "Tiếp theo" });
    if (await next.count()) await next.first().click();
    await page.waitForTimeout(500);
  }
  const create = v.locator("button", { hasText: "Tạo bản sao" });
  check("Đến bước tạo bản sao", (await create.count()) >= 1);
  await create.first().click();
  const pm = view().locator(".ProseMirror");
  await pm.waitFor({ timeout: 20000 });
  const txt = await pm.innerText();
  check("Tài liệu tạo từ mẫu có tên công ty và MST, không còn {{…}}", txt.includes("Công ty TNHH Minh An") && txt.includes("0100123456") && !txt.includes("{{"), txt.slice(0, 120).replace(/\n/g, " "));
});

await step("Đối soát", async () => {
  await page.locator(".sh-tab-home").click();
  await page.locator(".hm-nav", { hasText: "Công cụ" }).click();
  await page.locator(".hm-tool.is-live", { hasText: "Đối soát" }).click();
  const files = readdirSync(path.join(root, "taki/examples/recon")).filter((n) => /\.(csv|xlsx)$/.test(n) && !n.includes("mo-ho")).map((n) => path.join(root, "taki/examples/recon", n));
  await view().locator('input[type="file"]').setInputFiles(files);
  await page.waitForTimeout(2500);
  // Xác nhận mapping nếu hỏi
  for (let i = 0; i < 4; i++) {
    const ok = page.locator(".tk-modal button.tk-btn-primary");
    if (!(await ok.count())) break;
    await ok.first().click();
    await page.waitForTimeout(400);
  }
  await view().locator(".rc2-foot button.tk-btn-primary").last().click();
  await page.waitForTimeout(800);
  await view().locator("button", { hasText: "Đối soát" }).last().click();
  await page.waitForTimeout(2500);
  const nextBtn = view().locator(".rc2-foot button.tk-btn-primary");
  if (await nextBtn.count()) await nextBtn.last().click();
  await page.waitForTimeout(1200);
  const body = await view().innerText();
  check("Đối soát hiện KPI chênh lệch −70.000 ₫", /[-−]\s?70\.000/.test(body), body.match(/Chênh lệch đối soát[^\n]*\n?[^\n]*/)?.[0]);
  await shot("recon.png");
});

await step("OCR", async () => {
  if (!scanPdf) throw new Error("không có PDF scan");
  await send({ type: "open-paths", paths: [scanPdf] });
  const v = page.locator('section.sh-view[aria-label="Bản scan.pdf"]');
  await v.locator("canvas").first().waitFor({ timeout: 20000 });
  await v.locator("button", { hasText: "OCR" }).first().click();
  await page.waitForTimeout(800);
  await v.locator("button.tk-btn-primary", { hasText: /Nhận dạng/ }).first().click();
  const ta = v.locator('textarea[aria-label="Văn bản nhận dạng"], [aria-label="Văn bản nhận dạng"]').first();
  let text = "";
  for (let i = 0; i < 90 && !/VIỆT|Việt/i.test(text); i++) {
    await page.waitForTimeout(1000);
    // Vùng kết quả có thể là textarea hoặc khối có thể chỉnh sửa: đọc cả hai, bỏ phần ảnh trang.
    const vals = await v.locator("textarea").evaluateAll((els) => els.map((e) => e.value).join("\n")).catch(() => "");
    const val = vals.trim() ? vals : await ta.inputValue().catch(() => "");
    const all = await v.innerText().catch(() => "");
    text = val || all.split("Văn bản nhận dạng").slice(1).join(" ");
  }
  check("OCR offline nhận ra chữ tiếng Việt có dấu", /VIỆT NAM|Việt Nam/i.test(text) && /Hạnh phúc|HẠNH PHÚC/i.test(text), text.slice(0, 100).replace(/\n/g, " "));
  await shot("ocr.png");
});

await step("Excel biểu đồ", async () => {
  await send({ type: "open-paths", paths: [path.join(docs, "Thu chi.xlsx")] });
  const v = page.locator('section.sh-view[aria-label="Thu chi.xlsx"]');
  await v.locator(".xs-scroller").waitFor({ timeout: 20000 });
  const nb = v.locator(".xs-namebox input, input.xs-namebox, .xs-namebox").first();
  await nb.click();
  await page.keyboard.press("ControlOrMeta+a");
  await page.keyboard.type("B8:D14");
  await page.keyboard.press("Enter");
  await v.locator("[role=tab], button", { hasText: "Chèn" }).first().click();
  await v.locator("button", { hasText: "Biểu đồ" }).first().click();
  await page.waitForTimeout(1500);
  check("Chèn biểu đồ vẽ SVG trên lưới", (await v.locator("svg rect, svg path").count()) > 3);
  await shot("excel-chart.png");
});

await step("Word theo dõi thay đổi", async () => {
  await page.locator(".sh-tab-home").click();
  await page.locator(".hm-nav", { hasText: "Trang chủ" }).click();
  await page.locator(".hm-card", { hasText: "Tài liệu văn bản" }).click();
  const v = view();
  await v.locator(".ProseMirror").waitFor();
  await v.locator(".ProseMirror").click();
  await page.keyboard.type("Đoạn gốc của biên bản.");
  await v.locator("[role=tab], button", { hasText: "Xem lại" }).first().click();
  await v.locator("button", { hasText: "Theo dõi thay đổi" }).first().click();
  const nameBox = page.locator('input[placeholder="Ví dụ: Lan Nguyễn"]');
  if (await nameBox.count()) {
    await nameBox.fill("Lan Nguyễn");
    await page.locator(".tk-modal button.tk-btn-primary").click();
  }
  await v.locator(".ProseMirror").click();
  await page.keyboard.press(KEY.docEnd);
  await page.keyboard.type(" Bổ sung ý kiến.");
  await page.waitForTimeout(400);
  check("Gõ khi bật theo dõi tạo dấu chèn", (await v.locator(".ProseMirror ins").count()) >= 1);
  await shot("word-track.png");
});

await step("Markdown công thức", async () => {
  await send({ type: "open-paths", paths: [path.join(docs, "Ghi chú.md")] });
  const v = page.locator('section.sh-view[aria-label="Ghi chú.md"]');
  await v.locator(".cm-content").click();
  await page.keyboard.press(KEY.docEnd);
  await page.keyboard.type("\n$$\\int_0^1 x^2\\,dx = \\frac{1}{3}$$\n");
  await page.waitForTimeout(1500);
  const frame = v.locator("iframe").first();
  const srcdoc = (await frame.getAttribute("srcdoc")) ?? "";
  check("Xem trước Markdown dựng công thức KaTeX", /katex|<math/i.test(srcdoc));
  check("Xem trước không tải CDN", !/https?:\/\/[^"']*(katex|jsdelivr|cdn)/i.test(srcdoc));
  await shot("markdown-math.png");
});

await step("PowerPoint chuyển tiếp", async () => {
  await page.locator(".sh-tab-home").click();
  await page.locator(".hm-nav", { hasText: "Trang chủ" }).click();
  await page.locator(".hm-card", { hasText: "Trình chiếu" }).click();
  const v = view();
  await v.locator(".ps-stage .ps-slide").first().waitFor();
  await v.locator(".ps-tabs [role=tab]", { hasText: "Chuyển tiếp" }).click();
  await v.locator("button", { hasText: /Mờ dần|Fade/ }).first().click();
  await page.waitForTimeout(400);
  check("Chọn hiệu ứng chuyển tiếp đánh dấu thay đổi", (await page.locator(".sh-tab.is-active .sh-dirty").count()) === 1);
  await v.locator(".ps-tabs [role=tab]", { hasText: "Thiết kế" }).click();
  await page.waitForTimeout(300);
  await shot("pptx-design.png");
});

const real = errors.filter((e) => !/Autofill|DevTools|ResizeObserver loop/i.test(e));
check("Không có lỗi JavaScript", real.length === 0, real.slice(0, 3).join(" | "));
try {
  app.process().kill("SIGKILL");
} catch {}
await new Promise((r) => setTimeout(r, 1000));
rmSync(work, { recursive: true, force: true, maxRetries: 5, retryDelay: 300 });
console.log(failed ? `\n${failed} kiểm tra thất bại · ảnh: ${path.relative(root, shots)}` : `\nP1 E2E đạt · ảnh: ${path.relative(root, shots)}`);
process.exit(failed ? 1 : 0);
