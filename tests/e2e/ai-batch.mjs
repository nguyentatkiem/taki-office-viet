#!/usr/bin/env node
// E2E AG-07 · AI hàng loạt với máy chủ Ollama GIẢ trên loopback (không gọi mô hình thật):
// Markdown theo đoạn (bỏ qua khối mã), Excel theo dòng ghi vào cột đích, 429 tự thử lại, áp dụng = một bước hoàn tác,
// tổ chức tắt AG-07 → Main từ chối.
// Chạy: npm run build:all && xvfb-run -a node tests/e2e/ai-batch.mjs
import { mkdirSync, mkdtempSync, writeFileSync } from "node:fs";
import http from "node:http";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { createRequire } from "node:module";

process.env.TAKI_E2E_GRANT_ALL ??= "1";
const require = createRequire(import.meta.url);
const { _electron: electron } = require("playwright");
const ExcelJS = require("exceljs");
const { Document, Packer, Paragraph, TextRun } = require("docx");
const JSZip = require("jszip");
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const shots = path.join(root, "tests/e2e/.tmp/ai-batch");
mkdirSync(shots, { recursive: true });
const work = mkdtempSync(path.join(os.tmpdir(), "taki-aib-"));
let failed = 0;
const check = (name, cond, extra = "") => {
  console.log(`${cond ? "PASS" : "FAIL"}  ${name}${extra ? " — " + extra : ""}`);
  if (!cond) failed++;
};

// --- Ollama giả: trả lại nội dung đã "sửa"; lần gọi đầu trả 429 để kiểm thử lại ---
const seen = [];
let first429 = true;
const server = http.createServer((req, res) => {
  let body = "";
  req.on("data", (c) => (body += c));
  req.on("end", () => {
    if (req.url === "/api/tags") return res.end(JSON.stringify({ models: [{ name: "mock" }] }));
    if (first429 && req.url === "/api/chat") {
      first429 = false;
      res.writeHead(429);
      return res.end("{}");
    }
    const msg = JSON.parse(body).messages.at(-1).content;
    const content = msg.replace(/^[\s\S]*?\):\n/, "");
    seen.push(content);
    const out = content.includes("Bắc Ninh") ? "Miền Bắc" : content.includes("Cần Thơ") ? "Miền Nam" : content.replace(/loi chinh ta/g, "lỗi chính tả");
    res.setHeader("content-type", "application/json");
    res.end(JSON.stringify({ message: { content: out } }));
  });
});
await new Promise((r) => server.listen(0, "127.0.0.1", r));
const port = server.address().port;

/** Tài liệu còn thay đổi chưa lưu → hộp thoại thoát chặn close(): đóng có hạn rồi buộc dừng. */
async function closeApp(app) {
  await Promise.race([app.close().catch(() => undefined), new Promise((r) => setTimeout(r, 5000))]);
  try {
    app.process().kill("SIGKILL");
  } catch {
    /* đã thoát */
  }
}

async function launch(name, extraSettings = {}, policy) {
  const ud = path.join(work, `ud-${name}`);
  mkdirSync(ud, { recursive: true });
  writeFileSync(path.join(ud, "settings.json"), JSON.stringify({ schemaVersion: 1, aiConfig: { enabled: true, provider: "ollama", baseUrl: `http://127.0.0.1:${port}`, model: "mock", cloudConsent: false }, ...extraSettings }));
  const env = { ...process.env, TAKI_USER_DATA: ud, TAKI_MULTI_INSTANCE: "1" };
  if (policy) {
    const pf = path.join(work, `${name}-policy.json`);
    writeFileSync(pf, JSON.stringify(policy));
    env.TAKI_POLICY_FILE = pf;
  }
  const app = await electron.launch({ executablePath: require("electron"), args: [root, "--no-sandbox", "--use-mock-keychain"], env });
  const page = await app.firstWindow();
  await page.waitForURL(/index\.html/, { timeout: 30000 });
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].setContentSize(1440, 900));
  await page.waitForSelector(".sh-status", { timeout: 30000 });
  const open = (p) => app.evaluate(({ BrowserWindow }, paths) => BrowserWindow.getAllWindows()[0].webContents.send("taki:event", { type: "open-paths", paths }), [p]);
  return { app, page, errors, open };
}

// ---------- Markdown ----------
{
  const md = path.join(work, "ghi-chu.md");
  writeFileSync(md, "# Tiêu đề\n\nĐoạn một có loi chinh ta.\n\n```js\nconst loi_chinh_ta = 1;\n```\n\nĐoạn hai cũng có loi chinh ta.\n");
  const { app, page, errors, open } = await launch("md");
  await open(md);
  await page.locator(".cm-content").first().waitFor({ timeout: 20000 });
  await page.getByRole("button", { name: "AI hàng loạt" }).click();
  const panel = page.getByRole("complementary", { name: "AI hàng loạt" });
  await panel.waitFor();
  const prev = await panel.getByTestId("ai-batch-preview").innerText();
  check("Markdown: xem trước 3 khối (tiêu đề + 2 đoạn, bỏ khối mã)", /3 mục/.test(prev), prev);
  await panel.getByRole("radio", { name: "Sửa lỗi chính tả" }).click();
  await panel.getByRole("button", { name: "Bắt đầu" }).click();
  await panel.getByRole("button", { name: /Áp dụng \d+ mục/ }).waitFor({ timeout: 30000 });
  check("Markdown: khối mã KHÔNG được gửi", !seen.some((s) => s.includes("const loi_chinh_ta")));
  check("Markdown: 429 lần đầu được tự thử lại, đủ kết quả", seen.length >= 3, `đã gửi ${seen.length}`);
  await page.screenshot({ path: path.join(shots, "md-ketqua.png") });
  const label = await panel.getByRole("button", { name: /Áp dụng \d+ mục/ }).innerText();
  check("Markdown: 2 đoạn có thay đổi được chọn sẵn", /Áp dụng 2 mục/.test(label), label);
  await panel.getByRole("button", { name: /Áp dụng \d+ mục/ }).click();
  const text = await page.locator(".cm-content").first().innerText();
  check("Markdown: đã áp dụng cả hai đoạn", (text.match(/lỗi chính tả/g) ?? []).length === 2 && text.includes("const loi_chinh_ta"), text.slice(0, 200));
  await page.locator(".cm-content").first().click();
  await page.keyboard.press("ControlOrMeta+z");
  const undone = await page.locator(".cm-content").first().innerText();
  check("Markdown: MỘT lần Hoàn tác khôi phục cả lượt", (undone.match(/loi chinh ta/g) ?? []).length === 2 + 0 && !undone.includes("lỗi chính tả"), undone.slice(0, 200));
  check("Markdown: không lỗi JavaScript", errors.length === 0, errors.join(" | "));
  await closeApp(app);
}

// ---------- Excel ----------
{
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("Khách hàng");
  ws.addRow(["Tên", "Tỉnh"]);
  ws.addRow(["Công ty A", "Bắc Ninh"]);
  ws.addRow(["Công ty B", "Cần Thơ"]);
  const xlsx = path.join(work, "khach-hang.xlsx");
  await wb.xlsx.writeFile(xlsx);
  const { app, page, errors, open } = await launch("xlsx");
  await open(xlsx);
  const view = () => page.locator("section.sh-view:not([hidden])");
  await view().locator(".xs-scroller").waitFor({ timeout: 20000 });
  const nb = view().getByLabel("Hộp tên — gõ địa chỉ ô để nhảy tới");
  await nb.click();
  await nb.fill("B1:B3");
  await nb.press("Enter");
  await page.waitForTimeout(150);
  await view().locator(".xs-tab", { hasText: "Dữ liệu" }).click();
  await view().getByRole("button", { name: /AI hàng loạt/ }).first().click();
  const panel = page.getByRole("complementary", { name: "AI hàng loạt" });
  await panel.waitFor({ timeout: 10000 });
  await page.getByLabel("Dòng đầu là tiêu đề (không gửi)").check();
  const prev = await panel.getByTestId("ai-batch-preview").innerText();
  check("Excel: xem trước 2 dòng (bỏ tiêu đề), ghi vào cột C", /2 mục/.test(prev) && (await panel.innerText()).includes("cột C"), prev);
  await panel.getByLabel("Yêu cầu cho từng mục").fill("Cho biết miền (Bắc/Trung/Nam) của tỉnh");
  const before = seen.length;
  await panel.getByRole("button", { name: "Bắt đầu" }).click();
  await panel.getByRole("button", { name: /Áp dụng \d+ mục/ }).waitFor({ timeout: 30000 });
  check("Excel: gửi đúng 2 dòng", seen.length - before === 2, seen.slice(before).join(" | "));
  await panel.getByRole("button", { name: /Áp dụng 2 mục/ }).click();
  await page.waitForTimeout(300);
  await page.screenshot({ path: path.join(shots, "xlsx-ketqua.png") });
  await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].webContents.send("taki:event", { type: "menu", command: "save" }));
  await page.waitForTimeout(500);
  const goOn = page.locator(".tk-modal button", { hasText: "Vẫn lưu" });
  if (await goOn.count()) await goOn.click();
  await page.waitForTimeout(1500);
  const rb = new ExcelJS.Workbook();
  await rb.xlsx.readFile(xlsx);
  const rs = rb.getWorksheet("Khách hàng");
  check("Excel: cột C có kết quả AI sau khi lưu", rs.getCell("C2").value === "Miền Bắc" && rs.getCell("C3").value === "Miền Nam", `${rs.getCell("C2").value} | ${rs.getCell("C3").value}`);
  check("Excel: tiêu đề và nguồn không đổi", rs.getCell("B1").value === "Tỉnh" && rs.getCell("C1").value == null);
  check("Excel: không lỗi JavaScript", errors.length === 0, errors.join(" | "));
  await closeApp(app);
}

// ---------- Word ----------
{
  const doc = new Document({ sections: [{ children: [new Paragraph({ children: [new TextRun({ text: "Mở đầu có loi chinh ta.", bold: true, font: "Times New Roman", size: 26 })] }), new Paragraph("Không có gì để sửa."), new Paragraph({ children: [new TextRun({ text: "Kết luận có loi chinh ta.", color: "C00000" })] })] }] });
  const docx = path.join(work, "bao-cao.docx");
  writeFileSync(docx, await Packer.toBuffer(doc));
  const { app, page, errors, open } = await launch("docx");
  await open(docx);
  const view = () => page.locator("section.sh-view:not([hidden])");
  await view().locator(".ProseMirror").first().waitFor({ timeout: 20000 });
  await view().getByRole("button", { name: "AI hàng loạt" }).first().click();
  const panel = page.getByRole("complementary", { name: "AI hàng loạt" }).last();
  await panel.waitFor({ timeout: 10000 });
  check("Word: xem trước 3 đoạn", /3 mục/.test(await panel.getByTestId("ai-batch-preview").innerText()));
  await panel.getByRole("button", { name: "Bắt đầu" }).click();
  await panel.getByRole("button", { name: /Áp dụng \d+ mục/ }).waitFor({ timeout: 30000 });
  check("Word: 2 đoạn có đề xuất, 1 đoạn không đổi", /Áp dụng 2 mục/.test(await panel.getByRole("button", { name: /Áp dụng \d+ mục/ }).innerText()));
  await panel.getByRole("button", { name: /Áp dụng 2 mục/ }).click();
  const text = await view().locator(".ProseMirror").first().innerText();
  check("Word: đã áp dụng", (text.match(/lỗi chính tả/g) ?? []).length === 2, text.slice(0, 160));
  await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].webContents.send("taki:event", { type: "menu", command: "save" }));
  await page.waitForTimeout(500);
  const goOn = page.locator(".tk-modal button", { hasText: "Vẫn lưu" });
  if (await goOn.count()) await goOn.click();
  await page.waitForTimeout(1500);
  const xml = await (await JSZip.loadAsync(await import("node:fs").then((f) => f.readFileSync(docx)))).file("word/document.xml").async("string");
  check("Word: lưu giữ định dạng của đoạn đã sửa (đậm, Times New Roman 13; màu đỏ)", /<w:b\/>[\s\S]*?Mở đầu có lỗi chính tả/.test(xml) && /Times New Roman/.test(xml) && /C00000[\s\S]*?Kết luận có lỗi chính tả/.test(xml), xml.slice(0, 0));
  check("Word: không lỗi JavaScript", errors.length === 0, errors.join(" | "));
  await closeApp(app);
}

// ---------- Tổ chức tắt AG-07 ----------
{
  const md = path.join(work, "tat.md");
  writeFileSync(md, "Đoạn có loi chinh ta.\n");
  const { app, page, errors, open } = await launch("org", {}, { organization: { name: "Công ty TNHH Ví Dụ" }, features: { disabled: ["AG-07"] } });
  await open(md);
  await page.locator(".cm-content").first().waitFor({ timeout: 20000 });
  check("Tổ chức tắt AG-07: nút AI hàng loạt bị tắt", await page.getByRole("button", { name: "AI hàng loạt" }).isDisabled());
  const r = await page.evaluate(() => window.taki.ai.run("x1", { task: "fix", scopeLabel: "Dòng 1", content: "abc", kind: "markdown", batch: { id: "b1", index: 0, total: 1 } }));
  check("Tổ chức tắt AG-07: Main từ chối yêu cầu hàng loạt", !r.ok && r.error.detail === "aiBatchOrgDisabled", JSON.stringify(r).slice(0, 120));
  check("Không lỗi JavaScript (tổ chức)", errors.length === 0, errors.join(" | "));
  await closeApp(app);
}

server.close();
console.log(failed ? `\n${failed} kiểm tra THẤT BẠI` : "\nE2E AI hàng loạt đạt");
process.exit(failed ? 1 : 0);
