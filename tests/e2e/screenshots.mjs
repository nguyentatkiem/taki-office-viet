#!/usr/bin/env node
// Chụp ảnh màn hình cho tài liệu hướng dẫn (docs/images) từ ứng dụng thật.
// Chạy: npm run build:all && xvfb-run -a -s "-screen 0 1600x1000x24" node tests/e2e/screenshots.mjs
// Dữ liệu mẫu là dữ liệu hư cấu.
import { execFileSync } from "node:child_process";
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readdirSync, rmSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { createRequire } from "node:module";
import { KEY } from "./keys.mjs";

// Kiểm thử gửi đường dẫn trực tiếp (không qua hộp thoại Mở): bật móc cấp quyền — chỉ có tác dụng ở bản chưa đóng gói.
process.env.TAKI_E2E_GRANT_ALL ??= "1";

const require = createRequire(import.meta.url);
const { _electron: electron } = require("playwright");
const { AlignmentType, Document, HeadingLevel, Packer, Paragraph, Table, TableCell, TableRow, TextRun, WidthType } = require("docx");
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const out = path.join(root, "docs/images");
mkdirSync(out, { recursive: true });
const work = mkdtempSync(path.join(os.tmpdir(), "taki-shots-"));
const docs = path.join(work, "Tài liệu");
const saveDir = path.join(work, "Xuất");
const userData = path.join(work, "ud");
mkdirSync(docs, { recursive: true });
mkdirSync(saveDir);
const f = (n) => path.join(docs, n);

// ---------- Dữ liệu mẫu ----------
const P = (text, o = {}) => new Paragraph({ children: [new TextRun({ text, bold: o.bold })], heading: o.h, bullet: o.bullet ? { level: 0 } : undefined, alignment: o.center ? AlignmentType.CENTER : undefined });
const cell = (t, b) => new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: t, bold: b })] })] });
const word = new Document({
  styles: { default: { document: { run: { font: "Times New Roman", size: 26 } } } },
  sections: [
    {
      children: [
        P("KẾ HOẠCH ĐÀO TẠO AI", { h: HeadingLevel.TITLE }),
        P("1. Mục tiêu", { h: HeadingLevel.HEADING_1 }),
        P("1.1. Mục tiêu chung", { h: HeadingLevel.HEADING_2 }),
        P("Nâng cao năng lực ứng dụng AI trong công việc, góp phần tăng hiệu suất và chất lượng đầu ra của đội ngũ."),
        P("1.2. Mục tiêu cụ thể", { h: HeadingLevel.HEADING_2 }),
        P("100% nhân sự tham gia tối thiểu 01 khóa đào tạo AI cơ bản.", { bullet: true }),
        P("Ít nhất 70% nhân sự áp dụng được AI vào một nhiệm vụ thực tế sau đào tạo.", { bullet: true }),
        P("Xây dựng bộ tài liệu hướng dẫn và ví dụ ứng dụng phù hợp với công việc.", { bullet: true }),
        P("2. Nội dung đào tạo", { h: HeadingLevel.HEADING_1 }),
        P("2.1. Chương trình và chủ đề", { h: HeadingLevel.HEADING_2 }),
        P("Tổng quan về AI và các công cụ phổ biến.", { bullet: true }),
        P("Ứng dụng AI trong công việc văn phòng (soạn thảo, phân tích dữ liệu, trình bày).", { bullet: true }),
        P("2.2. Lịch dự kiến", { h: HeadingLevel.HEADING_2 }),
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          rows: [
            new TableRow({ children: ["STT", "Hạng mục", "Hình thức", "Thời lượng", "Ngày"].map((t) => cell(t, true)) }),
            new TableRow({ children: ["1", "Kỹ năng giao tiếp trong công việc", "Trực tiếp", "8 giờ", "15/03/2026"].map((t) => cell(t)) }),
            new TableRow({ children: ["2", "Quản lý công việc và thời gian", "Trực tuyến", "6 giờ", "22/03/2026"].map((t) => cell(t)) }),
            new TableRow({ children: ["3", "Ứng dụng TAKI Office Việt", "Trực tuyến", "4 giờ", "29/03/2026"].map((t) => cell(t)) }),
          ],
        }),
        P("3. Kế hoạch triển khai", { h: HeadingLevel.HEADING_1 }),
        P("3.1. Lộ trình thực hiện", { h: HeadingLevel.HEADING_2 }),
        P("Triển khai trong 8 tuần, chia thành 4 giai đoạn: chuẩn bị, đào tạo, áp dụng và đánh giá."),
        ...["4. Nguồn lực và ngân sách", "5. Đánh giá hiệu quả", "6. Phụ lục"].flatMap((h, i) => [
          new Paragraph({ children: [new TextRun({ text: h })], heading: HeadingLevel.HEADING_1, pageBreakBefore: true }),
          ...Array.from({ length: 6 }, (_, k) =>
            P(`${i + 4}.${k + 1}. Nội dung mục ${k + 1}: mô tả chi tiết phạm vi, người phụ trách, thời hạn và tiêu chí nghiệm thu cho từng hạng mục của kế hoạch.`),
          ),
        ]),
      ],
    },
  ],
});
writeFileSync(f("Kế hoạch đào tạo AI.docx"), await Packer.toBuffer(word));
copyFileSync(path.join(root, "taki/templates/thu-chi.xlsx"), f("Thu chi tháng 1.xlsx"));
copyFileSync(path.join(root, "taki/templates/bao-cao-tuan.pptx"), f("Báo cáo tuần.pptx"));
copyFileSync(path.join(root, "taki/templates/bao-gia.docx"), f("Báo giá An Phát.docx"));
writeFileSync(
  f("Trang giới thiệu.html"),
  `<!doctype html>
<html lang="vi">
<head>
  <meta charset="utf-8">
  <title>TAKI Solutions - Giới thiệu</title>
  <style>
    body { font-family: system-ui, sans-serif; margin: 0; color: #1d2433; }
    header { display: flex; justify-content: space-between; align-items: center; padding: 16px 32px; }
    .logo { font-weight: 800; color: #1a5fd6; font-size: 22px; }
    .hero { background: linear-gradient(120deg, #1a5fd6, #2f7cf6); color: #fff; padding: 48px 32px; }
    .hero h1 { font-size: 34px; margin: 0 0 12px; }
    .cards { display: grid; grid-template-columns: repeat(3, 1fr); gap: 16px; padding: 24px 32px; }
    .card { border: 1px solid #dfe5ef; border-radius: 10px; padding: 16px; }
  </style>
</head>
<body>
  <header><span class="logo">TAKI Solutions</span><nav>Giới thiệu · Dịch vụ · Liên hệ</nav></header>
  <section class="hero">
    <h1>Giải pháp công nghệ cho doanh nghiệp Việt</h1>
    <p>Tối ưu công việc, tăng hiệu suất và phát triển bền vững.</p>
  </section>
  <section class="cards">
    <div class="card"><h3>Giải pháp toàn diện</h3><p>Bộ công cụ đáp ứng đa dạng nhu cầu.</p></div>
    <div class="card"><h3>Tăng hiệu suất</h3><p>Tự động hóa và tối ưu quy trình.</p></div>
    <div class="card"><h3>Đồng hành phát triển</h3><p>Linh hoạt theo từng giai đoạn.</p></div>
  </section>
  <img src="https://example.com/banner.png" alt="Ảnh ngoài bị chặn">
  <script>alert("Không bao giờ chạy trong xem trước")</script>
</body>
</html>
`,
);
writeFileSync(
  f("Sổ tay vận hành.md"),
  `# Sổ tay vận hành

Tài liệu hướng dẫn vận hành, giám sát và xử lý sự cố cơ bản cho hệ thống nội bộ.

## 1. Mục tiêu

- Bảo đảm hệ thống hoạt động ổn định, an toàn.
- Chuẩn hóa thao tác cho đội vận hành.

## 2. Quy trình vận hành

### 2.1. Chuẩn bị

- Kiểm tra trạng thái dịch vụ.
- Xác nhận cấu hình và tài khoản có quyền.

### 2.2. Thực hiện

- Triển khai theo kế hoạch đã duyệt.
- Ghi nhận log và kết quả.

## 3. Danh sách kiểm tra

- [x] Sao lưu dữ liệu trước khi thay đổi.
- [ ] Kiểm tra dung lượng hệ thống.
- [ ] Thông báo cho các bên liên quan.

## 4. Thông tin hệ thống

| Hạng mục | Giá trị |
|---|---|
| Môi trường | Sản xuất |
| Phiên bản | 2.4.1 |

## 5. Ví dụ lệnh

\`\`\`bash
sudo systemctl restart taki-web
sudo systemctl status taki-web
\`\`\`
`,
);
writeFileSync(
  f("Đơn hàng tháng 5.csv"),
  "﻿SKU;Tên hàng;Ngày nhập;Giá (VND);Trạng thái\r\n0010;Bàn phím cơ;01/04/26;1.050.000;Đã thanh toán\r\n0011;Chuột không dây;02/04/26;350.000;Đã thanh toán\r\n0012;Tai nghe chụp tai;03/04/26;1.250.000;Chờ giao\r\n0013;Màn hình 24 inch;15/04/26;3.490.000;Đã thanh toán\r\n",
);
writeFileSync(f("Tài liệu cũ.doc"), "legacy");
writeFileSync(f("Hợp đồng hỏng.docx"), "khong phai docx");
// PDF có tiếng Việt: LibreOffice dựng từ DOCX
try {
  execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${work}/lo`, "--convert-to", "pdf", "--outdir", docs, f("Kế hoạch đào tạo AI.docx")], { stdio: "ignore", timeout: 120000 });
  const pdf = readdirSync(docs).find((n) => n.endsWith(".pdf"));
  if (pdf) execFileSync("mv", [path.join(docs, pdf), f("Hồ sơ đào tạo.pdf")]);
} catch {
  console.warn("Không có LibreOffice: bỏ qua ảnh PDF");
}

// ---------- Ứng dụng ----------
const env = { ...process.env, TAKI_USER_DATA: userData, TAKI_MULTI_INSTANCE: "1", TAKI_E2E_SAVE_DIR: saveDir };
let app = await electron.launch({ executablePath: require("electron"), args: [root, "--no-sandbox", "--use-mock-keychain"], env });
let page = await app.firstWindow();
const size = async () => {
  await app.evaluate(({ BrowserWindow }) => {
    const w = BrowserWindow.getAllWindows()[0];
    w.setContentSize(1440, 900);
  });
  await page.waitForTimeout(300);
};
await size();
const errs = [];
const watch = (pg) => {
  pg.on("pageerror", (e) => errs.push("pageerror: " + e.message + " @ " + (e.stack || "").split("\n").slice(1, 4).join(" | ")));
  pg.on("console", (m) => m.type() === "error" && errs.push("console: " + m.text().slice(0, 300)));
};
watch(page);
const send = (e) => app.evaluate(({ BrowserWindow }, ev) => BrowserWindow.getAllWindows()[0].webContents.send("taki:event", ev), e);
const menu = (command) => send({ type: "menu", command });
const openPaths = (paths) => send({ type: "open-paths", paths });
const view = (name) => page.locator(`section.sh-view[aria-label="${name}"]`);
const shot = async (name) => {
  await page.waitForTimeout(500);
  const blank = await page.evaluate(() => document.body.innerText.trim().length < 20).catch(() => true);
  if (blank) {
    console.warn(`CẢNH BÁO: màn hình trống khi chụp ${name}`);
    errs.splice(0).forEach((e) => console.warn("  " + e));
  }
  // Ẩn thông báo bằng CSS (không xóa node do React quản lý).
  await page.addStyleTag({ content: ".sh-toasts{visibility:hidden!important}" }).catch(() => undefined);
  await page.screenshot({ path: path.join(out, name) });
  await page.evaluate(() => document.querySelectorAll("style").forEach((s) => s.textContent?.includes(".sh-toasts{visibility:hidden") && s.remove())).catch(() => undefined);
  console.log("đã chụp", name);
};
const step = async (label, fn) => {
  try {
    await fn();
  } catch (e) {
    console.warn(`Bỏ qua "${label}": ${String(e.message).split("\n")[0]}`);
    for (let i = 0; i < 3; i++) {
      const close = page.locator(".tk-modal button[data-close]");
      if (!(await close.count())) break;
      await close.first().click().catch(() => undefined);
      await page.waitForTimeout(300);
    }
  }
};
const openOne = async (name, sel) => {
  await openPaths([f(name)]);
  await view(name).locator(sel).first().waitFor({ timeout: 30000 });
  await page.waitForTimeout(1200);
};

await page.waitForSelector(".hm-cards", { timeout: 20000 });
// Tạo lịch sử gần đây
await openPaths([f("Báo giá An Phát.docx")]);
await page.waitForTimeout(1500);
await menu("close-tab");
await page.waitForTimeout(400);
await page.locator(".sh-tab-home").click();

await step("Trang chủ", async () => {
  await openPaths([f("Thu chi tháng 1.xlsx")]);
  await page.waitForTimeout(1500);
  await menu("close-tab");
  await page.locator(".sh-tab-home").click();
  await page.locator(".hm-nav", { hasText: "Trang chủ" }).click();
  await shot("01-trang-chu.png");
});

await step("Mở nhiều tệp", async () => {
  await openPaths([f("Kế hoạch đào tạo AI.docx"), f("Thu chi tháng 1.xlsx"), f("Hợp đồng hỏng.docx"), f("Tài liệu cũ.doc")]);
  await page.locator(".tk-modal", { hasText: "Mở nhiều tệp" }).waitFor({ timeout: 10000 });
  await shot("02-mo-nhieu-tep.png");
  await page.locator(".tk-modal button", { hasText: "Hủy" }).click();
});

await step("Gần đây", async () => {
  await page.locator(".hm-nav", { hasText: "Gần đây" }).click();
  await page.locator(".hm-search input").fill("bao gia");
  await page.waitForTimeout(300);
  await page.locator(".hm-tr .tk-tool[aria-label='Ghim']").first().click();
  await shot("03-gan-day-tim-khong-dau.png");
  await page.locator(".hm-search input").fill("");
});

await step("Kho mẫu", async () => {
  await page.locator(".hm-nav", { hasText: "Kho mẫu" }).click();
  await page.waitForTimeout(1200);
  await shot("04-kho-mau.png");
});

await step("Công cụ", async () => {
  await page.locator(".hm-nav", { hasText: "Công cụ" }).click();
  await shot("05-cong-cu.png");
});

await step("Word", async () => {
  await openOne("Kế hoạch đào tạo AI.docx", ".ProseMirror");
  await view("Kế hoạch đào tạo AI.docx").locator(".tk-banner button[aria-label='Ẩn thông báo']").first().click().catch(() => undefined);
  await view("Kế hoạch đào tạo AI.docx").locator(".ProseMirror p").nth(2).click();
  await shot("10-word-soan-thao.png");
  await menu("replace");
  await page.waitForTimeout(300);
  await page.keyboard.type("dao tao");
  await shot("11-word-tim-thay-khong-dau.png");
  await page.keyboard.press("Escape");
});

await step("Excel", async () => {
  await openOne("Thu chi tháng 1.xlsx", ".xs-scroller");
  const v = view("Thu chi tháng 1.xlsx");
  await v.locator(".xs-namebox input, input.xs-namebox, .xs-namebox").first().click();
  await page.keyboard.press("ControlOrMeta+a");
  await page.keyboard.type("C9:C14");
  await page.keyboard.press("Enter");
  await page.waitForTimeout(400);
  await shot("20-excel-bang-tinh.png");
});

await step("Nhập CSV", async () => {
  await openPaths([f("Đơn hàng tháng 5.csv")]);
  const m = page.locator(".tk-modal");
  await m.waitFor({ timeout: 15000 });
  await page.waitForTimeout(600);
  await shot("21-nhap-csv-buoc-2.png");
  await m.locator("button", { hasText: "Tiếp tục" }).click();
  await page.waitForTimeout(600);
  await m.locator("input[type=checkbox]").last().check();
  await shot("22-nhap-csv-buoc-3.png");
  const go = m.locator("button", { hasText: /Nhập dữ liệu|Nhập/ }).last();
  await go.click();
  await page.waitForTimeout(1200);
  const done = page.locator(".tk-modal button", { hasText: /Đóng|Xong|Đồng ý/ });
  if (await done.count()) await done.first().click();
  await page.waitForTimeout(500);
  await shot("23-csv-sau-khi-nhap.png");
});

await step("PowerPoint", async () => {
  await openOne("Báo cáo tuần.pptx", ".ps-stage .ps-slide");
  const v = view("Báo cáo tuần.pptx");
  await v.locator(".ps-thumbs > *").nth(1).click();
  await page.waitForTimeout(500);
  const shape = v.locator(".ps-stage .ps-shape").nth(1);
  await shape.click({ force: true });
  await shot("30-powerpoint-chinh-sua.png");
  await v.locator(".ps-tabs [role=tab]", { hasText: "Trình chiếu" }).click();
  await v.locator("button", { hasText: "Từ slide hiện tại" }).click();
  await page.waitForTimeout(1200);
  await shot("31-trinh-chieu.png");
  await page.keyboard.press("Escape");
  await page.waitForTimeout(500);
  await v.locator(".ps-tabs [role=tab]", { hasText: "Trang đầu" }).click();
});

await step("PDF", async () => {
  if (!existsSync(f("Hồ sơ đào tạo.pdf"))) throw new Error("không có PDF");
  await openOne("Hồ sơ đào tạo.pdf", "canvas");
  await page.waitForTimeout(1500);
  await shot("40-pdf-doc-chu-thich.png");
  await view("Hồ sơ đào tạo.pdf").locator("button", { hasText: "Tổ chức trang" }).first().click();
  await page.waitForTimeout(1500);
  await view("Hồ sơ đào tạo.pdf").locator(".pf-org-grid > *").nth(1).click();
  await view("Hồ sơ đào tạo.pdf").locator(".pf-org-grid > *").nth(2).click({ modifiers: ["ControlOrMeta"] });
  await shot("41-pdf-to-chuc-trang.png");
  await view("Hồ sơ đào tạo.pdf").locator("button", { hasText: "Tổ chức trang" }).first().click().catch(() => undefined);
});

await step("HTML", async () => {
  await openOne("Trang giới thiệu.html", ".cm-editor");
  await page.waitForTimeout(1200);
  await shot("50-html-ma-va-xem-truoc.png");
});

await step("Markdown", async () => {
  await openOne("Sổ tay vận hành.md", ".cm-editor");
  await page.waitForTimeout(1200);
  await shot("51-markdown-chia-doi.png");
});

await step("Xuất tệp", async () => {
  await page.locator(".sh-tab", { hasText: "Kế hoạch đào tạo AI.docx" }).click();
  await menu("export");
  await page.locator(".tk-modal", { hasText: "Xuất tệp" }).waitFor();
  await page.waitForTimeout(2500);
  await shot("60-xuat-tep.png");
  await page.locator(".tk-modal button", { hasText: "Xuất…" }).click();
  await page.waitForTimeout(3500);
  await shot("61-hang-doi-xuat.png");
  await page.keyboard.press("Escape");
});

await step("Đóng tab chưa lưu", async () => {
  await page.locator(".sh-tab", { hasText: "Kế hoạch đào tạo AI.docx" }).click();
  await view("Kế hoạch đào tạo AI.docx").locator(".ProseMirror").click();
  await page.keyboard.press(KEY.docEnd);
  await page.keyboard.type(" Bổ sung: đánh giá sau 30 ngày.");
  await menu("close-tab");
  await page.locator(".tk-modal", { hasText: "Lưu thay đổi" }).waitFor();
  await shot("62-dong-tab-chua-luu.png");
  await page.locator(".tk-modal button", { hasText: "Hủy" }).click();
});

await step("Cài đặt", async () => {
  await page.locator(".sh-tab-home").click();
  await page.locator(".hm-nav", { hasText: "Cài đặt" }).first().click();
  await shot("70-cai-dat-giao-dien.png");
  await page.locator(".st-item", { hasText: "Claude Code" }).click();
  await page.locator(".ag-pill", { hasText: "Đang kiểm tra" }).first().waitFor({ state: "detached", timeout: 30000 }).catch(() => undefined);
  await page.waitForTimeout(500);
  await shot("71-cai-dat-claude-codex.png");
  await page.locator(".st-item", { hasText: "Năng lực" }).click();
  await shot("72-nang-luc-ban-build.png");
  await page.locator(".st-item", { hasText: "Giao diện" }).click();
  await page.locator(".st-seg button", { hasText: "Tối" }).click();
  await page.locator(".hm-nav", { hasText: "Trang chủ" }).click();
  await shot("73-che-do-toi.png");
  await page.locator(".sh-tab", { hasText: "Thu chi tháng 1.xlsx" }).click();
  await shot("74-che-do-toi-excel.png");
  await page.locator(".sh-tab-home").click();
  await page.locator(".hm-nav", { hasText: "Cài đặt" }).first().click();
  await page.locator(".st-seg button", { hasText: "Theo hệ thống" }).click();
});

await step("Khôi phục", async () => {
  await page.locator(".sh-tab", { hasText: "Sổ tay vận hành.md" }).click();
  await view("Sổ tay vận hành.md").locator(".cm-content").click();
  await page.keyboard.press(KEY.docEnd);
  await page.keyboard.type("\n## 6. Liên hệ khẩn cấp\n\nTrực ca: 0900 000 000");
  await page.waitForTimeout(17000);
  app.process().kill("SIGKILL");
  await new Promise((r) => setTimeout(r, 1000));
  app = await electron.launch({ executablePath: require("electron"), args: [root, "--no-sandbox", "--use-mock-keychain"], env });
  page = await app.firstWindow();
  watch(page);
  await size();
  await page.locator(".tk-modal", { hasText: "Khôi phục tài liệu" }).waitFor({ timeout: 20000 });
  await shot("80-khoi-phuc-ban-nhap.png");
});

try {
  app.process().kill("SIGKILL");
} catch {}
await new Promise((r) => setTimeout(r, 1000));
rmSync(work, { recursive: true, force: true, maxRetries: 5, retryDelay: 300 });
console.log("Xong. Ảnh tại", path.relative(root, out));
