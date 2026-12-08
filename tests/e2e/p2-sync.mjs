#!/usr/bin/env node
// E2E SYNC-01: hai "máy" (hai thư mục dữ liệu ứng dụng) dùng chung một thư mục đồng bộ.
// Chạy: npm run build:all && xvfb-run -a node tests/e2e/p2-sync.mjs
import { existsSync, mkdirSync, mkdtempSync, readdirSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { createRequire } from "node:module";

// Kiểm thử gửi đường dẫn trực tiếp (không qua hộp thoại Mở): bật móc cấp quyền — chỉ có tác dụng ở bản chưa đóng gói.
process.env.TAKI_E2E_GRANT_ALL ??= "1";

const require = createRequire(import.meta.url);
const { _electron: electron } = require("playwright");
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const shots = path.join(root, "tests/e2e/.tmp/p2-sync");
mkdirSync(shots, { recursive: true });
const work = mkdtempSync(path.join(os.tmpdir(), "taki-p2sync-"));
const shared = path.join(work, "OneDrive (giả lập)");
mkdirSync(shared);
let failed = 0;
const check = (name, cond, extra = "") => {
  console.log(`${cond ? "PASS" : "FAIL"}  ${name}${extra ? " — " + extra : ""}`);
  if (!cond) failed++;
};

async function launch(name) {
  const env = { ...process.env, TAKI_USER_DATA: path.join(work, `ud-${name}`), TAKI_MULTI_INSTANCE: "1" };
  const app = await electron.launch({ executablePath: require("electron"), args: [root, "--no-sandbox", "--use-mock-keychain"], env });
  const page = await app.firstWindow();
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.waitForSelector(".sh-tabs, .home, body", { timeout: 30000 });
  // Thay hộp thoại chọn thư mục của hệ thống bằng thư mục dùng chung.
  await app.evaluate(({ dialog }, f) => {
    dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [f] });
  }, shared);
  const send = (e) => app.evaluate(({ BrowserWindow }, ev) => BrowserWindow.getAllWindows()[0].webContents.send("taki:event", ev), e);
  return { app, page, errors, send };
}

/**
 * Chờ tới khi `pred(kv profiles)` đúng, thăm dò từ Node.
 * KHÔNG truyền hàm điều kiện async cho page.waitForFunction: Playwright không chờ Promise của hàm điều kiện —
 * Promise luôn "truthy" nên nó trả về ngay (lỗi chập chờn trước đây của bài này).
 */
async function waitProfiles(page, pred, timeout = 20000) {
  const end = Date.now() + timeout;
  let last = null;
  while (Date.now() < end) {
    last = await page.evaluate(() => window.taki.kv.get("profiles"));
    if (pred(last)) return last;
    await new Promise((r) => setTimeout(r, 200));
  }
  console.log("Hết giờ chờ hồ sơ, trạng thái cuối:", JSON.stringify(last));
  return last;
}

async function openSyncSettings(m) {
  await m.send({ type: "menu", command: "settings" });
  await m.page.getByRole("button", { name: "Đồng bộ", exact: true }).click();
  await m.page.getByRole("heading", { name: "Đồng bộ", level: 1 }).waitFor();
}

// ---- Máy A: chọn thư mục, tạo hồ sơ, đổi chủ đề, đồng bộ ----
const a = await launch("a");
await openSyncSettings(a);
check("A: ban đầu đồng bộ tắt", (await a.page.getByTestId("sync-folder").textContent()).includes("Chưa chọn"));
await a.page.getByRole("button", { name: "Chọn thư mục…" }).click();
await a.page.getByTestId("sync-folder").filter({ hasText: shared }).waitFor({ timeout: 10000 });
await a.page.evaluate(() =>
  window.taki.kv.set("profiles", {
    version: 1,
    profiles: [{ id: "p-e2e", version: 1, name: "Công ty TNHH Hư Cấu Đồng Bộ", taxCode: "0100000001", address: "Số 9 Phố Thử", phone: "", email: "", signer: "", signerTitle: "", color: "#1A5FD6", logo: null, updatedAt: Date.now() }],
    defaultId: "p-e2e",
  }),
);
await a.page.evaluate(() => window.taki.settings.set({ theme: "dark" }));
await a.page.getByRole("button", { name: "Đồng bộ ngay" }).click();
await a.page.getByTestId("sync-last").filter({ hasText: "gửi" }).waitFor({ timeout: 15000 });
const syncRoot = path.join(shared, "TAKI Office Sync");
// "gửi" có thể đến từ lượt đồng bộ trước (do đổi cài đặt) trong khi hồ sơ còn đang ghi (tệp .tmp rồi đổi tên) → chờ tối đa 10 giây.
const layoutOk = () => existsSync(path.join(syncRoot, "format.json")) && existsSync(path.join(syncRoot, "items", "profiles")) && readdirSync(path.join(syncRoot, "items", "profiles")).includes("p-e2e.json");
for (let i = 0; i < 50 && !layoutOk(); i++) await new Promise((r) => setTimeout(r, 200));
check("A: tạo bố cục thư mục đồng bộ", layoutOk());
await a.page.screenshot({ path: path.join(shots, "a-dong-bo.png") });
check("A: không lỗi JavaScript", a.errors.length === 0, a.errors.join(" | "));
await a.app.close();

// ---- Máy B: chọn cùng thư mục → nhận hồ sơ và chủ đề ----
const b = await launch("b");
await openSyncSettings(b);
await b.page.getByRole("button", { name: "Chọn thư mục…" }).click();
// Hồ sơ và "hồ sơ mặc định" là hai mục đồng bộ riêng: đợi cả hai về (có thể khác lượt).
const prof = await waitProfiles(b.page, (s) => s?.profiles?.[0]?.name === "Công ty TNHH Hư Cấu Đồng Bộ" && s?.defaultId === "p-e2e");
check("B: nhận hồ sơ doanh nghiệp từ A", prof?.profiles?.[0]?.name === "Công ty TNHH Hư Cấu Đồng Bộ" && prof?.defaultId === "p-e2e", JSON.stringify(prof)?.slice(0, 200));
await b.page.waitForFunction(() => document.documentElement.getAttribute("data-theme") === "dark", null, { timeout: 10000 });
check("B: chủ đề tối áp dụng ngay sau khi nhận", true);
const rows = await b.page.getByRole("table", { name: "Các máy đã đồng bộ" }).locator("tr").count();
check("B: thấy hai máy đã đồng bộ", rows === 2, `số dòng ${rows}`);
await b.page.screenshot({ path: path.join(shots, "b-nhan.png") });

// B sửa hồ sơ → tự đồng bộ sau ~3 giây (không bấm nút)
await b.page.evaluate(async () => {
  const s = await window.taki.kv.get("profiles");
  s.profiles[0].name = "Hư Cấu Đồng Bộ (B sửa)";
  await window.taki.kv.set("profiles", s);
});
await new Promise((r) => setTimeout(r, 6000));
const file = path.join(syncRoot, "items", "profiles", "p-e2e.json");
const { readFileSync } = await import("node:fs");
check("B: thay đổi tự đẩy lên thư mục sau khi ngừng sửa", readFileSync(file, "utf8").includes("B sửa"));
check("B: không lỗi JavaScript", b.errors.length === 0, b.errors.join(" | "));
await b.app.close();

// ---- Máy A khởi động lại: đồng bộ lúc khởi động nhận bản của B ----
const a2 = await launch("a");
const a2prof = await waitProfiles(a2.page, (s) => s?.profiles?.[0]?.name === "Hư Cấu Đồng Bộ (B sửa)");
check("A: đồng bộ lúc khởi động nhận bản sửa của B", a2prof?.profiles?.[0]?.name === "Hư Cấu Đồng Bộ (B sửa)", JSON.stringify(a2prof)?.slice(0, 200));
await a2.app.close();

console.log(failed ? `\n${failed} kiểm tra THẤT BẠI` : "\nSYNC-01 E2E đạt");
process.exit(failed ? 1 : 0);
