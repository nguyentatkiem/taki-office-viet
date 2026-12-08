#!/usr/bin/env node
// E2E TPL-01 · Kho mẫu trực tuyến trên ứng dụng thật: danh mục ký Ed25519 phục vụ từ máy chủ loopback,
// thêm danh mục (đối chiếu dấu vân tay), cài mẫu, tạo tài liệu từ mẫu đã cài, gỡ; chính sách tắt kho trực tuyến.
// Chạy: npm run build:all && xvfb-run -a node tests/e2e/p2-templates.mjs
import { createHash, generateKeyPairSync, sign } from "node:crypto";
import http from "node:http";
import { mkdirSync, mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { createRequire } from "node:module";

// Kiểm thử gửi đường dẫn trực tiếp (không qua hộp thoại Mở): bật móc cấp quyền — chỉ có tác dụng ở bản chưa đóng gói.
process.env.TAKI_E2E_GRANT_ALL ??= "1";

const require = createRequire(import.meta.url);
const { _electron: electron } = require("playwright");
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const shots = path.join(root, "tests/e2e/.tmp/p2-templates");
mkdirSync(shots, { recursive: true });
const work = mkdtempSync(path.join(os.tmpdir(), "taki-p2t-"));
let failed = 0;
const check = (name, cond, extra = "") => {
  console.log(`${cond ? "PASS" : "FAIL"}  ${name}${extra ? " — " + extra : ""}`);
  if (!cond) failed++;
};

// --- Danh mục hư cấu, khóa sinh lúc chạy (không có khóa bí mật nào trong repo) ---
const { publicKey, privateKey } = generateKeyPairSync("ed25519");
const pub = Buffer.from(publicKey.export({ format: "der", type: "spki" }).subarray(-32)).toString("base64");
const docx = readFileSync(path.join(root, "taki/templates/bao-gia.docx"));
const png = Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==", "base64");
const catalog = Buffer.from(
  JSON.stringify({
    schemaVersion: 1,
    name: "Mẫu Công ty Hư Cấu",
    publisher: "Phòng Hành chính Hư Cấu",
    updated: "2026-12-02",
    publicKey: pub,
    templates: [{ id: "bao-gia-hu-cau", version: "1.0.0", name: "Báo giá Hư Cấu", category: "Kinh doanh", kind: "docx", description: "Mẫu thử E2E", file: "files/bao-gia.docx", sha256: createHash("sha256").update(docx).digest("hex"), size: docx.byteLength, preview: "previews/bao-gia.png" }],
  }),
);
const routes = new Map([
  ["/cat/catalog.json", catalog],
  ["/cat/catalog.json.sig", Buffer.from(sign(null, catalog, privateKey).toString("base64"))],
  ["/cat/files/bao-gia.docx", docx],
  ["/cat/previews/bao-gia.png", png],
]);
const server = http.createServer((req, res) => {
  const b = routes.get(req.url ?? "");
  if (!b) res.writeHead(404).end();
  else if (b.fail) req.socket.destroy(); // giả mất kết nối
  else res.writeHead(200).end(b);
});
await new Promise((ok) => server.listen(0, "127.0.0.1", ok));
const catUrl = `http://127.0.0.1:${server.address().port}/cat/catalog.json`;

async function launch(name, policy) {
  const env = { ...process.env, TAKI_USER_DATA: path.join(work, name), TAKI_MULTI_INSTANCE: "1", TAKI_E2E_SAVE_DIR: path.join(work, "out") };
  if (policy) {
    const pf = path.join(work, `${name}-policy.json`);
    writeFileSync(pf, JSON.stringify(policy));
    env.TAKI_POLICY_FILE = pf;
  }
  const app = await electron.launch({ executablePath: require("electron"), args: [root, "--no-sandbox", "--use-mock-keychain"], env });
  const page = await app.firstWindow();
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].setContentSize(1440, 900));
  await page.waitForLoadState("domcontentloaded");
  try {
    await page.locator(".hm-nav", { hasText: "Kho mẫu" }).click({ timeout: 30000 });
  } catch (e) {
    await page.screenshot({ path: path.join(shots, `loi-khoi-dong-${name}.png`) });
    console.log("Lỗi khởi động", name, errors.join(" | "));
    throw e;
  }
  return { app, page, errors };
}

const step = async (page, name, fn) => {
  try {
    await fn();
  } catch (e) {
    check(name, false, String(e.message).split("\n")[0]);
    await page.screenshot({ path: path.join(shots, `loi-${name.replace(/\W+/g, "_")}.png`) }).catch(() => undefined);
  }
};

// 1) Người dùng tự thêm danh mục (TOFU) → cài → dùng → gỡ.
{
  const { app, page, errors } = await launch("user");
  await step(page, "Thêm danh mục, đối chiếu dấu vân tay", async () => {
    await page.getByRole("tab", { name: "Trực tuyến" }).click();
    await page.getByRole("button", { name: "Thêm danh mục" }).click();
    await page.getByLabel("Địa chỉ danh mục").fill(catUrl);
    await page.getByRole("button", { name: "Kiểm tra" }).click();
    await page.locator(".ot-fp").waitFor();
    check("Hộp thoại hiện dấu vân tay khóa", /^([0-9A-F]{4} ){7}[0-9A-F]{4}$/.test((await page.locator(".ot-fp").textContent()) ?? ""));
    await page.screenshot({ path: path.join(shots, "them-danh-muc.png") });
    await page.getByRole("button", { name: "Tin khóa này và thêm" }).click();
    await page.locator(".ot-meta", { hasText: "chữ ký hợp lệ" }).waitFor();
    check("Danh mục hiện sau khi tin khóa", (await page.locator("[data-entry]").count()) === 1);
  });
  await step(page, "Cài mẫu", async () => {
    await page.getByRole("button", { name: "Cài mẫu Báo giá Hư Cấu" }).click();
    await page.getByRole("button", { name: "Gỡ mẫu Báo giá Hư Cấu" }).waitFor();
    await page.screenshot({ path: path.join(shots, "da-cai.png") });
    await page.getByRole("tab", { name: "Có sẵn" }).click();
    check("Mẫu đã cài hiện trong thẻ Có sẵn kèm nguồn", (await page.locator(".hm-tpl", { hasText: "Mẫu Công ty Hư Cấu" }).count()) === 1);
    check("Ảnh xem trước của mẫu đã cài", (await page.locator(".hm-tpl img.ot-img").count()) === 1);
  });
  await step(page, "Tạo tài liệu từ mẫu đã cài", async () => {
    await page.getByRole("button", { name: "Sử dụng mẫu Báo giá Hư Cấu" }).click();
    await page.locator("section.sh-view:not([hidden]) .ProseMirror").first().waitFor({ timeout: 20000 });
    check("Mở trình Word với nội dung mẫu", ((await page.locator("section.sh-view:not([hidden]) .ProseMirror").first().textContent()) ?? "").length > 20);
  });
  await step(page, "Mất mạng → dùng bản đệm", async () => {
    // "Sử dụng" đã mở tab Word — quay về tab Trang chủ trước.
    await page.locator(".sh-tab-home").click();
    await page.locator(".hm-nav", { hasText: "Kho mẫu" }).click();
    // Mất mạng thật: máy chủ không trả lời được (không phải 404).
    routes.set("/cat/catalog.json", { fail: true });
    try {
      await page.getByRole("tab", { name: "Trực tuyến" }).click();
      await page.locator(".tk-banner", { hasText: "Đang dùng danh mục lưu lúc" }).waitFor();
      check("Báo đang dùng danh mục đệm", true);
      check("Vẫn thấy mẫu từ bản đệm", (await page.locator("[data-entry]").count()) === 1);
    } finally {
      routes.set("/cat/catalog.json", catalog);
    }
  });
  await step(page, "Gỡ mẫu", async () => {
    await page.getByRole("button", { name: "Tải lại" }).click();
    await page.getByRole("button", { name: "Gỡ mẫu Báo giá Hư Cấu" }).click();
    await page.getByRole("button", { name: "Cài mẫu Báo giá Hư Cấu" }).waitFor();
    await page.getByRole("tab", { name: "Có sẵn" }).click();
    check("Mẫu đã gỡ khỏi Kho mẫu", (await page.locator(".hm-tpl", { hasText: "Mẫu Công ty Hư Cấu" }).count()) === 0);
  });
  check("Không có lỗi JavaScript (người dùng)", errors.length === 0, errors.join(" | "));
  await app.close();
}

// 2) Chính sách: danh mục + khóa do tổ chức cấp (không cần TOFU), cấm danh mục riêng.
{
  const { app, page, errors } = await launch("org", { organization: { name: "Công ty Hư Cấu" }, templates: { catalogs: [{ name: "Kho tổ chức", url: catUrl }], trustedKeys: [pub], allowUserCatalogs: false } });
  await step(page, "Danh mục tổ chức", async () => {
    await page.getByRole("tab", { name: "Trực tuyến" }).click();
    await page.locator(".ot-meta", { hasText: "chữ ký hợp lệ" }).waitFor();
    check("Danh mục tổ chức tải được bằng khóa trong chính sách", (await page.locator("[data-entry]").count()) === 1);
    check("Không có nút Thêm danh mục", (await page.getByRole("button", { name: "Thêm danh mục" }).count()) === 0);
  });
  check("Không có lỗi JavaScript (tổ chức)", errors.length === 0, errors.join(" | "));
  await app.close();
}

// 3) Chính sách tắt kho trực tuyến.
{
  const { app, page, errors } = await launch("off", { organization: { name: "Công ty Hư Cấu" }, templates: { allowOnline: false } });
  await step(page, "Tổ chức tắt kho trực tuyến", async () => {
    await page.getByRole("tab", { name: "Trực tuyến" }).click();
    await page.locator(".tk-banner", { hasText: "Tổ chức của bạn đã tắt kho mẫu trực tuyến" }).waitFor();
    check("Hiện lý do tổ chức tắt", true);
    await page.screenshot({ path: path.join(shots, "to-chuc-tat.png") });
  });
  check("Không có lỗi JavaScript (tắt)", errors.length === 0, errors.join(" | "));
  await app.close();
}

server.close();
console.log(failed ? `\n${failed} kiểm tra THẤT BẠI` : "\nP2 Kho mẫu trực tuyến E2E đạt");
process.exit(failed ? 1 : 0);
