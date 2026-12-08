#!/usr/bin/env node
// E2E ORG-01 · chính sách tổ chức trên ứng dụng thật (bản chưa đóng gói đọc TAKI_POLICY_FILE).
// Chạy: npm run build:all && xvfb-run -a node tests/e2e/p2-org.mjs
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { createRequire } from "node:module";

// Kiểm thử gửi đường dẫn trực tiếp (không qua hộp thoại Mở): bật móc cấp quyền — chỉ có tác dụng ở bản chưa đóng gói.
process.env.TAKI_E2E_GRANT_ALL ??= "1";

const require = createRequire(import.meta.url);
const { _electron: electron } = require("playwright");
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const shots = path.join(root, "tests/e2e/.tmp/p2-org");
mkdirSync(shots, { recursive: true });
const work = mkdtempSync(path.join(os.tmpdir(), "taki-p2org-"));
let failed = 0;
const check = (name, cond, extra = "") => {
  console.log(`${cond ? "PASS" : "FAIL"}  ${name}${extra ? " — " + extra : ""}`);
  if (!cond) failed++;
};

const policyFile = path.join(work, "policy.json");
writeFileSync(
  policyFile,
  JSON.stringify({
    schemaVersion: 1,
    organization: { name: "Công ty TNHH Ví Dụ", supportContact: "it@vidu.example" },
    ai: { enabled: false },
    settings: { autosaveRecoverySeconds: 45, locale: "vi" },
    features: { disabled: ["VN-06", "PDF-05"] },
    integrations: { allowMcpRegister: false },
    profile: { locked: true, profiles: [{ id: "hn", name: "Công ty TNHH Ví Dụ", taxCode: "0100000001" }] },
    khoaLa: true,
  }),
);

async function launch(extraEnv) {
  const env = { ...process.env, TAKI_USER_DATA: path.join(work, `ud-${Math.random().toString(36).slice(2)}`), TAKI_MULTI_INSTANCE: "1", ...extraEnv };
  const app = await electron.launch({ executablePath: require("electron"), args: [root, "--no-sandbox", "--use-mock-keychain"], env });
  const page = await app.firstWindow();
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].setContentSize(1440, 900));
  await page.waitForSelector(".hm-cards", { timeout: 20000 });
  sendMenu = (command) => app.evaluate(({ BrowserWindow }, c) => BrowserWindow.getAllWindows()[0].webContents.send("taki:event", { type: "menu", command: c }), command);
  return { app, page, errors };
}
let sendMenu = async () => undefined;
const shot = (page, n) => page.screenshot({ path: path.join(shots, n) });
const openSettings = async (page, section) => {
  // Lệnh menu “Cài đặt” mở từ bất kỳ tab nào (kể cả tab công cụ, nơi không có thanh điều hướng Trang chủ).
  await sendMenu("settings");
  await page.locator(".st-item", { hasText: section }).waitFor();
  await page.locator(".st-item", { hasText: section }).click();
};
const step = async (page, name, fn) => {
  try {
    await fn();
  } catch (e) {
    check(name, false, String(e.message).split("\n")[0]);
    await shot(page, `loi-${name.replace(/\W+/g, "_")}.png`).catch(() => undefined);
  }
};

// ---------- Có chính sách ----------
{
  const { app, page, errors } = await launch({ TAKI_POLICY_FILE: policyFile });

  await step(page, "Cài đặt → Tổ chức", async () => {
    await openSettings(page, "Tổ chức");
    const body = page.locator(".st-body");
    await body.locator("text=Công ty TNHH Ví Dụ").first().waitFor();
    const text = await body.innerText();
    check("Tổ chức: tên, nguồn tệp, hạn chế", text.includes("it@vidu.example") && text.includes(policyFile) && text.includes("Trợ lý AI bị tắt."));
    check("Tổ chức: cảnh báo khóa lạ", text.includes("khoaLa"));
    await shot(page, "org-settings.png");
  });

  await step(page, "Cài đặt ép buộc", async () => {
    await page.locator(".st-item", { hasText: "Lưu và khôi phục" }).click();
    const sel = page.locator('select[aria-label="Chu kỳ lưu bản nháp"]');
    check("Chu kỳ nháp bị khóa ở 45 giây", (await sel.isDisabled()) && (await sel.inputValue()) === "45");
    check("Nhãn Do tổ chức quản lý", (await page.locator(".tk-orglock").count()) > 0);
  });

  await step(page, "AI bị tắt (Main)", async () => {
    await page.locator(".st-item", { hasText: "Trợ lý AI" }).click();
    check("Mục AI báo tổ chức tắt", (await page.locator(".st-body").innerText()).includes("Tổ chức của bạn đã tắt Trợ lý AI"));
    const st = await page.evaluate(() => window.taki.ai.status());
    check("ai.status từ Main: tắt", st.enabled === false && /Tổ chức/.test(st.reason ?? ""));
    const r = await page.evaluate(() => window.taki.ai.test({ provider: "ollama" }));
    check("ai.test bị Main từ chối", r.ok === false && r.error.detail === "aiOrgDisabled");
    // Renderer cố ghi aiConfig bật → Main từ chối.
    const rejected = await page.evaluate(async () => {
      try {
        await window.taki.settings.set({ aiConfig: { enabled: true, provider: "ollama", baseUrl: "http://127.0.0.1:11434", model: "x", cloudConsent: false } });
        return false;
      } catch (e) {
        return /aiOrgDisabled/.test(String(e));
      }
    });
    check("settings.set bật AI bị từ chối", rejected);
  });

  await step(page, "Ghi cài đặt khóa bị bỏ qua", async () => {
    const s = await page.evaluate(() => window.taki.settings.set({ autosaveRecoverySeconds: 10 }));
    check("autosaveRecoverySeconds vẫn 45", s.autosaveRecoverySeconds === 45);
  });

  await step(page, "MCP bị cấm", async () => {
    const r = await page.evaluate(() => window.taki.integrations.register("claude"));
    check("integrations.register bị từ chối", r.ok === false && r.error.detail === "orgMcpBlocked");
  });

  await step(page, "Hồ sơ khóa", async () => {
    const rejected = await page.evaluate(async () => {
      try {
        await window.taki.kv.set("profiles", { version: 1, profiles: [], defaultId: null });
        return false;
      } catch (e) {
        return /orgProfilesLocked/.test(String(e));
      }
    });
    check("kv.set profiles bị từ chối", rejected);
  });

  await step(page, "Công cụ bị tắt", async () => {
    await page.locator(".hm-nav", { hasText: "Công cụ" }).click();
    const recon = page.locator(".hm-tool", { hasText: "Đối soát và báo cáo" });
    check("Đối soát bị tắt kèm lý do", (await recon.isDisabled()) && (await recon.innerText()).includes("Tổ chức của bạn đã tắt"));
    const profile = page.locator(".hm-tool", { hasText: "Hồ sơ và điền mẫu" });
    await profile.click();
    const pick = page.locator("section.sh-view:not([hidden]) .pr-profile-pick select");
    await pick.waitFor();
    check("Hồ sơ tổ chức là mặc định, có nhãn", (await pick.inputValue()) === "org:hn" && (await pick.innerText()).includes("của tổ chức"));
    check("Quản lý hồ sơ bị tắt", await page.locator("section.sh-view:not([hidden]) button", { hasText: "Quản lý hồ sơ" }).isDisabled());
    await shot(page, "org-profile.png");
  });

  await step(page, "Năng lực bản build", async () => {
    await openSettings(page, "Năng lực bản build");
    const row = page.locator("tr", { hasText: "PDF-05" });
    check("PDF-05 hiện bị tổ chức tắt", (await row.innerText()).includes("Tổ chức của bạn đã tắt"));
  });

  const real = errors.filter((e) => !/Autofill|DevTools|ResizeObserver loop/i.test(e));
  check("Không có lỗi JavaScript (có chính sách)", real.length === 0, real.slice(0, 3).join(" | "));
  try {
    app.process().kill("SIGKILL");
  } catch {}
}

// ---------- Tệp chính sách hỏng → đóng ----------
{
  writeFileSync(policyFile, "{ ai: ");
  const { app, page, errors } = await launch({ TAKI_POLICY_FILE: policyFile });
  await step(page, "Chính sách hỏng", async () => {
    const st = await page.evaluate(() => window.taki.ai.status());
    check("JSON hỏng → AI tắt", st.enabled === false && /Tổ chức/.test(st.reason ?? ""));
    await openSettings(page, "Tổ chức");
    check("Lỗi hiện trong khung đỏ", (await page.locator(".tk-banner-error").innerText()).includes("JSON không hợp lệ"));
    await shot(page, "org-broken.png");
  });
  const real = errors.filter((e) => !/Autofill|DevTools|ResizeObserver loop/i.test(e));
  check("Không có lỗi JavaScript (chính sách hỏng)", real.length === 0, real.slice(0, 3).join(" | "));
  try {
    app.process().kill("SIGKILL");
  } catch {}
}

// ---------- Không có chính sách ----------
{
  const { app, page } = await launch({ TAKI_POLICY_FILE: path.join(work, "khong-co.json") });
  await step(page, "Không có chính sách", async () => {
    await openSettings(page, "Tổ chức");
    check("Tổ chức: hướng dẫn IT", (await page.locator(".st-body").innerText()).includes("Máy này không có chính sách tổ chức"));
    await page.locator(".hm-nav", { hasText: "Công cụ" }).click();
    check("Đối soát bật lại", !(await page.locator(".hm-tool", { hasText: "Đối soát và báo cáo" }).isDisabled()));
  });
  try {
    app.process().kill("SIGKILL");
  } catch {}
}

await new Promise((r) => setTimeout(r, 1000));
rmSync(work, { recursive: true, force: true, maxRetries: 5, retryDelay: 300 });
console.log(failed ? `\n${failed} kiểm tra thất bại · ảnh: ${path.relative(root, shots)}` : `\nP2 ORG E2E đạt · ảnh: ${path.relative(root, shots)}`);
process.exit(failed ? 1 : 0);
