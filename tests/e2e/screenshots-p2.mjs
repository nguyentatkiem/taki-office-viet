#!/usr/bin/env node
// Chụp ảnh cho docs/HUONG_DAN_SU_DUNG.md phần P2 (docs/images/100–107) từ ứng dụng thật.
// Dữ liệu hoàn toàn hư cấu; khóa ký danh mục sinh lúc chạy (không có khóa bí mật nào trong repo).
// Chạy: npm run build:all && xvfb-run -a node tests/e2e/screenshots-p2.mjs
// Ảnh đẹp hơn (tên máy, đường dẫn tự nhiên, chính sách ở /etc), cần quyền root trên Linux:
//   sudo SHOT_NICE=1 unshare -u sh -c 'hostname MAY-KINHDOANH-02 && xvfb-run -a node tests/e2e/screenshots-p2.mjs'
// Khi SHOT_NICE=1, script tạo rồi XÓA /etc/taki-office, /home/tranthib/OneDrive - Công ty Ví Dụ và /mnt/o-chung.
import { createHash, generateKeyPairSync, sign } from "node:crypto";
import http from "node:http";
import { mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { createRequire } from "node:module";

// Kiểm thử gửi đường dẫn trực tiếp (không qua hộp thoại Mở): bật móc cấp quyền — chỉ có tác dụng ở bản chưa đóng gói.
process.env.TAKI_E2E_GRANT_ALL ??= "1";

const require = createRequire(import.meta.url);
const { _electron: electron, chromium } = require("playwright");
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const out = path.join(root, "docs/images");
const work = mkdtempSync(path.join(os.tmpdir(), "taki-shot-p2-"));
const W = 1440;
const H = 900;
let failed = 0;
const NICE = process.env.SHOT_NICE === "1";
const SYS_POLICY_DIR = "/etc/taki-office";
const SYNC_DIR = NICE ? "/home/tranthib/OneDrive - Công ty Ví Dụ" : path.join(work, "OneDrive - Công ty Ví Dụ");
const SHARED_DIR = NICE ? "/mnt/o-chung/Phòng Kinh doanh" : path.join(work, "Ổ chung phòng Kinh doanh");
const cleanupNice = () => {
  if (!NICE) return;
  for (const d of [SYS_POLICY_DIR, "/home/tranthib", "/mnt/o-chung"]) rmSync(d, { recursive: true, force: true });
};
cleanupNice();

async function launch(name, { policy, settings, env: extra } = {}) {
  const ud = path.join(work, `ud-${name}`);
  mkdirSync(ud, { recursive: true });
  if (settings) writeFileSync(path.join(ud, "settings.json"), JSON.stringify({ schemaVersion: 1, ...settings }));
  const env = { ...process.env, TAKI_USER_DATA: ud, TAKI_MULTI_INSTANCE: "1", ...extra };
  if (policy && NICE) {
    // Vị trí thật của chính sách trên Linux — ứng dụng tự đọc, không cần biến môi trường.
    mkdirSync(SYS_POLICY_DIR, { recursive: true });
    writeFileSync(path.join(SYS_POLICY_DIR, "policy.json"), JSON.stringify(policy, null, 2));
  } else if (policy) {
    const pf = path.join(work, `${name}-policy.json`);
    writeFileSync(pf, JSON.stringify(policy));
    env.TAKI_POLICY_FILE = pf;
  }
  const app = await electron.launch({ executablePath: require("electron"), args: [root, "--no-sandbox", "--use-mock-keychain"], env });
  const page = await app.firstWindow();
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await app.evaluate(({ BrowserWindow }, s) => BrowserWindow.getAllWindows()[0].setContentSize(s.W, s.H), { W, H });
  await page.waitForSelector(".sh-status", { timeout: 30000 });
  const send = (ev) => app.evaluate(({ BrowserWindow }, e) => BrowserWindow.getAllWindows()[0].webContents.send("taki:event", e), ev);
  return { app, page, errors, send };
}

/** Ảnh tài liệu: ẩn thông báo nổi (bằng CSS, không gỡ nút DOM do React quản lý). */
async function shot(page, file) {
  await page.addStyleTag({ content: ".sh-toasts{visibility:hidden!important}" });
  await page.waitForTimeout(250);
  await page.screenshot({ path: path.join(out, file) });
  await page.evaluate(() => document.querySelectorAll("style").forEach((s) => s.textContent?.includes(".sh-toasts{visibility:hidden") && s.remove()));
  console.log("ẢNH ", file);
}

async function scene(name, fn) {
  try {
    await fn();
  } catch (e) {
    failed++;
    console.log("LỖI ", name, "—", String(e.message).split("\n")[0]);
  }
}

const openSettings = async (m, section) => {
  await m.send({ type: "menu", command: "settings" });
  await m.page.locator(".st-item", { hasText: section }).first().click();
};

// ---------- 100–101 · Chính sách tổ chức ----------
await scene("tổ chức", async () => {
  const m = await launch("org", {
    policy: {
      schemaVersion: 1,
      organization: { name: "Công ty TNHH Ví Dụ", supportContact: "Phòng IT — máy lẻ 123, it@vidu.example" },
      ai: { enabled: false },
      settings: { autosaveRecoverySeconds: 30, locale: "vi" },
      features: { disabled: ["VN-06"] },
      integrations: { allowMcpRegister: false },
      profile: { locked: true, profiles: [{ id: "vd", name: "Công ty TNHH Ví Dụ", taxCode: "0100000001", address: "Số 1 Phố Ví Dụ, Hà Nội" }] },
    },
  });
  await openSettings(m, "Tổ chức");
  await m.page.getByRole("heading", { name: "Tổ chức", level: 1 }).waitFor();
  await shot(m.page, "100-to-chuc.png");
  await openSettings(m, "Trợ lý AI");
  await m.page.waitForTimeout(500);
  await shot(m.page, "101-to-chuc-khoa-ai.png");
  await m.app.close();
  rmSync(SYS_POLICY_DIR, { recursive: true, force: true });
});

// ---------- 102–103 · Kho mẫu trực tuyến ----------
await scene("kho mẫu", async () => {
  // Ảnh xem trước hư cấu dựng bằng Chromium.
  const browser = await chromium.launch();
  const pv = await browser.newPage({ viewport: { width: 640, height: 400 } });
  const thumb = async (title, color, lines) => {
    await pv.setContent(`<body style="margin:0;font-family:sans-serif;background:#eef1f6;display:grid;place-items:center;height:400px">
      <div style="width:520px;height:330px;background:#fff;border-radius:8px;box-shadow:0 2px 10px #0002;padding:28px;box-sizing:border-box">
      <div style="height:10px;width:120px;background:${color};border-radius:3px;margin-bottom:18px"></div>
      <div style="font-size:26px;font-weight:700;color:#1f2937;margin-bottom:14px">${title}</div>
      ${lines.map((w) => `<div style="height:9px;width:${w}%;background:#d9dee7;border-radius:3px;margin:11px 0"></div>`).join("")}
      </div></body>`);
    return pv.screenshot();
  };
  const files = {
    "bao-gia": { src: "taki/templates/bao-gia.docx", kind: "docx", name: "Báo giá dịch vụ", category: "Kinh doanh", desc: "Báo giá có bảng hạng mục, thuế VAT, chữ ký", png: await thumb("BÁO GIÁ", "#1a5fd6", [90, 70, 85, 60, 75]) },
    "thu-chi": { src: "taki/templates/thu-chi.xlsx", kind: "xlsx", name: "Sổ thu chi tháng", category: "Kế toán", desc: "Theo dõi thu, chi, tồn quỹ theo ngày", png: await thumb("SỔ THU CHI", "#1e8e3e", [95, 95, 95, 95, 95]) },
    "bao-cao-tuan": { src: "taki/templates/bao-cao-tuan.pptx", kind: "pptx", name: "Báo cáo tuần", category: "Nội bộ", desc: "Slide báo cáo kết quả và kế hoạch tuần", png: await thumb("BÁO CÁO TUẦN", "#e8710a", [60, 80, 50]) },
  };
  await browser.close();
  const { publicKey, privateKey } = generateKeyPairSync("ed25519");
  const routes = new Map();
  const templates = [];
  for (const [id, f] of Object.entries(files)) {
    const bytes = readFileSync(path.join(root, f.src));
    routes.set(`/mau/files/${id}.${f.kind}`, bytes);
    routes.set(`/mau/previews/${id}.png`, f.png);
    templates.push({ id, version: "1.0.0", name: f.name, category: f.category, kind: f.kind, description: f.desc, file: `files/${id}.${f.kind}`, sha256: createHash("sha256").update(bytes).digest("hex"), size: bytes.byteLength, preview: `previews/${id}.png` });
  }
  const catalog = Buffer.from(JSON.stringify({ schemaVersion: 1, name: "Mẫu văn phòng Ví Dụ", publisher: "Phòng Hành chính — Công ty TNHH Ví Dụ", updated: "2026-12-02", publicKey: Buffer.from(publicKey.export({ format: "der", type: "spki" }).subarray(-32)).toString("base64"), templates }));
  routes.set("/mau/catalog.json", catalog);
  routes.set("/mau/catalog.json.sig", Buffer.from(sign(null, catalog, privateKey).toString("base64")));
  const server = http.createServer((req, res) => {
    const b = routes.get(req.url ?? "");
    if (b) res.writeHead(200).end(b);
    else res.writeHead(404).end();
  });
  await new Promise((ok) => server.listen(0, "127.0.0.1", ok));
  const url = `http://127.0.0.1:${server.address().port}/mau/catalog.json`;

  const m = await launch("tpl");
  await m.page.locator(".hm-nav", { hasText: "Kho mẫu" }).click();
  await m.page.getByRole("tab", { name: "Trực tuyến" }).click();
  await m.page.getByRole("button", { name: "Thêm danh mục" }).click();
  await m.page.getByLabel("Địa chỉ danh mục").fill(url);
  await m.page.getByRole("button", { name: "Kiểm tra" }).click();
  await m.page.locator(".ot-fp").waitFor();
  await shot(m.page, "102-kho-mau-them-danh-muc.png");
  await m.page.getByRole("button", { name: "Tin khóa này và thêm" }).click();
  await m.page.locator(".ot-meta", { hasText: "chữ ký hợp lệ" }).waitFor();
  await m.page.getByRole("button", { name: "Cài mẫu Báo giá dịch vụ" }).click();
  await m.page.getByRole("button", { name: "Gỡ mẫu Báo giá dịch vụ" }).waitFor();
  await m.page.waitForFunction(() => [...document.querySelectorAll("img.ot-img")].every((i) => i.complete && i.naturalWidth > 0));
  await shot(m.page, "103-kho-mau-truc-tuyen.png");
  await m.app.close();
  server.close();
});

// ---------- 104 · Đồng bộ ----------
await scene("đồng bộ", async () => {
  const shared = SYNC_DIR;
  mkdirSync(shared, { recursive: true });
  const pickFolder = (m) => m.app.evaluate(({ dialog }, f) => (dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [f] })), shared);
  const openSync = async (m) => {
    await openSettings(m, "Đồng bộ");
    await m.page.getByRole("heading", { name: "Đồng bộ", level: 1 }).waitFor();
  };
  const a = await launch("sync-a");
  await pickFolder(a);
  await openSync(a);
  await a.page.getByRole("button", { name: "Chọn thư mục…" }).click();
  await a.page.evaluate(() =>
    window.taki.kv.set("profiles", {
      version: 1,
      profiles: [{ id: "vd", version: 1, name: "Công ty TNHH Ví Dụ", taxCode: "0100000001", address: "Số 1 Phố Ví Dụ, Hà Nội", phone: "024 0000 0000", email: "lienhe@vidu.example", signer: "Nguyễn Văn A", signerTitle: "Giám đốc", color: "#1A5FD6", logo: null, updatedAt: Date.now() }],
      defaultId: "vd",
    }),
  );
  await a.page.getByRole("button", { name: "Đồng bộ ngay" }).click();
  await a.page.getByTestId("sync-last").filter({ hasText: "gửi" }).waitFor({ timeout: 15000 });
  await a.app.close();
  // Đặt tên máy A dễ đọc trong ảnh (tên thật lấy từ hostname).
  const devDir = path.join(shared, "TAKI Office Sync", "devices");
  for (const f of readdirSync(devDir)) {
    const p = path.join(devDir, f);
    writeFileSync(p, JSON.stringify({ ...JSON.parse(readFileSync(p, "utf8")), name: "MAY-KETOAN-01" }));
  }
  const b = await launch("sync-b");
  await pickFolder(b);
  await openSync(b);
  await b.page.getByRole("button", { name: "Chọn thư mục…" }).click();
  // Thăm dò từ Node: page.waitForFunction không chờ hàm điều kiện async.
  for (let end = Date.now() + 15000; Date.now() < end; await new Promise((r) => setTimeout(r, 200))) {
    if (((await b.page.evaluate(() => window.taki.kv.get("profiles")))?.profiles ?? []).length === 1) break;
  }
  await b.page.getByRole("table", { name: "Các máy đã đồng bộ" }).locator("tr", { hasText: "MAY-KETOAN-01" }).waitFor();
  await shot(b.page, "104-dong-bo.png");
  await b.app.close();
});

// ---------- 105–107 · Cộng tác ----------
await scene("cộng tác", async () => {
  const shared = SHARED_DIR;
  mkdirSync(shared, { recursive: true });
  const doc = path.join(shared, "Kế hoạch tuần 49.md");
  writeFileSync(doc, "# Kế hoạch tuần 49\n\n- Gửi báo giá cho khách hàng Ví Dụ\n- Chốt lịch họp quý\n- Cập nhật sổ thu chi\n");
  const open = (m, p) => m.send({ type: "open-paths", paths: [p] });
  const a = await launch("collab-a", { settings: { displayName: "Nguyễn Văn A" } });
  await open(a, doc);
  await a.page.waitForSelector(".sh-status-path", { timeout: 20000 });
  await a.page.waitForTimeout(800);
  const b = await launch("collab-b", { settings: { displayName: "Trần Thị B" } });
  await open(b, doc);
  await b.page.getByRole("dialog").waitFor({ timeout: 20000 });
  await shot(b.page, "105-cong-tac-hop-thoai.png");
  await b.page.getByRole("dialog").getByRole("button", { name: "Mở chỉ đọc" }).click();
  await b.page.waitForSelector(".sh-chip.is-ro", { timeout: 20000 });
  await b.page.getByTestId("collab-presence").waitFor({ timeout: 20000 });
  await shot(b.page, "106-cong-tac-chi-doc.png");
  await openSettings(b, "Lưu và khôi phục");
  await b.page.waitForTimeout(400);
  await shot(b.page, "107-ten-hien-thi.png");
  await a.app.close();
  await b.app.close();
});

cleanupNice();
console.log(failed ? `\n${failed} cảnh LỖI` : "\nĐã chụp xong ảnh P2");
process.exit(failed ? 1 : 0);
