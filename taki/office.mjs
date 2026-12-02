#!/usr/bin/env node
// TAKI Office Việt — trình cài đặt/khởi chạy từ mã nguồn (AG-01).
//   node taki/office.mjs setup            Kiểm tra môi trường, cài phụ thuộc, build
//   node taki/office.mjs open [tệp…]      Mở ứng dụng desktop (tùy chọn mở tệp)
//   node taki/office.mjs cli <lệnh…>      Chạy CLI (xem: cli --help)
//   node taki/office.mjs mcp-config <claude|codex>   In cấu hình MCP để tự thêm
//   node taki/office.mjs mcp-register <claude|codex> Đăng ký MCP qua CLI chính thức của trợ lý
import { spawnSync, spawn } from "node:child_process";
import { existsSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const cliPath = path.join(root, "packages/cli/dist/taki-office.mjs");
const [cmd, ...rest] = process.argv.slice(2);
const npm = process.platform === "win32" ? "npm.cmd" : "npm";

function die(msg, code = 1) {
  process.stderr.write(msg + "\n");
  process.exit(code);
}
function run(bin, args, opts = {}) {
  const r = spawnSync(bin, args, { stdio: "inherit", cwd: root, shell: process.platform === "win32", ...opts });
  if (r.status !== 0) die(`Lệnh thất bại: ${bin} ${args.join(" ")}`, r.status ?? 1);
}
function ensureBuilt(what) {
  if (what === "cli" && !existsSync(cliPath)) run(process.execPath, [path.join(root, "scripts/build-main.mjs"), "cli"]);
  if (what === "app" && !existsSync(path.join(root, "apps/shell/out/main.cjs"))) run(npm, ["run", "build:all"]);
}
function launchSpec() {
  ensureBuilt("cli");
  return { command: process.execPath, args: [cliPath, "mcp", "--root", path.join(os.homedir(), "Documents")] };
}

switch (cmd) {
  case "setup": {
    const major = Number(process.versions.node.split(".")[0]);
    if (major < 20) die(`Cần Node.js ≥ 20 (đang dùng ${process.versions.node}). Tải tại https://nodejs.org`);
    process.stderr.write(`Node ${process.versions.node} · ${process.platform}/${process.arch}\n`);
    process.stderr.write("Không cần Rust/SDK riêng: mọi engine chạy bằng JavaScript/WASM trong ứng dụng.\n");
    if (!existsSync(path.join(root, "node_modules"))) run(npm, ["ci"]);
    run(npm, ["run", "build:all"]);
    process.stderr.write("Hoàn tất. Chạy: node taki/office.mjs open\n");
    break;
  }
  case "open": {
    ensureBuilt("app");
    const electron = (await import("electron")).default;
    const files = rest.map((f) => path.resolve(f));
    const child = spawn(electron, [root, ...files], { stdio: "inherit", detached: process.platform !== "win32" });
    child.unref();
    break;
  }
  case "cli": {
    ensureBuilt("cli");
    const r = spawnSync(process.execPath, [cliPath, ...rest], { stdio: "inherit" });
    process.exit(r.status ?? 1);
  }
  case "mcp-config": {
    const s = launchSpec();
    if (rest[0] === "codex") {
      process.stdout.write(`[mcp_servers.taki-office]\ncommand = ${JSON.stringify(s.command)}\nargs = ${JSON.stringify(s.args)}\n`);
    } else {
      process.stdout.write(JSON.stringify({ mcpServers: { "taki-office": s } }, null, 2) + "\n");
    }
    break;
  }
  case "mcp-register": {
    const id = rest[0];
    if (id !== "claude" && id !== "codex") die("Dùng: node taki/office.mjs mcp-register <claude|codex>");
    const s = launchSpec();
    const args = id === "claude" ? ["mcp", "add", "--scope", "user", "taki-office", "--", s.command, ...s.args] : ["mcp", "add", "taki-office", "--", s.command, ...s.args];
    const r = spawnSync(id, args, { stdio: "inherit", shell: process.platform === "win32" });
    if (r.error) die(`Không tìm thấy lệnh "${id}". Hãy cài ${id === "claude" ? "Claude Code" : "Codex"} trước, hoặc dùng mcp-config để tự thêm.`);
    process.exit(r.status ?? 1);
  }
  default:
    process.stdout.write(
      [
        "TAKI Office Việt",
        "  node taki/office.mjs setup                 Cài phụ thuộc và build",
        "  node taki/office.mjs open [tệp…]           Mở ứng dụng desktop",
        "  node taki/office.mjs cli <lệnh…>           CLI (cli --help)",
        "  node taki/office.mjs mcp-config <claude|codex>",
        "  node taki/office.mjs mcp-register <claude|codex>",
        "",
      ].join("\n"),
    );
    if (cmd && cmd !== "help" && cmd !== "--help") process.exit(2);
}
