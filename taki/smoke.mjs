#!/usr/bin/env node
// Smoke test headless: CLI + MCP stdio (QA-10). Không thay thế kiểm thử giao diện tương tác.
import { spawnSync } from "node:child_process";
import { mkdtempSync, writeFileSync, existsSync, rmSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StdioClientTransport } from "@modelcontextprotocol/sdk/client/stdio.js";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const cli = path.join(root, "packages/cli/dist/taki-office.mjs");
if (!existsSync(cli)) {
  console.error("Chưa build CLI. Chạy: npm run build:cli");
  process.exit(1);
}
const work = mkdtempSync(path.join(os.tmpdir(), "taki-smoke-"));
const inside = path.join(work, "Tài liệu được cấp");
const outside = mkdtempSync(path.join(os.tmpdir(), "taki-outside-"));
spawnSync("mkdir", ["-p", inside]);
let failed = 0;
const check = (name, cond, extra = "") => {
  console.log(`${cond ? "PASS" : "FAIL"}  ${name}${extra ? " — " + extra : ""}`);
  if (!cond) failed++;
};
const run = (...args) => {
  const r = spawnSync(process.execPath, [cli, ...args], { encoding: "utf8", cwd: inside });
  let json = null;
  try {
    json = JSON.parse(r.stdout);
  } catch {}
  return { code: r.status, json, stderr: r.stderr };
};

try {
  // ---- CLI ----
  let r = run("templates", "create", "thu-chi", path.join(inside, "Thu chi tháng 1.xlsx"));
  check("CLI tạo XLSX từ mẫu", r.code === 0 && existsSync(path.join(inside, "Thu chi tháng 1.xlsx")));
  r = run("info", path.join(inside, "Thu chi tháng 1.xlsx"));
  check("CLI info XLSX", r.code === 0 && r.json?.sheets?.[0]?.formulas > 0, `sheets=${r.json?.sheets?.length}`);
  writeFileSync(path.join(inside, "ghi chú.md"), "# Tiêu đề\n\n- Mục một\n- Mục hai\n\n| A | B |\n|---|---|\n| 1 | 2 |\n");
  r = run("convert", path.join(inside, "ghi chú.md"), path.join(inside, "ghi chú.docx"));
  check("CLI md → docx", r.code === 0 && existsSync(path.join(inside, "ghi chú.docx")));
  r = run("read", path.join(inside, "ghi chú.docx"));
  check("CLI đọc lại docx giữ tiếng Việt", r.code === 0 && r.json?.content?.includes("Tiêu đề") && r.json.content.includes("Mục hai"));
  r = run("convert", path.join(inside, "ghi chú.md"), path.join(inside, "ghi chú.docx"));
  check("CLI không ghi đè khi thiếu --overwrite", r.code === 5 && r.json?.error?.code === "FILE_EXISTS");
  r = run("capabilities");
  check("CLI capabilities", r.code === 0 && Array.isArray(r.json) && r.json.some((c) => c.id === "AG-03"));
  r = run("nope");
  check("CLI lệnh sai → mã 2", r.code === 2);
  // ORG-01: kiểm tra tệp chính sách trước khi triển khai.
  writeFileSync(path.join(work, "policy-ok.json"), JSON.stringify({ schemaVersion: 1, organization: { name: "Công ty TNHH Ví Dụ" }, ai: { enabled: false } }));
  writeFileSync(path.join(work, "policy-bad.json"), "{ ai: ");
  r = run("policy", "check", path.join(work, "policy-ok.json"));
  check("CLI policy check tệp hợp lệ", r.code === 0 && r.json?.ok === true && r.json.effective?.ai?.enabled === false);
  r = run("policy", "check", path.join(work, "policy-bad.json"));
  check("CLI policy check tệp hỏng → mã 3, đóng AI", r.code === 3 && r.json?.ok === false && r.json.effective?.ai?.enabled === false);

  // ---- MCP ----
  writeFileSync(path.join(outside, "bi-mat.md"), "# Không được đọc");
  const transport = new StdioClientTransport({ command: process.execPath, args: [cli, "mcp", "--root", inside], stderr: "pipe" });
  const client = new Client({ name: "taki-smoke", version: "1.0.0" }, { capabilities: {} });
  await client.connect(transport);
  check("MCP initialize", true, JSON.stringify(client.getServerVersion()));
  const { tools } = await client.listTools();
  const names = tools.map((t) => t.name);
  check("MCP tools/list", names.includes("taki_read") && names.includes("taki_convert"), names.join(", "));
  let c = await client.callTool({ name: "taki_read", arguments: { path: path.join(inside, "ghi chú.md") } });
  check("MCP đọc tệp trong phạm vi", !c.isError && c.content[0].text.includes("Tiêu đề"));
  c = await client.callTool({ name: "taki_read", arguments: { path: path.join(outside, "bi-mat.md") } });
  check("MCP từ chối tệp ngoài phạm vi", !!c.isError && c.content[0].text.includes("PATH_NOT_GRANTED"));
  c = await client.callTool({ name: "taki_convert", arguments: { input: path.join(inside, "ghi chú.md"), output: path.join(inside, "ghi chú.docx") } });
  check("MCP từ chối ghi đè (xung đột lúc ghi)", !!c.isError && c.content[0].text.includes("FILE_EXISTS"));
  c = await client.callTool({ name: "taki_convert", arguments: { input: path.join(inside, "ghi chú.md"), output: path.join(outside, "x.docx") } });
  check("MCP từ chối ghi ra ngoài phạm vi", !!c.isError && c.content[0].text.includes("PATH_NOT_GRANTED"));
  c = await client.callTool({ name: "taki_convert", arguments: { input: path.join(inside, "ghi chú.md"), output: path.join(inside, "ghi chú.html") } });
  check("MCP chuyển đổi trong phạm vi", !c.isError && existsSync(path.join(inside, "ghi chú.html")));
  await client.close();

  const ro = new Client({ name: "taki-smoke-ro", version: "1.0.0" }, { capabilities: {} });
  await ro.connect(new StdioClientTransport({ command: process.execPath, args: [cli, "mcp", "--root", inside, "--read-only"], stderr: "pipe" }));
  const roTools = (await ro.listTools()).tools.map((t) => t.name);
  check("MCP --read-only không có công cụ ghi", !roTools.includes("taki_convert"));
  c = await ro.callTool({ name: "taki_convert", arguments: { input: path.join(inside, "ghi chú.md"), output: path.join(inside, "y.docx") } });
  check("MCP --read-only từ chối ghi", !!c.isError);
  await ro.close();
} catch (e) {
  console.error(e);
  failed++;
} finally {
  rmSync(work, { recursive: true, force: true });
  rmSync(outside, { recursive: true, force: true });
}
console.log(failed ? `\n${failed} kiểm tra thất bại` : "\nTất cả kiểm tra smoke đều đạt");
process.exit(failed ? 1 : 0);
