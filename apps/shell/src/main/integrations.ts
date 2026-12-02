import { execFile } from "node:child_process";
import { existsSync } from "node:fs";
import path from "node:path";
import type { IntegrationStatus, McpLaunch } from "../shared/api";

/** Tìm tệp thực thi trong PATH (không chạy shell). */
export function which(cmd: string): string | null {
  const exts = process.platform === "win32" ? (process.env.PATHEXT ?? ".EXE;.CMD;.BAT").split(";") : [""];
  for (const dir of (process.env.PATH ?? "").split(path.delimiter)) {
    for (const ext of exts) {
      const p = path.join(dir, cmd + ext.toLowerCase());
      const P = path.join(dir, cmd + ext);
      if (dir && existsSync(P)) return P;
      if (dir && existsSync(p)) return p;
    }
  }
  return null;
}

/** Trích dẫn một tham số cho cmd.exe (đường dẫn có khoảng trắng, &, ^, %…). */
export function quoteCmdArg(a: string): string {
  if (a && !/[\s"&|<>^%!()]/.test(a)) return a;
  return '"' + a.replace(/(\\*)"/g, '$1$1\\"').replace(/(\\+)$/, "$1$1").replace(/[%!^&|<>()]/g, "^$&") + '"';
}

function run(file: string, args: string[], timeout = 20000): Promise<{ code: number; out: string }> {
  // Tệp .cmd/.bat trên Windows phải chạy qua cmd.exe với dòng lệnh đã trích dẫn đầy đủ.
  const viaCmd = process.platform === "win32" && /\.(cmd|bat)$/i.test(file);
  const bin = viaCmd ? process.env.ComSpec || "cmd.exe" : file;
  const argv = viaCmd ? ["/d", "/s", "/c", `"${[file, ...args].map(quoteCmdArg).join(" ")}"`] : args;
  return new Promise((resolve) => {
    execFile(bin, argv, { timeout, windowsHide: true, windowsVerbatimArguments: viaCmd }, (err, stdout, stderr) => {
      const code = err ? ((err as { code?: number }).code ?? 1) : 0;
      resolve({ code: typeof code === "number" ? code : 1, out: (stdout + stderr).trim() });
    });
  });
}

export const MCP_NAME = "taki-office";

/**
 * Lệnh khởi chạy MCP stdio. Bản đóng gói dùng chính tệp thực thi Electron ở chế độ Node.
 */
export function mcpLaunch(opts: { packaged: boolean; resourcesPath: string; appPath: string; execPath: string; docsDir: string }): McpLaunch {
  const cli = opts.packaged ? path.join(opts.resourcesPath, "cli", "taki-office.mjs") : path.join(opts.appPath, "packages/cli/dist/taki-office.mjs");
  if (opts.packaged)
    return { command: opts.execPath, args: [cli, "mcp", "--root", opts.docsDir], env: { ELECTRON_RUN_AS_NODE: "1" } };
  return { command: "node", args: [cli, "mcp", "--root", opts.docsDir] };
}

export async function integrationStatus(): Promise<IntegrationStatus[]> {
  const out: IntegrationStatus[] = [];
  for (const id of ["claude", "codex"] as const) {
    const bin = which(id);
    if (!bin) {
      out.push({ id, installed: false, registered: false });
      continue;
    }
    const r = await run(bin, ["mcp", "list"]);
    out.push({ id, installed: true, registered: r.code === 0 && r.out.includes(MCP_NAME), detail: r.code === 0 ? undefined : r.out.slice(0, 300) });
  }
  return out;
}

/** Đăng ký qua CLI chính thức của từng trợ lý — không tự sửa tệp cấu hình của trợ lý. */
export async function registerIntegration(id: "claude" | "codex", launch: McpLaunch): Promise<{ ok: boolean; out: string }> {
  const bin = which(id);
  if (!bin) return { ok: false, out: "notInstalled" };
  const envArgs = Object.entries(launch.env ?? {}).flatMap(([k, v]) => (id === "claude" ? ["-e", `${k}=${v}`] : ["--env", `${k}=${v}`]));
  const args = id === "claude" ? ["mcp", "add", "--scope", "user", ...envArgs, MCP_NAME, "--", launch.command, ...launch.args] : ["mcp", "add", ...envArgs, MCP_NAME, "--", launch.command, ...launch.args];
  const r = await run(bin, args);
  return { ok: r.code === 0, out: r.out.slice(0, 1000) };
}
