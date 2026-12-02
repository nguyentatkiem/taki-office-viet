import { promises as fsp } from "node:fs";
import os from "node:os";
import path from "node:path";
import { NO_POLICY, parsePolicy, type PolicyState } from "@taki/core";

let current: PolicyState = NO_POLICY;
/** Chính sách hiệu lực của tiến trình (đọc một lần lúc khởi động). */
export const getPolicy = (): PolicyState => current;
export const setPolicy = (p: PolicyState): void => {
  current = p;
};

/** Tệp chính sách lớn hơn mức này bị coi là hỏng (đóng). */
export const MAX_POLICY_BYTES = 256 * 1024;

/**
 * Vị trí tệp chính sách theo hệ điều hành — thư mục chỉ quản trị viên ghi được.
 * Windows: %ProgramData%\TAKI Office\policy.json · macOS: /Library/Application Support/TAKI Office/policy.json
 * Linux: /etc/taki-office/policy.json
 */
export function systemPolicyPath(platform: NodeJS.Platform = process.platform, env: NodeJS.ProcessEnv = process.env): string {
  if (platform === "win32") return path.win32.join(env.ProgramData || "C:\\ProgramData", "TAKI Office", "policy.json");
  if (platform === "darwin") return "/Library/Application Support/TAKI Office/policy.json";
  return "/etc/taki-office/policy.json";
}

/**
 * Đọc chính sách. `override` (biến TAKI_POLICY_FILE) chỉ được dùng ở bản chưa đóng gói,
 * để người dùng không thể tự trỏ sang tệp nới quyền ở bản phát hành.
 */
export async function loadPolicy(opts: { packaged: boolean; override?: string | undefined; file?: string }): Promise<PolicyState> {
  const file = !opts.packaged && opts.override ? path.resolve(opts.override) : (opts.file ?? systemPolicyPath());
  let st;
  try {
    st = await fsp.stat(file);
  } catch (e) {
    if ((e as NodeJS.ErrnoException).code === "ENOENT" || (e as NodeJS.ErrnoException).code === "ENOTDIR") return NO_POLICY;
    // Có tệp nhưng không đọc được (quyền…): đóng.
    return parsePolicy("", file);
  }
  if (!st.isFile() || st.size > MAX_POLICY_BYTES) {
    const s = parsePolicy("", file);
    s.errors.unshift(st.isFile() ? `Tệp chính sách quá lớn (> ${MAX_POLICY_BYTES / 1024} KB)` : "Đường dẫn chính sách không phải tệp");
    return s;
  }
  try {
    return parsePolicy(await fsp.readFile(file, "utf8"), file);
  } catch {
    return parsePolicy("", file);
  }
}

/** Mở rộng %USERNAME%, %HOME% và ~ ở đầu đường dẫn trong chính sách. */
export function expandPolicyPath(p: string, env: NodeJS.ProcessEnv = process.env): string {
  const home = os.homedir();
  let out = p.replace(/%USERNAME%/gi, env.USERNAME || env.USER || os.userInfo().username).replace(/%HOME%/gi, home);
  if (out === "~" || out.startsWith("~/") || out.startsWith("~\\")) out = path.join(home, out.slice(1));
  return out;
}
