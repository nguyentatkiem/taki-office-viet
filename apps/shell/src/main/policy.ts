import { promises as fsp } from "node:fs";
import os from "node:os";
import path from "node:path";
import { decodePolicyBytes, NO_POLICY, parsePolicy, type PolicyState } from "@taki/core";

let current: PolicyState = NO_POLICY;
/** Chính sách hiệu lực của tiến trình (đọc một lần lúc khởi động). */
export const getPolicy = (): PolicyState => current;
export const setPolicy = (p: PolicyState): void => {
  current = p;
};

/** Tệp chính sách lớn hơn mức này bị coi là hỏng (đóng). */
export const MAX_POLICY_BYTES = 256 * 1024;

/** Đường dẫn cố định trên Windows ở bản phát hành. */
export const WINDOWS_POLICY_PATH = "C:\\ProgramData\\TAKI Office\\policy.json";

/**
 * Vị trí tệp chính sách theo hệ điều hành — thư mục chỉ quản trị viên ghi được.
 * Windows: C:\ProgramData\TAKI Office\policy.json · macOS: /Library/Application Support/TAKI Office/policy.json
 * Linux: /etc/taki-office/policy.json
 *
 * Bản phát hành (`packaged`) KHÔNG đọc biến môi trường: `ProgramData` do người dùng đặt được
 * (`set ProgramData=%TEMP%`), dùng nó thì người dùng tự gỡ được chính sách. Bản phát triển
 * vẫn theo %ProgramData% để thử trên máy dev.
 */
export function systemPolicyPath(platform: NodeJS.Platform = process.platform, env: NodeJS.ProcessEnv = process.env, packaged = true): string {
  if (platform === "win32") return packaged ? WINDOWS_POLICY_PATH : path.win32.join(env.ProgramData || "C:\\ProgramData", "TAKI Office", "policy.json");
  if (platform === "darwin") return "/Library/Application Support/TAKI Office/policy.json";
  return "/etc/taki-office/policy.json";
}

/**
 * Đọc chính sách. `override` (biến TAKI_POLICY_FILE) chỉ được dùng ở bản chưa đóng gói,
 * để người dùng không thể tự trỏ sang tệp nới quyền ở bản phát hành.
 */
export async function loadPolicy(opts: { packaged: boolean; override?: string | undefined; file?: string }): Promise<PolicyState> {
  const file = !opts.packaged && opts.override ? path.resolve(opts.override) : (opts.file ?? systemPolicyPath(process.platform, process.env, opts.packaged));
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
    return parsePolicy(decodePolicyBytes(await fsp.readFile(file)), file);
  } catch {
    return parsePolicy("", file);
  }
}

export interface PolicyUser {
  username: string;
  homedir: string;
}

/** Tên người dùng và thư mục nhà lấy từ hệ điều hành (getpwuid / token Windows), không từ biến môi trường. */
export function osPolicyUser(): PolicyUser {
  const u = os.userInfo();
  return { username: u.username, homedir: u.homedir };
}

/**
 * Mở rộng %USERNAME%, %HOME% và ~ ở đầu đường dẫn trong chính sách.
 * Giá trị lấy từ hệ điều hành (không phải USERNAME/HOME/USERPROFILE do người dùng đặt), tên người
 * dùng chứa dấu phân cách hay `..` bị từ chối, và kết quả không được chứa đoạn `..` — để
 * `\\nas\share\%USERNAME%` không thể bị trỏ sang thư mục của người khác.
 * Ném lỗi khi không mở rộng an toàn được; nơi gọi coi như thư mục không hợp lệ.
 */
export function expandPolicyPath(p: string, user: PolicyUser = osPolicyUser(), platform: NodeJS.Platform = process.platform): string {
  const pathMod = platform === "win32" ? path.win32 : path.posix;
  const name = user.username;
  if (/%USERNAME%/i.test(p) && (!name || /[\\/:]|\.\./.test(name) || name === "." )) throw new Error(`Tên người dùng không dùng được trong đường dẫn chính sách: ${JSON.stringify(name)}`);
  let out = p.replace(/%USERNAME%/gi, () => name).replace(/%HOME%/gi, () => user.homedir);
  if (out === "~" || out.startsWith("~/") || out.startsWith("~\\")) out = pathMod.join(user.homedir, out.slice(1));
  if (out.split(/[\\/]+/).includes("..")) throw new Error(`Đường dẫn chính sách không được chứa "..": ${out}`);
  return pathMod.normalize(out);
}

/** Như expandPolicyPath nhưng trả null thay vì ném lỗi (thư mục chính sách không dùng được). */
export function tryExpandPolicyPath(p: string): string | null {
  try {
    return expandPolicyPath(p);
  } catch (e) {
    console.warn("[policy]", (e as Error).message);
    return null;
  }
}
