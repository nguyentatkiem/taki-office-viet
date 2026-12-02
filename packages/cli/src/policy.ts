import { promises as fsp } from "node:fs";
import path from "node:path";
import { decodePolicyBytes, parsePolicy, TakiError } from "@taki/core";
import { loadPolicy, MAX_POLICY_BYTES, systemPolicyPath } from "../../../apps/shell/src/main/policy";

/**
 * `taki-office policy check <tệp>` — báo cáo cho IT trước khi triển khai (ORG-01).
 * Mặc định cảnh báo (mục cấp ngoài không biết, ID năng lực không có trong bản này…) cũng làm `ok: false`:
 * gõ nhầm tên mục là chính sách âm thầm mất tác dụng. `allowWarnings` chỉ dùng khi cố ý
 * triển khai chính sách của bản mới hơn lên máy cũ.
 */
export async function checkPolicyFile(file: string, opts: { allowWarnings?: boolean } = {}) {
  const abs = path.resolve(file);
  let st;
  try {
    st = await fsp.stat(abs);
  } catch {
    throw new TakiError("NOT_FOUND", abs);
  }
  if (!st.isFile()) throw new TakiError("INVALID_FILE", "notFile");
  if (st.size > MAX_POLICY_BYTES) return { ok: false, file: abs, errors: [`Tệp chính sách quá lớn (> ${MAX_POLICY_BYTES / 1024} KB)`], warnings: [], effective: null };
  const s = parsePolicy(decodePolicyBytes(await fsp.readFile(abs)), abs);
  const ok = s.errors.length === 0 && (opts.allowWarnings || s.warnings.length === 0);
  return { ok, file: abs, errors: s.errors, warnings: s.warnings, effective: s.policy };
}

/** `taki-office policy show [--file]` — chính sách ứng dụng sẽ áp trên máy này (vị trí hệ thống nếu không có --file). */
export async function showPolicy(file?: string) {
  const target = file ? path.resolve(file) : systemPolicyPath();
  const s = await loadPolicy({ packaged: true, file: target });
  return { path: target, present: s.present, errors: s.errors, warnings: s.warnings, effective: s.policy };
}
