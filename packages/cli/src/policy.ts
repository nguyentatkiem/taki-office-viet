import { promises as fsp } from "node:fs";
import path from "node:path";
import { parsePolicy, TakiError } from "@taki/core";
import { loadPolicy, MAX_POLICY_BYTES, systemPolicyPath } from "../../../apps/shell/src/main/policy";

/** `taki-office policy check <tệp>` — báo cáo cho IT trước khi triển khai (ORG-01). */
export async function checkPolicyFile(file: string) {
  const abs = path.resolve(file);
  let st;
  try {
    st = await fsp.stat(abs);
  } catch {
    throw new TakiError("NOT_FOUND", abs);
  }
  if (!st.isFile()) throw new TakiError("INVALID_FILE", "notFile");
  if (st.size > MAX_POLICY_BYTES) return { ok: false, file: abs, errors: [`Tệp chính sách quá lớn (> ${MAX_POLICY_BYTES / 1024} KB)`], warnings: [], effective: null };
  const s = parsePolicy(await fsp.readFile(abs, "utf8"), abs);
  return { ok: s.errors.length === 0, file: abs, errors: s.errors, warnings: s.warnings, effective: s.policy };
}

/** `taki-office policy show [--file]` — chính sách ứng dụng sẽ áp trên máy này (vị trí hệ thống nếu không có --file). */
export async function showPolicy(file?: string) {
  const target = file ? path.resolve(file) : systemPolicyPath();
  const s = await loadPolicy({ packaged: true, file: target });
  return { path: target, present: s.present, errors: s.errors, warnings: s.warnings, effective: s.policy };
}
