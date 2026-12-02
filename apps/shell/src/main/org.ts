import { applySettingsPolicy, mcpRegisterAllowed, policyDisables, profilesLocked, setOrgDisabledCapabilities, stripLockedSettings, TakiError, type PolicyState } from "@taki/core";
import type { SettingsPolicyHooks } from "./stores";
import { tryExpandPolicyPath } from "./policy";

/**
 * Thực thi chính sách tổ chức (ORG-01) ở tiến trình Main. Renderer chỉ hiển thị lại;
 * mọi chặn thật nằm ở đây (IPC từ renderer không được tin).
 */

/** Gọi một lần sau khi nạp chính sách: tắt năng lực trong registry của tiến trình Main. */
export function applyOrgPolicyAtStartup(state: PolicyState): void {
  setOrgDisabledCapabilities(state.policy.features?.disabled ?? []);
}

export function settingsPolicyHooks(get: () => PolicyState): SettingsPolicyHooks {
  return {
    // Đường dẫn ép buộc không mở rộng an toàn được → thư mục mặc định (không để người dùng tự chọn).
    overlay: (s) => {
      const out = applySettingsPolicy(s, get(), (p) => tryExpandPolicyPath(p) ?? "");
      if (out.outputFolder === "") out.outputFolder = null;
      return out;
    },
    strip: (patch) => stripLockedSettings(patch, get()),
  };
}

/**
 * Thực thi `features.disabled` ở Main (không chỉ ở nút renderer). Bảng dưới là các ID có đường ghi
 * qua IPC; các ID khác (định dạng trình biên tập…) chỉ tắt ở giao diện — xem docs/QUAN_TRI_TO_CHUC.md.
 * - TPL-01: catalog.ts (CatalogService) · SYNC-01: sync.ts · AG-04/AG-05: ai.ts · COLLAB-01: locks.ts (collabConfigFrom)
 * - AG-03: assertMcpRegisterAllowed · VN-04/VN-06: assertKvWriteAllowed (namespace của công cụ)
 */
const KV_NS_CAPABILITY: Record<string, string> = { profiles: "VN-04", "recon.mappings": "VN-06" };

/** Kho kv: tổ chức khóa hồ sơ hoặc tắt công cụ sở hữu namespace → không ghi. */
export function assertKvWriteAllowed(state: PolicyState, ns: string): void {
  if (ns === "profiles" && profilesLocked(state)) throw new TakiError("PERMISSION_DENIED", "orgProfilesLocked");
  const cap = KV_NS_CAPABILITY[ns];
  if (cap && policyDisables(state, cap)) throw new TakiError("PERMISSION_DENIED", "orgFeatureDisabled");
}

export function assertMcpRegisterAllowed(state: PolicyState): void {
  if (!mcpRegisterAllowed(state) || policyDisables(state, "AG-03")) throw new TakiError("PERMISSION_DENIED", "orgMcpBlocked");
}
