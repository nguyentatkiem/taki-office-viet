import { applySettingsPolicy, mcpRegisterAllowed, profilesLocked, setOrgDisabledCapabilities, stripLockedSettings, TakiError, type PolicyState } from "@taki/core";
import type { SettingsPolicyHooks } from "./stores";
import { expandPolicyPath } from "./policy";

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
    overlay: (s) => applySettingsPolicy(s, get(), (p) => expandPolicyPath(p)),
    strip: (patch) => stripLockedSettings(patch, get()),
  };
}

/** Kho kv: tổ chức khóa hồ sơ → không ghi namespace "profiles". */
export function assertKvWriteAllowed(state: PolicyState, ns: string): void {
  if (ns === "profiles" && profilesLocked(state)) throw new TakiError("PERMISSION_DENIED", "orgProfilesLocked");
}

export function assertMcpRegisterAllowed(state: PolicyState): void {
  if (!mcpRegisterAllowed(state)) throw new TakiError("PERMISSION_DENIED", "orgMcpBlocked");
}
