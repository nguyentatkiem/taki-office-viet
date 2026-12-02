import { CAPABILITIES, type Capability } from "./capabilities";
import type { PolicyState } from "./policy";
import type { AiProviderId, UserSettings } from "./types";

/**
 * Áp chính sách tổ chức (ORG-01) — hàm thuần, dùng chung cho Main (thực thi) và renderer (hiển thị).
 * Main là nơi quyết định; renderer chỉ phản ánh lại.
 */

/** Registry năng lực sau khi áp `features.disabled`. */
export function effectiveCapabilities(state: PolicyState, base: Capability[] = CAPABILITIES): Capability[] {
  const off = new Set(state.policy.features?.disabled ?? []);
  if (!off.size) return base;
  return base.map((c) => (off.has(c.id) ? { ...c, state: "unavailable", reasonKey: "capability.org" } : c));
}

/** Các cài đặt bị chính sách ép giá trị (người dùng không đổi được). */
export type LockedSettingKey = "autosaveRecoverySeconds" | "outputFolder" | "locale";

export function lockedSettingKeys(state: PolicyState): LockedSettingKey[] {
  const s = state.policy.settings;
  if (!s) return [];
  return (["autosaveRecoverySeconds", "outputFolder", "locale"] as const).filter((k) => s[k] !== undefined);
}

/** Phủ giá trị ép buộc lên cài đặt đã lưu. `expandPath` mở rộng %USERNAME%/~ (chỉ có ở Main). */
export function applySettingsPolicy(s: UserSettings, state: PolicyState, expandPath: (p: string) => string = (p) => p): UserSettings {
  const f = state.policy.settings;
  if (!f) return s;
  const out = { ...s };
  if (f.autosaveRecoverySeconds !== undefined) out.autosaveRecoverySeconds = f.autosaveRecoverySeconds;
  if (f.outputFolder !== undefined) out.outputFolder = expandPath(f.outputFolder);
  if (f.locale !== undefined) out.locale = f.locale;
  return out;
}

/** Bỏ các khóa bị khóa khỏi bản vá của người dùng. */
export function stripLockedSettings<T extends Partial<UserSettings>>(patch: T, state: PolicyState): T {
  const out = { ...patch };
  for (const k of lockedSettingKeys(state)) delete (out as Record<string, unknown>)[k];
  return out;
}

export type AiPolicyVerdict = null | "aiOrgDisabled" | "aiOrgBlocked";

function normOrigin(o: string): string | null {
  try {
    return new URL(o).origin;
  } catch {
    return null;
  }
}

/**
 * Kiểm tra một đích AI theo chính sách. `origin`/`local` lấy từ endpointOf (null nếu URL hỏng —
 * khi đó lỗi URL được báo riêng, không phải lỗi chính sách).
 */
export function aiPolicyVerdict(state: PolicyState, target: { provider: AiProviderId; origin: string | null; local: boolean }): AiPolicyVerdict {
  if (aiDisabledByOrg(state)) return "aiOrgDisabled";
  const a = state.policy.ai;
  if (!a) return null;
  if (a.allowedProviders && !a.allowedProviders.includes(target.provider)) return "aiOrgBlocked";
  if (a.allowCloud === false && !target.local) return "aiOrgBlocked";
  if (a.allowedOrigins && target.origin) {
    const allowed = new Set(a.allowedOrigins.map(normOrigin).filter((x): x is string => !!x));
    if (!allowed.has(target.origin)) return "aiOrgBlocked";
  }
  return null;
}

/** Tổ chức tắt hẳn Trợ lý AI. */
export function aiDisabledByOrg(state: PolicyState): boolean {
  const off = state.policy.features?.disabled ?? [];
  return state.policy.ai?.enabled === false || off.includes("AG-04") || off.includes("AG-05");
}

/** Hồ sơ doanh nghiệp do tổ chức cấp (chỉ đọc). Gắn `id` ổn định `org-<n>` nếu thiếu. */
export function orgProfiles(state: PolicyState): Record<string, string>[] {
  return (state.policy.profile?.profiles ?? []).map((p, i) => ({ ...p, id: p.id || `org-${i + 1}` }));
}

export function profilesLocked(state: PolicyState): boolean {
  return state.policy.profile?.locked === true;
}

export function mcpRegisterAllowed(state: PolicyState): boolean {
  return state.policy.integrations?.allowMcpRegister !== false;
}

export const ORG_MANAGED_LABEL = "Do tổ chức quản lý";
