import { DEFAULT_SETTINGS, type UserSettings } from "@taki/core";
import type { SyncAdapter } from "./engine";

/** Những gì được đồng bộ (danh sách trắng — docs/P2_DAC_TA.md §3). */
export const SYNC_KV_NAMESPACES = ["profiles", "recon.mappings", "template-catalogs"] as const;
export const SYNC_SETTINGS_KEYS = ["theme", "locale", "autosaveRecoverySeconds", "restoreSession"] as const satisfies readonly (keyof UserSettings)[];

export interface KvLike {
  get(ns: string): Promise<unknown>;
  set(ns: string, value: unknown): Promise<void>;
}
export interface SettingsLike {
  get(): Promise<UserSettings>;
  set(patch: Partial<UserSettings>): Promise<unknown>;
}

const isObj = (v: unknown): v is Record<string, unknown> => !!v && typeof v === "object" && !Array.isArray(v);
const DEFAULT_ID_ITEM = "$default";

/**
 * Hồ sơ doanh nghiệp: mỗi hồ sơ một mục (theo id) + mục "$default" cho hồ sơ mặc định.
 * Áp thay đổi giữ thứ tự hiện có; hồ sơ mới thêm cuối theo updatedAt.
 */
export function profilesAdapter(kv: KvLike): SyncAdapter {
  const ns = "profiles";
  return {
    ns,
    async read() {
      const s = await kv.get(ns);
      const m = new Map<string, unknown>();
      if (!isObj(s) || !Array.isArray(s.profiles)) return m;
      for (const p of s.profiles) if (isObj(p) && typeof p.id === "string" && p.id) m.set(p.id, p);
      if (typeof s.defaultId === "string" && s.defaultId) m.set(DEFAULT_ID_ITEM, { defaultId: s.defaultId });
      return m;
    },
    async apply(changes) {
      const s = await kv.get(ns);
      const store = isObj(s) && Array.isArray(s.profiles) ? { version: 1, profiles: [...(s.profiles as Record<string, unknown>[])], defaultId: (s.defaultId as string | null) ?? null } : { version: 1, profiles: [] as Record<string, unknown>[], defaultId: null as string | null };
      const added: Record<string, unknown>[] = [];
      for (const c of changes) {
        if (c.id === DEFAULT_ID_ITEM) {
          store.defaultId = isObj(c.data) && typeof c.data.defaultId === "string" ? c.data.defaultId : null;
          continue;
        }
        const i = store.profiles.findIndex((p) => p.id === c.id);
        if (c.data === undefined) {
          if (i >= 0) store.profiles.splice(i, 1);
        } else if (isObj(c.data)) {
          const p = { ...c.data, id: c.id };
          if (i >= 0) store.profiles[i] = p;
          else added.push(p);
        }
      }
      added.sort((a, b) => Number(a.updatedAt ?? 0) - Number(b.updatedAt ?? 0));
      store.profiles.push(...added);
      if (store.defaultId && !store.profiles.some((p) => p.id === store.defaultId)) store.defaultId = store.profiles[0] ? (store.profiles[0].id as string) : null;
      await kv.set(ns, store);
    },
  };
}

/** Namespace dạng bản đồ khóa→giá trị (cấu hình ánh xạ đối soát): mỗi khóa một mục. */
export function recordAdapter(kv: KvLike, ns: string): SyncAdapter {
  return {
    ns,
    async read() {
      const s = await kv.get(ns);
      const m = new Map<string, unknown>();
      if (isObj(s)) for (const [k, v] of Object.entries(s)) if (v !== undefined && v !== null) m.set(k, v);
      return m;
    },
    async apply(changes) {
      const s = await kv.get(ns);
      const next: Record<string, unknown> = isObj(s) ? { ...s } : {};
      for (const c of changes) {
        if (c.data === undefined) delete next[c.id];
        else next[c.id] = c.data;
      }
      await kv.set(ns, next);
    },
  };
}

/** Cả namespace là một mục (danh mục mẫu và khóa đã tin). */
export function wholeAdapter(kv: KvLike, ns: string): SyncAdapter {
  return {
    ns,
    async read() {
      const s = await kv.get(ns);
      return new Map(s === null || s === undefined ? [] : [["all", s]]);
    },
    async apply(changes) {
      for (const c of changes) if (c.id === "all") await kv.set(ns, c.data === undefined ? null : c.data);
    },
  };
}

/** Cài đặt trong danh sách trắng, mỗi khóa một mục. Không bao giờ chạm aiConfig/đường dẫn. */
export function settingsAdapter(settings: SettingsLike, opts: { locked?: () => ReadonlySet<string> } = {}): SyncAdapter {
  const keys = SYNC_SETTINGS_KEYS as readonly string[];
  return {
    ns: "settings",
    async read() {
      const s = (await settings.get()) as unknown as Record<string, unknown>;
      const m = new Map<string, unknown>();
      for (const k of keys) if (s[k] !== undefined) m.set(k, s[k]);
      return m;
    },
    async apply(changes) {
      const locked = opts.locked?.() ?? new Set<string>();
      const patch: Record<string, unknown> = {};
      for (const c of changes) {
        if (!keys.includes(c.id) || locked.has(c.id) || c.data === undefined) continue;
        if (validSetting(c.id, c.data)) patch[c.id] = c.data;
      }
      if (Object.keys(patch).length) await settings.set(patch as Partial<UserSettings>);
    },
    skip: (id) => !!opts.locked?.().has(id),
    isDefault: (id, data) => (DEFAULT_SETTINGS as unknown as Record<string, unknown>)[id] === data,
  };
}

function validSetting(k: string, v: unknown): boolean {
  switch (k) {
    case "theme":
      return v === "system" || v === "light" || v === "dark";
    case "locale":
      return v === "vi" || v === "en";
    case "autosaveRecoverySeconds":
      return typeof v === "number" && Number.isInteger(v) && v >= 5 && v <= 600;
    case "restoreSession":
      return typeof v === "boolean";
    default:
      return false;
  }
}

export function defaultAdapters(kv: KvLike, settings: SettingsLike, locked?: () => ReadonlySet<string>): SyncAdapter[] {
  return [profilesAdapter(kv), recordAdapter(kv, "recon.mappings"), wholeAdapter(kv, "template-catalogs"), settingsAdapter(settings, { locked })];
}
