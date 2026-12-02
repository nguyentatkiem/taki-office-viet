import { DEFAULT_SETTINGS, type UserSettings } from "@taki/core";
import { hashData, type ApplyChange, type ApplyResult, type SyncAdapter } from "./engine";
import { withFileLock } from "../fs-utils";

/** Những gì được đồng bộ (danh sách trắng — docs/P2_DAC_TA.md §3). */
export const SYNC_KV_NAMESPACES = ["profiles", "recon.mappings", "template-catalogs"] as const;
export const SYNC_SETTINGS_KEYS = ["theme", "locale", "autosaveRecoverySeconds", "restoreSession"] as const satisfies readonly (keyof UserSettings)[];

export interface KvLike {
  get(ns: string): Promise<unknown>;
  set(ns: string, value: unknown): Promise<void>;
  /**
   * Đọc-sửa-ghi nguyên khối dưới khóa của namespace (KvStore). `fn` trả `undefined` = không ghi.
   * Không có (bản giả lập kiểm thử) → get rồi set.
   */
  update?(ns: string, fn: (cur: unknown) => unknown | undefined): Promise<void>;
}
export interface SettingsLike {
  get(): Promise<UserSettings>;
  set(patch: Partial<UserSettings>): Promise<unknown>;
}

const isObj = (v: unknown): v is Record<string, unknown> => !!v && typeof v === "object" && !Array.isArray(v);
const DEFAULT_ID_ITEM = "$default";

/** Đọc-sửa-ghi một namespace: dưới khóa `kv#<ns>` (cùng khóa CatalogService dùng) + khóa tệp của KvStore. */
async function rmw(kv: KvLike, ns: string, fn: (cur: unknown) => unknown | undefined): Promise<void> {
  await withFileLock(`kv#${ns}`, async () => {
    if (kv.update) return kv.update(ns, fn);
    const next = fn(await kv.get(ns));
    if (next !== undefined) await kv.set(ns, next);
  });
}

/**
 * Áp danh sách thay đổi lên bản đồ id→giá trị hiện tại, hoãn các mục người dùng vừa sửa sau `read()`
 * (băm hiện tại khác `expectHash`) và loại dữ liệu không hợp lệ.
 */
function applyToMap(cur: Map<string, unknown>, changes: ApplyChange[], validate: (id: string, data: unknown) => unknown | null) {
  const deferred: string[] = [];
  const rejected: string[] = [];
  const applied: { id: string; data: unknown | undefined }[] = [];
  for (const c of changes) {
    if (c.expectHash !== undefined && hashData(cur.get(c.id)) !== c.expectHash) {
      deferred.push(c.id);
      continue;
    }
    if (c.data === undefined) {
      applied.push({ id: c.id, data: undefined });
      continue;
    }
    const v = validate(c.id, c.data);
    if (v === null) rejected.push(c.id);
    else applied.push({ id: c.id, data: v });
  }
  return { applied, result: { deferred, rejected } satisfies ApplyResult };
}

const str = (v: unknown, max: number) => (typeof v === "string" ? v.slice(0, max) : "");
const LOGO_RE = /^data:image\/(png|jpeg|webp);base64,[A-Za-z0-9+/=]+$/;
/** Hồ sơ từ thư mục đồng bộ là dữ liệu không tin cậy: chỉ giữ trường đúng kiểu, cắt độ dài; thiếu tên → loại. */
export function sanitizeProfile(id: string, d: unknown): Record<string, unknown> | null {
  if (!isObj(d) || typeof d.name !== "string" || !d.name.trim()) return null;
  const logo = isObj(d.logo) && typeof d.logo.dataUri === "string" && LOGO_RE.test(d.logo.dataUri) && d.logo.dataUri.length < 700_000 ? { name: str(d.logo.name, 200), mime: str(d.logo.mime, 50), dataUri: d.logo.dataUri, size: Number.isFinite(d.logo.size) ? Number(d.logo.size) : 0 } : null;
  return {
    id,
    version: Number.isInteger(d.version) ? d.version : 1,
    name: str(d.name, 200),
    taxCode: str(d.taxCode, 20),
    address: str(d.address, 500),
    phone: str(d.phone, 50),
    email: str(d.email, 200),
    signer: str(d.signer, 200),
    signerTitle: str(d.signerTitle, 200),
    color: typeof d.color === "string" && /^#[0-9a-fA-F]{6}$/.test(d.color) ? d.color : "#1A5FD6",
    logo,
    updatedAt: Number.isFinite(d.updatedAt) ? Number(d.updatedAt) : 0,
  };
}

/**
 * Hồ sơ doanh nghiệp: mỗi hồ sơ một mục (theo id) + mục "$default" cho hồ sơ mặc định.
 * Áp thay đổi giữ thứ tự hiện có; hồ sơ mới thêm cuối theo updatedAt. `defaultId` được giữ nguyên kể cả khi
 * hồ sơ đó chưa về tới (tệp đang tải) — nơi đọc tự rơi về hồ sơ đầu tiên; không tự "sửa" thành thay đổi của người dùng.
 */
export function profilesAdapter(kv: KvLike): SyncAdapter {
  const ns = "profiles";
  const toMap = (s: unknown) => {
    const m = new Map<string, unknown>();
    if (!isObj(s) || !Array.isArray(s.profiles)) return m;
    for (const p of s.profiles) if (isObj(p) && typeof p.id === "string" && p.id) m.set(p.id, p);
    if (typeof s.defaultId === "string" && s.defaultId) m.set(DEFAULT_ID_ITEM, { defaultId: s.defaultId });
    return m;
  };
  return {
    ns,
    read: async () => toMap(await kv.get(ns)),
    async apply(changes) {
      let result: ApplyResult = {};
      await rmw(kv, ns, (s) => {
        const r = applyToMap(toMap(s), changes, (id, d) => (id === DEFAULT_ID_ITEM ? (isObj(d) && typeof d.defaultId === "string" && d.defaultId.length <= 200 ? { defaultId: d.defaultId } : null) : sanitizeProfile(id, d)));
        result = r.result;
        if (!r.applied.length) return undefined;
        const store = isObj(s) && Array.isArray(s.profiles) ? { version: 1, profiles: [...(s.profiles as Record<string, unknown>[])], defaultId: (s.defaultId as string | null) ?? null } : { version: 1, profiles: [] as Record<string, unknown>[], defaultId: null as string | null };
        const added: Record<string, unknown>[] = [];
        for (const c of r.applied) {
          if (c.id === DEFAULT_ID_ITEM) {
            store.defaultId = c.data === undefined ? null : (c.data as { defaultId: string }).defaultId;
            continue;
          }
          const i = store.profiles.findIndex((p) => p.id === c.id);
          if (c.data === undefined) {
            if (i >= 0) store.profiles.splice(i, 1);
          } else if (i >= 0) store.profiles[i] = c.data as Record<string, unknown>;
          else added.push(c.data as Record<string, unknown>);
        }
        added.sort((a, b) => Number(a.updatedAt ?? 0) - Number(b.updatedAt ?? 0));
        store.profiles.push(...added);
        return store;
      });
      return result;
    },
  };
}

/** Namespace dạng bản đồ khóa→giá trị (cấu hình ánh xạ đối soát): mỗi khóa một mục. */
export function recordAdapter(kv: KvLike, ns: string): SyncAdapter {
  const toMap = (s: unknown) => {
    const m = new Map<string, unknown>();
    if (isObj(s)) for (const [k, v] of Object.entries(s)) if (v !== undefined && v !== null) m.set(k, v);
    return m;
  };
  return {
    ns,
    read: async () => toMap(await kv.get(ns)),
    async apply(changes) {
      let result: ApplyResult = {};
      await rmw(kv, ns, (s) => {
        const r = applyToMap(toMap(s), changes, (id, d) => (id === "__proto__" || id.length > 2000 || !isObj(d) ? null : d));
        result = r.result;
        if (!r.applied.length) return undefined;
        const next: Record<string, unknown> = isObj(s) ? { ...s } : {};
        for (const c of r.applied) {
          if (c.data === undefined) delete next[c.id];
          else next[c.id] = c.data;
        }
        return next;
      });
      return result;
    },
  };
}

/**
 * Danh sách danh mục mẫu người dùng thêm (`{v:1, catalogs:[{url,name,addedAt}]}`): mỗi danh mục một mục theo URL,
 * để hai máy cùng thêm danh mục khác nhau không đè nhau. Khóa đã tin (template-trust) KHÔNG đồng bộ.
 * Tương thích bản 0.3.0 đầu: mục cũ "all" (cả danh sách) khi kéo về được gộp vào danh sách.
 */
export function catalogsAdapter(kv: KvLike, ns = "template-catalogs"): SyncAdapter {
  const toMap = (s: unknown) => {
    const m = new Map<string, unknown>();
    if (isObj(s) && Array.isArray(s.catalogs)) for (const c of s.catalogs.slice(0, 100)) if (isObj(c) && typeof c.url === "string" && c.url) m.set(c.url, c);
    return m;
  };
  const valid = (url: string, d: unknown) => {
    if (!isObj(d) || d.url !== url || url.length > 2048 || !/^https?:\/\/[^\s]+$/i.test(url) || typeof d.name !== "string" || !d.name.trim()) return null;
    return { url, name: d.name.slice(0, 200), ...(Number.isFinite(d.addedAt) ? { addedAt: Number(d.addedAt) } : {}) };
  };
  return {
    ns,
    read: async () => toMap(await kv.get(ns)),
    async apply(changes) {
      let result: ApplyResult = {};
      await rmw(kv, ns, (s) => {
        const cur = toMap(s);
        // Mục cũ "all": gộp từng danh mục hợp lệ còn thiếu; không bao giờ xóa danh sách vì "all" bị xóa.
        const legacy = changes.filter((c) => c.id === "all");
        const rest = changes.filter((c) => c.id !== "all");
        const r = applyToMap(cur, rest, valid);
        result = r.result;
        const list = [...cur.values()] as Record<string, unknown>[];
        let changed = false;
        for (const c of r.applied) {
          const i = list.findIndex((x) => x.url === c.id);
          changed = true;
          if (c.data === undefined) {
            if (i >= 0) list.splice(i, 1);
          } else if (i >= 0) list[i] = c.data as Record<string, unknown>;
          else list.push(c.data as Record<string, unknown>);
        }
        for (const c of legacy) {
          if (!isObj(c.data) || !Array.isArray(c.data.catalogs)) continue;
          for (const x of c.data.catalogs.slice(0, 100)) {
            const v = isObj(x) && typeof x.url === "string" ? valid(x.url, x) : null;
            if (v && !list.some((y) => y.url === v.url)) {
              list.push(v);
              changed = true;
            }
          }
        }
        return changed ? { v: 1, catalogs: list.slice(0, 50) } : undefined;
      });
      return result;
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
      const cur = (await settings.get()) as unknown as Record<string, unknown>;
      const patch: Record<string, unknown> = {};
      const deferred: string[] = [];
      const rejected: string[] = [];
      for (const c of changes) {
        if (!keys.includes(c.id) || locked.has(c.id) || c.data === undefined) continue;
        // Người dùng vừa đổi cài đặt này sau khi lượt đồng bộ đọc → không đè; lượt sau xử lý như xung đột.
        if (c.expectHash !== undefined && hashData(cur[c.id]) !== c.expectHash) deferred.push(c.id);
        else if (validSetting(c.id, c.data)) patch[c.id] = c.data;
        else rejected.push(c.id);
      }
      if (Object.keys(patch).length) await settings.set(patch as Partial<UserSettings>);
      return { deferred, rejected };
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

/**
 * `profiles: false` — tổ chức khóa hồ sơ (profile.locked) hoặc tắt VN-04: bỏ hẳn namespace hồ sơ
 * khỏi vòng đồng bộ (không kéo về, không đẩy lên, không áp tombstone), để thư mục đồng bộ không
 * thành đường vòng ghi hồ sơ mà tiến trình Main đã cấm.
 */
export function defaultAdapters(kv: KvLike, settings: SettingsLike, locked?: () => ReadonlySet<string>, opts: { profiles?: boolean } = {}): SyncAdapter[] {
  return [
    ...(opts.profiles === false ? [] : [profilesAdapter(kv)]),
    recordAdapter(kv, "recon.mappings"),
    catalogsAdapter(kv),
    settingsAdapter(settings, { locked }),
  ];
}
