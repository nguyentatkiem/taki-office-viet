import { promises as fsp } from "node:fs";
import path from "node:path";
import { DEFAULT_SETTINGS, TakiError, baseName, formatFromName, type RecentEntry, type RecoverySnapshotMeta, type TemplateRecord, type UserSettings } from "@taki/core";
import { endpointOf } from "@taki/ai-provider";
import type { SessionTab } from "../shared/api";
import { atomicWrite, JsonStore, sha256, withFileLock } from "./fs-utils";
import { cleanLabel, isLockArtifact } from "./locks";

export const MAX_RECENT = 50;

export class RecentStore {
  private store: JsonStore<{ v: 1; items: RecentEntry[] }>;
  private file: string;
  constructor(dir: string) {
    this.file = path.join(dir, "recent.json");
    this.store = new JsonStore(this.file, () => ({ v: 1, items: [] }));
  }
  /** Đọc-sửa-ghi tuần tự để mở nhiều tệp cùng lúc không làm mất mục. */
  private mutate(fn: (items: RecentEntry[]) => RecentEntry[]): Promise<void> {
    return withFileLock(this.file + "#rmw", async () => {
      const data = await this.store.read();
      await this.store.write({ v: 1, items: fn(data.items) });
    });
  }
  async list(): Promise<RecentEntry[]> {
    const { items } = await this.store.read();
    const checked = await Promise.all(
      // COLLAB-01: tệp khóa (~$…, .~lock.…, .~taki-lock.…) không bao giờ hiện như tài liệu.
      items.filter((e) => !isLockArtifact(e.path)).map(async (e) => {
        const st = await fsp.stat(e.path).catch(() => null);
        return { ...e, missing: !st?.isFile(), size: st?.size, mtimeMs: st ? Math.floor(st.mtimeMs) : undefined };
      }),
    );
    return checked.sort((a, b) => Number(b.pinned) - Number(a.pinned) || b.openedAt - a.openedAt);
  }
  async add(p: string): Promise<void> {
    const fmt = formatFromName(p);
    if (!fmt || isLockArtifact(p)) return;
    await this.mutate((all) => {
      const prev = all.find((e) => e.path === p);
      const items = all.filter((e) => e.path !== p);
      items.unshift({ path: p, name: baseName(p), format: fmt, openedAt: Date.now(), pinned: prev?.pinned ?? false });
      return [...items.filter((e) => e.pinned), ...items.filter((e) => !e.pinned).slice(0, MAX_RECENT)];
    });
  }
  async pin(p: string, pinned: boolean) {
    await this.mutate((all) => all.map((e) => (e.path === p ? { ...e, pinned } : e)));
    return this.list();
  }
  /** Bỏ khỏi danh sách — không xóa tệp. */
  async remove(p: string) {
    await this.mutate((all) => all.filter((e) => e.path !== p));
    return this.list();
  }
  async replacePath(oldPath: string, newPath: string) {
    await this.mutate((all) => all.filter((e) => e.path !== newPath).map((e) => (e.path === oldPath ? { ...e, path: newPath, name: baseName(newPath) } : e)));
  }
  async has(p: string): Promise<boolean> {
    return (await this.store.read()).items.some((e) => e.path === p);
  }
}

/** aiConfig cũ ({enabled:false}) hoặc hỏng → mặc định an toàn (tắt, Ollama trên máy, chưa đồng ý gửi đám mây). */
function legacyOrigin(provider: UserSettings["aiConfig"]["provider"], baseUrl?: string): string | undefined {
  try {
    return endpointOf({ provider, baseUrl }).origin;
  } catch {
    return undefined;
  }
}

export function migrateAi(raw: unknown): UserSettings["aiConfig"] {
  const d = { ...DEFAULT_SETTINGS.aiConfig };
  if (!raw || typeof raw !== "object") return d;
  const a = raw as Record<string, unknown>;
  const provider = a.provider === "anthropic" || a.provider === "openai-compatible" || a.provider === "ollama" ? a.provider : d.provider;
  return {
    enabled: a.enabled === true,
    provider,
    baseUrl: typeof a.baseUrl === "string" ? a.baseUrl.slice(0, 500) : provider === "ollama" ? d.baseUrl : "",
    model: typeof a.model === "string" ? a.model.slice(0, 200) : "",
    cloudConsent: a.cloudConsent === true,
    // Bản cũ không lưu origin đã đồng ý: gắn với máy chủ đang cấu hình lúc đó (điều người dùng đã đồng ý).
    consentOrigin: typeof a.consentOrigin === "string" ? a.consentOrigin.slice(0, 600) : a.cloudConsent === true ? legacyOrigin(provider, typeof a.baseUrl === "string" ? a.baseUrl : undefined) : undefined,
    timeoutSec: typeof a.timeoutSec === "number" && Number.isFinite(a.timeoutSec) ? Math.min(600, Math.max(30, Math.round(a.timeoutSec))) : undefined,
  };
}

export function migrateSettings(raw: unknown): UserSettings {
  const r = (raw && typeof raw === "object" ? raw : {}) as Partial<UserSettings> & { schemaVersion?: number; language?: string };
  // v0 (không có schemaVersion) dùng khóa "language".
  const locale = r.locale ?? (r.language === "en" ? "en" : "vi");
  return {
    ...DEFAULT_SETTINGS,
    ...r,
    locale: locale === "en" ? "en" : "vi",
    theme: r.theme === "light" || r.theme === "dark" ? r.theme : "system",
    schemaVersion: DEFAULT_SETTINGS.schemaVersion,
    aiConfig: migrateAi((r as { aiConfig?: unknown }).aiConfig),
    displayName: typeof r.displayName === "string" ? cleanLabel(r.displayName) : undefined,
  } as UserSettings;
}

/** Móc chính sách tổ chức (ORG-01): phủ giá trị ép buộc khi đọc, bỏ khóa bị khóa khi ghi. Giá trị ép không được lưu xuống tệp. */
export interface SettingsPolicyHooks {
  overlay(s: UserSettings): UserSettings;
  strip<T extends Partial<UserSettings>>(patch: T): T;
}
const NO_SETTINGS_POLICY: SettingsPolicyHooks = { overlay: (s) => s, strip: (p) => p };

export class SettingsStore {
  private store: JsonStore<UserSettings>;
  constructor(
    dir: string,
    private policy: SettingsPolicyHooks = NO_SETTINGS_POLICY,
  ) {
    this.store = new JsonStore(path.join(dir, "settings.json"), () => ({ ...DEFAULT_SETTINGS }), migrateSettings);
  }
  async get() {
    return this.policy.overlay(await this.store.read());
  }
  async set(patch: Partial<UserSettings>) {
    const next = { ...(await this.store.read()), ...this.policy.strip(patch) };
    await this.store.write(next);
    this.onChange?.();
    return this.policy.overlay(next);
  }
  async reset() {
    await this.store.write({ ...DEFAULT_SETTINGS });
    this.onChange?.();
    return this.policy.overlay({ ...DEFAULT_SETTINGS });
  }
  /** SYNC-01: báo sau mỗi lần ghi (đánh dấu cần đồng bộ). */
  onChange?: () => void;
}

export class SessionStore {
  private store: JsonStore<{ v: 1; tabs: SessionTab[] }>;
  constructor(dir: string) {
    this.store = new JsonStore(path.join(dir, "session.json"), () => ({ v: 1, tabs: [] }));
  }
  async load() {
    return (await this.store.read()).tabs;
  }
  async save(tabs: SessionTab[]) {
    await this.store.write({ v: 1, tabs });
  }
}

/** Giới hạn bản phục hồi (bảo mật: renderer bị chiếm không thể làm đầy đĩa). */
export const RECOVERY_LIMITS = { perSnapshot: 512 * 1024 * 1024, snapshots: 100, total: 2 * 1024 * 1024 * 1024 };

/** Snapshot phục hồi tách khỏi tệp gốc (RecoverySnapshot §4). */
export class RecoveryStore {
  constructor(private dir: string) {}
  async assertQuota(docId: string, size: number): Promise<void> {
    this.files(docId);
    const sizes = new Map<string, number>();
    let names: string[] = [];
    try {
      names = await fsp.readdir(this.dir);
    } catch {
      names = [];
    }
    for (const n of names) {
      if (!n.endsWith(".bin")) continue;
      const st = await fsp.stat(path.join(this.dir, n)).catch(() => null);
      if (st?.isFile()) sizes.set(n.slice(0, -4), st.size);
    }
    checkQuota(sizes, docId, size, { perItem: RECOVERY_LIMITS.perSnapshot, count: RECOVERY_LIMITS.snapshots, total: RECOVERY_LIMITS.total }, "recovery");
  }
  private files(docId: string) {
    if (!/^[\w-]+$/.test(docId)) throw new TakiError("INVALID_FILE", "docId");
    return { meta: path.join(this.dir, `${docId}.json`), bin: path.join(this.dir, `${docId}.bin`) };
  }
  async write(meta: Omit<RecoverySnapshotMeta, "checksum" | "time" | "size">, bytes: Uint8Array) {
    const f = this.files(meta.docId);
    const full: RecoverySnapshotMeta = { ...meta, checksum: sha256(bytes), time: Date.now(), size: bytes.byteLength };
    // Xếp hàng khóa NGAY (đồng bộ) trước mọi await: nếu mkdir chạy trước khóa, discard() gọi xen vào sẽ
    // lấy khóa trước rồi bản nháp bị ghi lại (“sống lại”) sau khi đã bỏ.
    await withFileLock(f.bin, async () => {
      await fsp.mkdir(this.dir, { recursive: true });
      await atomicWrite(f.bin, bytes);
      await atomicWrite(f.meta, new TextEncoder().encode(JSON.stringify(full)));
    });
  }
  async list(): Promise<RecoverySnapshotMeta[]> {
    let names: string[] = [];
    try {
      names = await fsp.readdir(this.dir);
    } catch {
      return [];
    }
    const out: RecoverySnapshotMeta[] = [];
    for (const n of names.filter((x) => x.endsWith(".json"))) {
      try {
        const m = JSON.parse(await fsp.readFile(path.join(this.dir, n), "utf8")) as RecoverySnapshotMeta;
        out.push(m);
      } catch {
        /* bỏ qua meta hỏng */
      }
    }
    return out.sort((a, b) => b.time - a.time);
  }
  async read(docId: string) {
    const f = this.files(docId);
    const meta = JSON.parse(await fsp.readFile(f.meta, "utf8")) as RecoverySnapshotMeta;
    const bytes = new Uint8Array(await fsp.readFile(f.bin));
    if (sha256(bytes) !== meta.checksum) throw new TakiError("INVALID_FILE", "checksum");
    return { meta, bytes };
  }
  async discard(docId: string) {
    const f = this.files(docId);
    // Cùng khóa với write: bản ghi đang dở không thể "hồi sinh" sau khi đã bỏ.
    await withFileLock(f.bin, async () => {
      await fsp.rm(f.meta, { force: true });
      await fsp.rm(f.bin, { force: true });
    });
  }
}

/** Kho JSON theo không gian tên, ghi nguyên tử, mỗi namespace một tệp trong userData/kv. */
/** Giới hạn kho kv (bảo mật: renderer bị chiếm không thể làm đầy đĩa). Tính theo BYTE UTF-8, không phải độ dài chuỗi. */
export const KV_LIMITS = { perNamespace: 8 * 1024 * 1024, namespaces: 64, total: 64 * 1024 * 1024 };

/** Kiểm hạn mức: `sizes` = kích thước hiện có theo namespace (byte). Ném STORAGE_FULL khi vượt. */
export function checkQuota(sizes: Map<string, number>, key: string, bytes: number, lim: { perItem: number; count: number; total: number }, what: string): void {
  if (bytes > lim.perItem) throw new TakiError("STORAGE_FULL", `${what}TooLarge`);
  if (!sizes.has(key) && sizes.size >= lim.count) throw new TakiError("STORAGE_FULL", `${what}TooMany`);
  let total = bytes;
  for (const [k, v] of sizes) if (k !== key) total += v;
  if (total > lim.total) throw new TakiError("STORAGE_FULL", `${what}Total`);
}

export class KvStore {
  constructor(private dir: string) {}
  /** Kích thước (byte) từng namespace đang có trên đĩa. */
  async sizes(): Promise<Map<string, number>> {
    const out = new Map<string, number>();
    let names: string[] = [];
    try {
      names = await fsp.readdir(this.dir);
    } catch {
      return out;
    }
    for (const n of names) {
      if (!n.endsWith(".json") || n.startsWith(".")) continue;
      const st = await fsp.stat(path.join(this.dir, n)).catch(() => null);
      if (st?.isFile()) out.set(n.slice(0, -5), st.size);
    }
    return out;
  }
  /** Hạn mức cho một lần ghi từ renderer (byte UTF-8 của JSON). */
  async assertQuota(ns: string, json: string): Promise<void> {
    this.file(ns);
    checkQuota(await this.sizes(), ns, Buffer.byteLength(json, "utf8"), { perItem: KV_LIMITS.perNamespace, count: KV_LIMITS.namespaces, total: KV_LIMITS.total }, "kv");
  }
  private file(ns: string) {
    if (!/^[a-z0-9][a-z0-9.-]{0,63}$/.test(ns)) throw new TakiError("PERMISSION_DENIED", "kvNamespace");
    return path.join(this.dir, `${ns}.json`);
  }
  async get(ns: string): Promise<unknown> {
    try {
      return JSON.parse(await fsp.readFile(this.file(ns), "utf8"));
    } catch {
      return null;
    }
  }
  async set(ns: string, value: unknown): Promise<void> {
    const f = this.file(ns);
    await fsp.mkdir(this.dir, { recursive: true });
    await withFileLock(f, () => atomicWrite(f, new TextEncoder().encode(JSON.stringify(value ?? null))));
    this.onChange?.(ns);
  }
  /**
   * Đọc-sửa-ghi dưới cùng khóa tệp với `set` (SYNC-01): một `set` đồng thời không thể chen giữa đọc và ghi.
   * `fn` trả `undefined` = không ghi.
   */
  async update(ns: string, fn: (cur: unknown) => unknown | undefined): Promise<void> {
    const f = this.file(ns);
    await fsp.mkdir(this.dir, { recursive: true });
    const wrote = await withFileLock(f, async () => {
      let cur: unknown = null;
      try {
        cur = JSON.parse(await fsp.readFile(f, "utf8"));
      } catch {
        cur = null;
      }
      const next = fn(cur);
      if (next === undefined) return false;
      await atomicWrite(f, new TextEncoder().encode(JSON.stringify(next ?? null)));
      return true;
    });
    if (wrote) this.onChange?.(ns);
  }
  /** SYNC-01: báo sau mỗi lần ghi namespace (đánh dấu cần đồng bộ). */
  onChange?: (ns: string) => void;
}

export interface HistoryEntry {
  id: string;
  time: number;
  size: number;
  name: string;
}

/**
 * Lịch sử phiên bản (CORE-12): trước mỗi lần Lưu đè, bản trên đĩa được chép vào userData/history.
 * Giới hạn theo số bản mỗi tệp và tổng dung lượng; bản cũ nhất bị xóa trước.
 */
export class HistoryStore {
  constructor(private dir: string, private maxPerFile = 20, private maxTotalBytes = 300 * 1024 * 1024) {}
  private keyOf(filePath: string) {
    const norm = process.platform === "win32" || process.platform === "darwin" ? filePath.toLowerCase() : filePath;
    return sha256(new TextEncoder().encode(norm)).slice(0, 32);
  }
  async snapshot(filePath: string): Promise<void> {
    let bytes: Uint8Array;
    try {
      bytes = new Uint8Array(await fsp.readFile(filePath));
    } catch {
      return; // tệp mới — không có bản cũ
    }
    const d = path.join(this.dir, this.keyOf(filePath));
    await fsp.mkdir(d, { recursive: true });
    const id = `${Date.now()}-${sha256(bytes).slice(0, 8)}`;
    await atomicWrite(path.join(d, `${id}.bin`), bytes);
    await atomicWrite(path.join(d, "meta.json"), new TextEncoder().encode(JSON.stringify({ name: baseName(filePath) })));
    await this.prune(d);
  }
  async list(filePath: string): Promise<HistoryEntry[]> {
    const d = path.join(this.dir, this.keyOf(filePath));
    let names: string[] = [];
    try {
      names = (await fsp.readdir(d)).filter((n) => n.endsWith(".bin"));
    } catch {
      return [];
    }
    const out: HistoryEntry[] = [];
    for (const n of names) {
      const st = await fsp.stat(path.join(d, n)).catch(() => null);
      if (st) out.push({ id: n.slice(0, -4), time: Number(n.split("-")[0]), size: st.size, name: baseName(filePath) });
    }
    return out.sort((a, b) => b.time - a.time);
  }
  async read(filePath: string, id: string): Promise<Uint8Array> {
    if (!/^\d+-[0-9a-f]{8}$/.test(id)) throw new TakiError("INVALID_FILE", "historyId");
    return new Uint8Array(await fsp.readFile(path.join(this.dir, this.keyOf(filePath), `${id}.bin`)));
  }
  private async prune(d: string) {
    const files = (await fsp.readdir(d)).filter((n) => n.endsWith(".bin")).sort();
    for (const n of files.slice(0, Math.max(0, files.length - this.maxPerFile))) await fsp.rm(path.join(d, n), { force: true });
    // Giới hạn tổng: xóa bản cũ nhất trên toàn bộ lịch sử
    const all: { p: string; t: number; s: number }[] = [];
    for (const sub of await fsp.readdir(this.dir).catch(() => [] as string[])) {
      for (const n of await fsp.readdir(path.join(this.dir, sub)).catch(() => [] as string[])) {
        if (!n.endsWith(".bin")) continue;
        const p = path.join(this.dir, sub, n);
        const st = await fsp.stat(p).catch(() => null);
        if (st) all.push({ p, t: Number(n.split("-")[0]), s: st.size });
      }
    }
    let total = all.reduce((a, b) => a + b.s, 0);
    for (const f of all.sort((a, b) => a.t - b.t)) {
      if (total <= this.maxTotalBytes) break;
      await fsp.rm(f.p, { force: true });
      total -= f.s;
    }
  }
}

/** Nguồn mẫu đã cài từ kho trực tuyến (TPL-01, xem catalog.ts). */
export interface InstalledTemplates {
  listInstalled(): Promise<TemplateRecord[]>;
  readInstalled(id: string): Promise<{ record: TemplateRecord; bytes: Uint8Array } | null>;
}

export class TemplateStore {
  constructor(private dir: string, private installed?: InstalledTemplates) {}
  private async bundled(): Promise<TemplateRecord[]> {
    try {
      const m = JSON.parse(await fsp.readFile(path.join(this.dir, "manifest.json"), "utf8")) as { templates: TemplateRecord[] };
      return m.templates.map((t) => ({ ...t, source: "bundled" as const }));
    } catch {
      return [];
    }
  }
  /** Mẫu có sẵn (chỉ đọc) + mẫu đã cài trực tuyến (id dạng "mau@khoa-danh-muc", không trùng mẫu có sẵn). */
  async list(): Promise<TemplateRecord[]> {
    const extra = this.installed ? await this.installed.listInstalled().catch(() => []) : [];
    return [...(await this.bundled()), ...extra];
  }
  async read(id: string) {
    const rec = (await this.bundled()).find((t) => t.id === id);
    if (!rec) {
      const inst = this.installed ? await this.installed.readInstalled(id) : null;
      if (inst) return inst;
      throw new TakiError("NOT_FOUND", "template");
    }
    const file = path.join(this.dir, rec.file);
    if (!path.resolve(file).startsWith(path.resolve(this.dir))) throw new TakiError("PATH_NOT_GRANTED");
    return { record: rec, bytes: new Uint8Array(await fsp.readFile(file)) };
  }
}
