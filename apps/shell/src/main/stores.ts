import { promises as fsp } from "node:fs";
import path from "node:path";
import { DEFAULT_SETTINGS, TakiError, baseName, formatFromName, type RecentEntry, type RecoverySnapshotMeta, type TemplateRecord, type UserSettings } from "@taki/core";
import type { SessionTab } from "../shared/api";
import { atomicWrite, JsonStore, sha256, withFileLock } from "./fs-utils";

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
      items.map(async (e) => {
        const st = await fsp.stat(e.path).catch(() => null);
        return { ...e, missing: !st?.isFile(), size: st?.size, mtimeMs: st ? Math.floor(st.mtimeMs) : undefined };
      }),
    );
    return checked.sort((a, b) => Number(b.pinned) - Number(a.pinned) || b.openedAt - a.openedAt);
  }
  async add(p: string): Promise<void> {
    const fmt = formatFromName(p);
    if (!fmt) return;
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
    aiConfig: { enabled: false },
  } as UserSettings;
}

export class SettingsStore {
  private store: JsonStore<UserSettings>;
  constructor(dir: string) {
    this.store = new JsonStore(path.join(dir, "settings.json"), () => ({ ...DEFAULT_SETTINGS }), migrateSettings);
  }
  get() {
    return this.store.read();
  }
  async set(patch: Partial<UserSettings>) {
    const next = { ...(await this.store.read()), ...patch };
    await this.store.write(next);
    return next;
  }
  async reset() {
    await this.store.write({ ...DEFAULT_SETTINGS });
    return { ...DEFAULT_SETTINGS };
  }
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

/** Snapshot phục hồi tách khỏi tệp gốc (RecoverySnapshot §4). */
export class RecoveryStore {
  constructor(private dir: string) {}
  private files(docId: string) {
    if (!/^[\w-]+$/.test(docId)) throw new TakiError("INVALID_FILE", "docId");
    return { meta: path.join(this.dir, `${docId}.json`), bin: path.join(this.dir, `${docId}.bin`) };
  }
  async write(meta: Omit<RecoverySnapshotMeta, "checksum" | "time" | "size">, bytes: Uint8Array) {
    await fsp.mkdir(this.dir, { recursive: true });
    const f = this.files(meta.docId);
    const full: RecoverySnapshotMeta = { ...meta, checksum: sha256(bytes), time: Date.now(), size: bytes.byteLength };
    await withFileLock(f.bin, async () => {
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
export class KvStore {
  constructor(private dir: string) {}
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
  }
}

export class TemplateStore {
  constructor(private dir: string) {}
  async list(): Promise<TemplateRecord[]> {
    try {
      const m = JSON.parse(await fsp.readFile(path.join(this.dir, "manifest.json"), "utf8")) as { templates: TemplateRecord[] };
      return m.templates;
    } catch {
      return [];
    }
  }
  async read(id: string) {
    const rec = (await this.list()).find((t) => t.id === id);
    if (!rec) throw new TakiError("NOT_FOUND", "template");
    const file = path.join(this.dir, rec.file);
    if (!path.resolve(file).startsWith(path.resolve(this.dir))) throw new TakiError("PATH_NOT_GRANTED");
    return { record: rec, bytes: new Uint8Array(await fsp.readFile(file)) };
  }
}
