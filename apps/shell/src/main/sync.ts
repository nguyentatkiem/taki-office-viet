import { randomUUID } from "node:crypto";
import { promises as fsp } from "node:fs";
import os from "node:os";
import path from "node:path";
import { policyDisables, type PolicyState } from "@taki/core";
import { defaultAdapters, type KvLike, type SettingsLike, SYNC_KV_NAMESPACES } from "./sync/adapters";
import { emptyState, listConflicts, nodeSyncFs, readDevices, SYNC_DIR_NAME, SyncFormatError, syncOnce, type ConflictEntry, type DeviceInfo, type SyncFs, type SyncState } from "./sync/engine";
import { expandPolicyPath } from "./policy";
import type { SyncStatus } from "../shared/api";
export type { SyncStatus };

/** SYNC-01 · Dịch vụ đồng bộ ở tiến trình Main (docs/P2_DAC_TA.md §3). */

export const SYNC_INTERVAL_MS = 5 * 60 * 1000;
export const SYNC_DEBOUNCE_MS = 3000;

interface LocalConfig {
  version: 1;
  deviceId: string;
  folder: string | null;
  lastSync: number | null;
  state: SyncState;
}

export interface SyncServiceDeps {
  userData: string;
  kv: KvLike;
  settings: SettingsLike;
  getPolicy: () => PolicyState;
  /** Gọi sau khi dữ liệu cục bộ được cập nhật từ thư mục. */
  onApplied?: (namespaces: string[]) => void;
  onStatus?: (s: SyncStatus) => void;
  fs?: SyncFs;
  now?: () => number;
  hostname?: string;
}

export class SyncService {
  private cfgFile: string;
  private cfg: LocalConfig | null = null;
  private running: Promise<void> | null = null;
  private again = false;
  private debounce: NodeJS.Timeout | null = null;
  private timer: NodeJS.Timeout | null = null;
  private applying = false;
  private lastReport: SyncStatus["lastReport"] = null;
  private error: SyncStatus["error"] = null;
  private devices: DeviceInfo[] = [];
  private conflictCount = 0;

  constructor(private deps: SyncServiceDeps) {
    this.cfgFile = path.join(deps.userData, "sync-state.json");
  }

  private get policy() {
    return this.deps.getPolicy().policy.sync;
  }
  private now() {
    return (this.deps.now ?? Date.now)();
  }

  private async load(): Promise<LocalConfig> {
    if (this.cfg) return this.cfg;
    let c: LocalConfig | null = null;
    try {
      const j = JSON.parse(await fsp.readFile(this.cfgFile, "utf8")) as LocalConfig;
      if (j && j.version === 1 && typeof j.deviceId === "string" && j.state?.version === 1) c = { ...j, folder: typeof j.folder === "string" ? j.folder : null, lastSync: j.lastSync ?? null };
    } catch {
      /* lần đầu hoặc hỏng → tạo mới (mất cơ sở = lần sau thư mục thắng, không mất dữ liệu) */
    }
    this.cfg = c ?? { version: 1, deviceId: randomUUID(), folder: null, lastSync: null, state: emptyState() };
    if (!c) await this.persist();
    return this.cfg;
  }
  private async persist() {
    if (!this.cfg) return;
    await fsp.mkdir(path.dirname(this.cfgFile), { recursive: true });
    const tmp = `${this.cfgFile}.tmp-${process.pid}`;
    await fsp.writeFile(tmp, JSON.stringify(this.cfg));
    await fsp.rename(tmp, this.cfgFile);
  }

  /** Thư mục hiệu lực theo chính sách + lựa chọn người dùng. */
  private effective(cfg: LocalConfig): { folder: string | null; source: SyncStatus["folderSource"]; disabledByPolicy: boolean; canChange: boolean } {
    const p = this.policy;
    if (p?.enabled === false || policyDisables(this.deps.getPolicy(), "SYNC-01")) return { folder: null, source: null, disabledByPolicy: true, canChange: false };
    if (p?.folder) return { folder: expandPolicyPath(p.folder), source: "policy", disabledByPolicy: false, canChange: false };
    const canChange = p?.allowUserFolder !== false;
    if (!canChange) return { folder: null, source: null, disabledByPolicy: false, canChange: false };
    return { folder: cfg.folder, source: cfg.folder ? "user" : null, disabledByPolicy: false, canChange: true };
  }

  async status(): Promise<SyncStatus> {
    const cfg = await this.load();
    const eff = this.effective(cfg);
    const devs = this.devices.length || !eff.folder ? this.devices : await readDevices(this.deps.fs ?? nodeSyncFs, path.join(eff.folder, SYNC_DIR_NAME)).catch(() => []);
    return {
      enabled: !!eff.folder,
      folder: eff.folder,
      folderSource: eff.source,
      disabledByPolicy: eff.disabledByPolicy,
      canChangeFolder: eff.canChange,
      running: !!this.running,
      lastSync: cfg.lastSync,
      lastReport: this.lastReport,
      error: this.error,
      itemCount: Object.keys(cfg.state.items).length,
      devices: devs.map((d) => ({ ...d, self: d.deviceId === cfg.deviceId })),
      deviceId: cfg.deviceId,
      deviceName: this.deviceName(),
      conflictCount: this.conflictCount,
      namespaces: [...SYNC_KV_NAMESPACES, "settings"],
    };
  }

  private deviceName() {
    return (this.deps.hostname ?? os.hostname()).slice(0, 100) || "Máy tính";
  }

  /** Người dùng chọn thư mục (đã qua hộp thoại của Main). */
  async setFolder(folder: string | null): Promise<SyncStatus> {
    const cfg = await this.load();
    if (!this.effective(cfg).canChange) throw Object.assign(new Error("policyLocked"), { code: "policyLocked" });
    if (folder !== null) {
      const st = await fsp.stat(folder).catch(() => null);
      if (!st?.isDirectory()) throw Object.assign(new Error("folderUnreachable"), { code: "folderUnreachable" });
      folder = path.resolve(folder);
    }
    cfg.folder = folder;
    if (folder === null) {
      this.devices = [];
      this.conflictCount = 0;
      this.lastReport = null;
      this.error = null;
    } else this.devices = [];
    await this.persist();
    this.emit();
    if (folder) void this.syncNow();
    return this.status();
  }

  /** Dữ liệu thuộc diện đồng bộ vừa đổi ở máy này → đồng bộ sau khi ngừng 3 giây. */
  markDirty(ns: string) {
    if (this.applying) return;
    if (ns !== "settings" && !(SYNC_KV_NAMESPACES as readonly string[]).includes(ns)) return;
    if (this.debounce) clearTimeout(this.debounce);
    this.debounce = setTimeout(() => {
      this.debounce = null;
      void this.syncNow();
    }, SYNC_DEBOUNCE_MS);
    this.debounce.unref?.();
  }

  start() {
    void this.syncNow();
    this.timer = setInterval(() => void this.syncNow(), SYNC_INTERVAL_MS);
    this.timer.unref?.();
  }
  stop() {
    if (this.timer) clearInterval(this.timer);
    if (this.debounce) clearTimeout(this.debounce);
    this.timer = this.debounce = null;
  }

  /** Một lượt đồng bộ; gọi chồng thì gộp thành thêm đúng một lượt sau lượt đang chạy. */
  syncNow(): Promise<void> {
    if (this.running) {
      this.again = true;
      return this.running;
    }
    this.running = (async () => {
      try {
        do {
          this.again = false;
          await this.runOnce();
        } while (this.again);
      } finally {
        this.running = null;
        this.emit();
      }
    })();
    this.emit();
    return this.running;
  }

  private async runOnce() {
    const cfg = await this.load();
    const eff = this.effective(cfg);
    if (!eff.folder) return;
    const folder = eff.folder;
    const st = await fsp.stat(folder).catch(() => null);
    if (!st?.isDirectory()) {
      this.error = { code: "folderUnreachable", detail: folder };
      return;
    }
    const locked = new Set(Object.keys(this.deps.getPolicy().policy.settings ?? {}));
    const adapters = defaultAdapters(this.deps.kv, this.deps.settings, () => locked).map((a) => ({
      ...a,
      apply: async (c: { id: string; data: unknown }[]) => {
        this.applying = true;
        try {
          await a.apply(c);
        } finally {
          this.applying = false;
        }
      },
    }));
    try {
      const { state, report } = await syncOnce({ folder, deviceId: cfg.deviceId, deviceName: this.deviceName(), adapters, fs: this.deps.fs, now: this.deps.now }, cfg.state);
      cfg.state = state;
      cfg.lastSync = this.now();
      await this.persist();
      this.error = null;
      this.devices = report.devices;
      this.lastReport = { pushed: report.pushed, pulled: report.pulled, gcRemoved: report.gcRemoved, conflicts: report.conflicts.length, skipped: report.skipped, tooLargeLocal: report.tooLargeLocal };
      this.conflictCount = (await listConflicts(folder, this.deps.fs).catch(() => [])).length;
      if (report.changedNamespaces.length) this.deps.onApplied?.(report.changedNamespaces);
    } catch (e) {
      this.error = e instanceof SyncFormatError ? { code: e.code } : { code: "io", detail: (e as Error).message?.slice(0, 300) };
    }
  }

  async conflicts(): Promise<ConflictEntry[]> {
    const s = await this.status();
    return s.folder ? listConflicts(s.folder, this.deps.fs).catch(() => []) : [];
  }
  async conflictsDir(): Promise<string | null> {
    const s = await this.status();
    if (!s.folder) return null;
    const d = path.join(s.folder, SYNC_DIR_NAME, "conflicts");
    await fsp.mkdir(d, { recursive: true }).catch(() => undefined);
    return d;
  }

  private emit() {
    if (!this.deps.onStatus) return;
    void this.status().then(this.deps.onStatus, () => undefined);
  }
}
