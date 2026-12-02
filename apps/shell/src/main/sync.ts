import { randomUUID } from "node:crypto";
import { promises as fsp } from "node:fs";
import os from "node:os";
import path from "node:path";
import { policyDisables, profilesLocked, TakiError, type PolicyState } from "@taki/core";
import { defaultAdapters, type KvLike, type SettingsLike, SYNC_KV_NAMESPACES } from "./sync/adapters";
import { assertNoSyncSymlink, emptyState, listConflicts, nodeSyncFs, readDevices, SYNC_DIR_NAME, SyncFormatError, syncOnce, type ConflictEntry, type DeviceInfo, type SyncFs, type SyncState } from "./sync/engine";
import { tryExpandPolicyPath } from "./policy";
import { atomicWrite, withFileLock } from "./fs-utils";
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
  /** Lần sửa cục bộ gần nhất theo namespace (đồng hồ máy này + seq Lamport lúc sửa) — revision của bản đẩy lên. */
  dirty?: Record<string, { time: number; seq: number }>;
}
const DEVICE_ID_RE = /^[A-Za-z0-9-]{8,64}$/;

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
  /** Số lần ghi của chính bộ đồng bộ đang chờ báo onChange, theo namespace — không đánh dấu "cần đồng bộ" cho chúng. */
  private ownWrites = new Map<string, number>();
  private lastReport: SyncStatus["lastReport"] = null;
  private error: SyncStatus["error"] = null;
  private devices: DeviceInfo[] = [];
  private conflictCount = 0;

  private deviceFile: string;
  constructor(private deps: SyncServiceDeps) {
    this.cfgFile = path.join(deps.userData, "sync-state.json");
    this.deviceFile = path.join(deps.userData, "sync-device.json");
  }

  private get policy() {
    return this.deps.getPolicy().policy.sync;
  }
  private now() {
    return (this.deps.now ?? Date.now)();
  }

  private loading: Promise<LocalConfig> | null = null;
  private load(): Promise<LocalConfig> {
    if (this.cfg) return Promise.resolve(this.cfg);
    return (this.loading ??= this.doLoad());
  }
  private async doLoad(): Promise<LocalConfig> {
    let c: LocalConfig | null = null;
    let raw = "";
    try {
      raw = await fsp.readFile(this.cfgFile, "utf8");
      const j = JSON.parse(raw) as LocalConfig;
      if (j && j.version === 1 && typeof j.deviceId === "string" && j.state?.version === 1 && j.state.items && typeof j.state.items === "object") {
        c = { ...j, folder: typeof j.folder === "string" ? j.folder : null, lastSync: j.lastSync ?? null, dirty: j.dirty && typeof j.dirty === "object" ? j.dirty : {} };
      }
    } catch {
      /* lần đầu hoặc hỏng */
    }
    // Định danh máy + thư mục giữ riêng trong sync-device.json: trạng thái hỏng không biến máy này thành "máy mới".
    let dev: { deviceId?: unknown; folder?: unknown } = {};
    try {
      dev = JSON.parse(await fsp.readFile(this.deviceFile, "utf8"));
    } catch {
      dev = {};
    }
    const fromDev = typeof dev.deviceId === "string" && DEVICE_ID_RE.test(dev.deviceId) ? dev.deviceId : null;
    const fromRaw = /"deviceId"\s*:\s*"([A-Za-z0-9-]{8,64})"/.exec(raw)?.[1] ?? null;
    const deviceId = fromDev ?? (c && DEVICE_ID_RE.test(c.deviceId) ? c.deviceId : null) ?? fromRaw ?? randomUUID();
    if (c) c.deviceId = deviceId;
    // Hỏng/mất trạng thái → mất cơ sở (lần sau như nối lần đầu: thư mục thắng, bản cục bộ khác vào conflicts/).
    this.cfg = c ?? { version: 1, deviceId, folder: typeof dev.folder === "string" ? dev.folder : null, lastSync: null, state: emptyState(), dirty: {} };
    await this.persist();
    return this.cfg;
  }
  private async persist() {
    const cfg = this.cfg;
    if (!cfg) return;
    await fsp.mkdir(path.dirname(this.cfgFile), { recursive: true });
    await withFileLock(this.cfgFile, async () => {
      await atomicWrite(this.cfgFile, new TextEncoder().encode(JSON.stringify(cfg)));
      await atomicWrite(this.deviceFile, new TextEncoder().encode(JSON.stringify({ deviceId: cfg.deviceId, folder: cfg.folder })));
    });
  }

  /** Thư mục hiệu lực theo chính sách + lựa chọn người dùng. */
  private effective(cfg: LocalConfig): { folder: string | null; source: SyncStatus["folderSource"]; disabledByPolicy: boolean; canChange: boolean } {
    const p = this.policy;
    if (p?.enabled === false || policyDisables(this.deps.getPolicy(), "SYNC-01")) return { folder: null, source: null, disabledByPolicy: true, canChange: false };
    if (p?.folder) {
      // Thư mục ép buộc không mở rộng an toàn được (tên người dùng lạ, có "..") → tắt, không rơi về thư mục người dùng chọn.
      const folder = tryExpandPolicyPath(p.folder);
      return { folder, source: "policy", disabledByPolicy: !folder, canChange: false };
    }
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
    if (ns !== "settings" && !(SYNC_KV_NAMESPACES as readonly string[]).includes(ns)) return;
    // Lần ghi của chính bộ đồng bộ (khi áp dữ liệu kéo về) — chỉ bỏ qua đúng lần đó, không nuốt lần ghi của người dùng.
    const own = this.ownWrites.get(ns) ?? 0;
    if (own > 0) {
      this.ownWrites.set(ns, own - 1);
      return;
    }
    // Ghi lại thời điểm SỬA (và seq Lamport kế tiếp): bản đẩy lên mang revision của lúc sửa, không phải lúc đồng bộ.
    if (this.cfg) {
      this.cfg.dirty ??= {};
      this.cfg.dirty[ns] = { time: this.now(), seq: this.cfg.state.maxSeq + 1 };
      void this.persist().catch(() => undefined);
    }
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
    const pol = this.deps.getPolicy();
    const profilesAllowed = !profilesLocked(pol) && !policyDisables(pol, "VN-04");
    const adapters = defaultAdapters(this.ownKv(), this.ownSettings(), () => locked, { profiles: profilesAllowed });
    const dirtyAtStart = { ...(cfg.dirty ?? {}) };
    try {
      const { state, report } = await syncOnce(
        { folder, deviceId: cfg.deviceId, deviceName: this.deviceName(), adapters, fs: this.deps.fs, now: this.deps.now, localChange: (ns) => dirtyAtStart[ns] },
        cfg.state,
      );
      cfg.state = state;
      // Bản sửa đã được đẩy/giải quyết trong lượt này; lần sửa mới hơn (đến giữa lượt) được giữ cho lượt sau.
      for (const [ns, d] of Object.entries(dirtyAtStart)) if (cfg.dirty?.[ns] === d) delete cfg.dirty[ns];
      if (report.retry) this.again = true;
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

  private ownWrite(ns: string, delta: 1 | -1) {
    this.ownWrites.set(ns, Math.max(0, (this.ownWrites.get(ns) ?? 0) + delta));
  }
  /** kv cho adapter: đếm lần ghi của chính bộ đồng bộ (ngay trước khi ghi, trong khóa) để markDirty bỏ qua đúng lần đó. */
  private ownKv(): KvLike {
    const kv = this.deps.kv;
    return {
      get: (ns) => kv.get(ns),
      set: async (ns, v) => {
        this.ownWrite(ns, 1);
        try {
          await kv.set(ns, v);
        } catch (e) {
          this.ownWrite(ns, -1);
          throw e;
        }
      },
      update: kv.update
        ? async (ns, fn) => {
            let counted = false;
            try {
              await kv.update!(ns, (cur) => {
                const next = fn(cur);
                if (next !== undefined) {
                  this.ownWrite(ns, 1);
                  counted = true;
                }
                return next;
              });
            } catch (e) {
              if (counted) this.ownWrite(ns, -1);
              throw e;
            }
          }
        : undefined,
    };
  }
  private ownSettings(): SettingsLike {
    const st = this.deps.settings;
    return {
      get: () => st.get(),
      set: async (patch) => {
        this.ownWrite("settings", 1);
        try {
          return await st.set(patch);
        } catch (e) {
          this.ownWrite("settings", -1);
          throw e;
        }
      },
    };
  }

  async conflicts(): Promise<ConflictEntry[]> {
    const s = await this.status();
    return s.folder ? listConflicts(s.folder, this.deps.fs).catch(() => []) : [];
  }
  /**
   * Thư mục xung đột để mở bằng trình quản lý tệp. Chỉ trả về khi mọi thành phần từ "TAKI Office Sync"
   * trở xuống là THƯ MỤC THẬT (không phải liên kết/tệp) — người ghi được thư mục đồng bộ không thể khiến
   * ứng dụng mở một tệp chạy được thay cho thư mục.
   */
  async conflictsDir(): Promise<string | null> {
    const s = await this.status();
    if (!s.folder) return null;
    const root = path.join(s.folder, SYNC_DIR_NAME);
    const d = path.join(root, "conflicts");
    await assertNoSyncSymlink(d);
    await fsp.mkdir(d, { recursive: true }).catch(() => undefined);
    for (const p of [root, d]) {
      const st = await fsp.lstat(p).catch(() => null);
      if (!st || st.isSymbolicLink() || !st.isDirectory()) throw new TakiError("PERMISSION_DENIED", "syncConflictsNotDir");
    }
    return d;
  }

  private emit() {
    if (!this.deps.onStatus) return;
    void this.status().then(this.deps.onStatus, () => undefined);
  }
}
