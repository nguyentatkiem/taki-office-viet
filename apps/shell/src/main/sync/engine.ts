import { createHash, randomBytes } from "node:crypto";
import { promises as fsp } from "node:fs";
import path from "node:path";

/**
 * SYNC-01 · Bộ máy đồng bộ qua thư mục (docs/P2_DAC_TA.md §3).
 * Không phụ thuộc Electron: hệ thống tệp và đồng hồ được tiêm vào để kiểm thử.
 *
 * Bố cục thư mục:
 *   TAKI Office Sync/format.json, devices/<deviceId>.json, items/<ns>/<id>.json,
 *   conflicts/<ns>/<id>.<device>.<time>.json
 *
 * Thứ tự revision: seq (đồng hồ Lamport — sửa sau khi đã thấy bản khác luôn lớn hơn, kể cả khi đồng hồ
 * máy lệch) → time → device. Hai bên cùng sửa từ một cơ sở: bản lớn hơn thắng, bản thua vào conflicts/.
 * Sửa thắng xóa (không mất dữ liệu). Chưa có cơ sở (lần đầu nối thư mục): bản trong thư mục thắng.
 */

export const SYNC_DIR_NAME = "TAKI Office Sync";
export const SYNC_FORMAT_VERSION = 1;
export const MAX_ITEM_BYTES = 1024 * 1024;
export const TOMBSTONE_TTL_MS = 90 * 24 * 3600 * 1000;

export interface Rev {
  time: number;
  device: string;
  seq: number;
}
export interface SyncItem {
  ns: string;
  id: string;
  rev: Rev;
  deleted?: boolean;
  data?: unknown;
}

/** Hệ thống tệp tối thiểu cho thư mục đồng bộ (có thể thay bằng bản giả lập lỗi khi kiểm thử). */
export interface SyncFs {
  readFile(p: string): Promise<string>;
  /** Ghi nguyên tử: tệp tạm cùng thư mục rồi đổi tên. */
  writeFile(p: string, data: string): Promise<void>;
  readdir(p: string): Promise<string[]>;
  size(p: string): Promise<number | null>;
  mkdirp(p: string): Promise<void>;
  rm(p: string): Promise<void>;
}

export const nodeSyncFs: SyncFs = {
  readFile: (p) => fsp.readFile(p, "utf8"),
  async writeFile(p, data) {
    await fsp.mkdir(path.dirname(p), { recursive: true });
    const tmp = path.join(path.dirname(p), `.${path.basename(p)}.tmp-${randomBytes(4).toString("hex")}`);
    const fh = await fsp.open(tmp, "w");
    try {
      await fh.writeFile(data, "utf8");
      await fh.sync();
    } finally {
      await fh.close();
    }
    try {
      await fsp.rename(tmp, p);
    } catch (e) {
      await fsp.rm(tmp, { force: true });
      throw e;
    }
  },
  async readdir(p) {
    try {
      return await fsp.readdir(p);
    } catch (e) {
      if ((e as NodeJS.ErrnoException).code === "ENOENT") return [];
      throw e;
    }
  },
  async size(p) {
    try {
      const s = await fsp.stat(p);
      return s.isFile() ? s.size : null;
    } catch {
      return null;
    }
  },
  mkdirp: async (p) => void (await fsp.mkdir(p, { recursive: true })),
  rm: (p) => fsp.rm(p, { force: true }),
};

/** Dữ liệu cục bộ theo namespace: đọc tất cả mục, áp thay đổi (data undefined = xóa). */
export interface SyncAdapter {
  ns: string;
  read(): Promise<Map<string, unknown>>;
  apply(changes: { id: string; data: unknown | undefined }[]): Promise<void>;
  /** Giá trị cục bộ chỉ là mặc định → lần nối đầu không cần lưu vào conflicts/. */
  isDefault?(id: string, data: unknown): boolean;
  /** Mục tạm thời không đồng bộ theo cả hai chiều (ví dụ cài đặt bị chính sách tổ chức ép). */
  skip?(id: string): boolean;
}

export interface BaseEntry {
  rev: Rev;
  hash: string;
}
export interface SyncState {
  version: 1;
  /** Thư mục mà các cơ sở bên dưới thuộc về; đổi thư mục → xóa cơ sở. */
  root: string | null;
  maxSeq: number;
  items: Record<string, BaseEntry>;
}
export const emptyState = (root: string | null = null): SyncState => ({ version: 1, root, maxSeq: 0, items: {} });

export type SkipReason = "conflictCopy" | "tooLarge" | "invalidJson" | "invalidItem" | "foreign";
export interface SyncReport {
  pushed: number;
  pulled: number;
  conflicts: { ns: string; id: string; winner: "local" | "remote" }[];
  skipped: { file: string; reason: SkipReason }[];
  /** Mục cục bộ quá lớn, không đẩy lên. */
  tooLargeLocal: string[];
  gcRemoved: number;
  changedNamespaces: string[];
  devices: DeviceInfo[];
}
export interface DeviceInfo {
  deviceId: string;
  name: string;
  lastSync: number;
}

export class SyncFormatError extends Error {
  constructor(public code: "formatNewer" | "formatForeign") {
    super(code);
  }
}

/** JSON ổn định (khóa sắp xếp) để băm so sánh nội dung. */
export function stableJson(v: unknown): string {
  if (v === undefined) return "null";
  if (v === null || typeof v !== "object") return JSON.stringify(v);
  if (Array.isArray(v)) return `[${v.map(stableJson).join(",")}]`;
  const o = v as Record<string, unknown>;
  return `{${Object.keys(o)
    .filter((k) => o[k] !== undefined)
    .sort()
    .map((k) => `${JSON.stringify(k)}:${stableJson(o[k])}`)
    .join(",")}}`;
}
const ABSENT = "∅";
export const hashData = (d: unknown): string => (d === undefined ? ABSENT : createHash("sha256").update(stableJson(d)).digest("hex"));

export function compareRev(a: Rev, b: Rev): number {
  return a.seq - b.seq || a.time - b.time || (a.device < b.device ? -1 : a.device > b.device ? 1 : 0);
}
const sameRev = (a: Rev | undefined, b: Rev | undefined) => !!a && !!b && compareRev(a, b) === 0;

/**
 * Tên tệp an toàn trên hệ thống tệp không phân biệt hoa/thường: giữ [a-z0-9_-], còn lại "~xx" (hex UTF-8).
 * Tên dài → "h-" + sha256. Ký tự " ", "(", ")", "." không bao giờ xuất hiện trong tên do ta tạo,
 * nên bản sao xung đột của ứng dụng đám mây ("x (1).json", "x (Máy A's conflicted copy).json") bị nhận ra.
 */
export function encodeId(id: string): string {
  let out = "";
  for (const b of Buffer.from(id, "utf8")) {
    const c = String.fromCharCode(b);
    out += /[a-z0-9_-]/.test(c) ? c : `~${b.toString(16).padStart(2, "0")}`;
  }
  return out.length > 100 || out.length === 0 ? `h-${createHash("sha256").update(id).digest("hex").slice(0, 40)}` : out;
}

function validRev(r: unknown): r is Rev {
  const x = r as Rev;
  return !!x && typeof x === "object" && Number.isFinite(x.time) && Number.isInteger(x.seq) && x.seq >= 0 && typeof x.device === "string" && x.device.length > 0 && x.device.length <= 128;
}

export interface EngineOptions {
  /** Thư mục người dùng chọn (engine dùng thư mục con SYNC_DIR_NAME). */
  folder: string;
  deviceId: string;
  deviceName: string;
  adapters: SyncAdapter[];
  fs?: SyncFs;
  now?: () => number;
}

/** Một lượt đồng bộ. Trả về trạng thái mới (caller tự lưu) và báo cáo. Không ném lỗi vì tệp hỏng; ném khi thư mục không truy cập được. */
export async function syncOnce(opts: EngineOptions, prev: SyncState): Promise<{ state: SyncState; report: SyncReport }> {
  const fs = opts.fs ?? nodeSyncFs;
  const now = opts.now ?? Date.now;
  const root = path.join(opts.folder, SYNC_DIR_NAME);
  const state: SyncState = prev.root === root ? structuredClone(prev) : emptyState(root);
  const report: SyncReport = { pushed: 0, pulled: 0, conflicts: [], skipped: [], tooLargeLocal: [], gcRemoved: 0, changedNamespaces: [], devices: [] };

  await ensureFormat(fs, root);

  for (const ad of opts.adapters) {
    const local = await ad.read();
    const { items: remote, unreadable } = await readRemote(fs, root, ad.ns, report);
    for (const it of remote.values()) state.maxSeq = Math.max(state.maxSeq, it.rev.seq);
    const keys = new Set<string>([...local.keys(), ...remote.keys()]);
    for (const k of Object.keys(state.items)) if (k.startsWith(`${ad.ns}/`)) keys.add(k.slice(ad.ns.length + 1));
    const applyLocal: { id: string; data: unknown | undefined }[] = [];

    const mint = (): Rev => ({ time: now(), device: opts.deviceId, seq: ++state.maxSeq });
    const push = async (id: string, data: unknown | undefined, rev: Rev) => {
      const item: SyncItem = data === undefined ? { ns: ad.ns, id, rev, deleted: true } : { ns: ad.ns, id, rev, data };
      await fs.writeFile(itemPath(root, ad.ns, id), JSON.stringify(item));
      state.items[`${ad.ns}/${id}`] = { rev, hash: hashData(data) };
      report.pushed++;
    };
    const saveConflict = async (item: SyncItem) => {
      const f = path.join(root, "conflicts", encodeId(ad.ns), `${encodeId(item.id)}.${encodeId(item.rev.device)}.${item.rev.time}.json`);
      await fs.writeFile(f, JSON.stringify(item));
    };

    for (const id of keys) {
      if (ad.skip?.(id)) continue;
      if (unreadable.has(id)) continue; // tệp đang tải dở/hỏng: không đoán, đợi lượt sau
      const key = `${ad.ns}/${id}`;
      const L = local.get(id);
      const R = remote.get(id);
      const B = state.items[key];
      const lHash = hashData(L);
      const rData = R && !R.deleted ? R.data : undefined;
      const rHash = R ? hashData(rData) : null;

      if (L !== undefined && Buffer.byteLength(JSON.stringify(L)) > MAX_ITEM_BYTES - 4096) {
        report.tooLargeLocal.push(key);
        continue;
      }

      if (!B) {
        if (!R) {
          if (L !== undefined) await push(id, L, mint());
          continue;
        }
        // Lần đầu thấy mục này: bản trong thư mục thắng; bản cục bộ khác (và không phải mặc định) vào conflicts/.
        if (L !== undefined && lHash !== rHash && !ad.isDefault?.(id, L)) {
          await saveConflict({ ns: ad.ns, id, rev: { time: now(), device: opts.deviceId, seq: 0 }, data: L });
          report.conflicts.push({ ns: ad.ns, id, winner: "remote" });
        }
        if (lHash !== rHash && !(L === undefined && R.deleted)) {
          applyLocal.push({ id, data: rData });
          report.pulled++;
        }
        state.items[key] = { rev: R.rev, hash: rHash! };
        continue;
      }

      const localChanged = lHash !== B.hash;
      // Mục trong thư mục biến mất (thư mục bị dọn/tombstone đã thu gom): coi như không đổi phía xa.
      const remoteChanged = !!R && !sameRev(R.rev, B.rev);

      if (!localChanged && !remoteChanged) {
        if (!R && L !== undefined) await push(id, L, B.rev); // khôi phục tệp bị mất trong thư mục
        else if (!R && L === undefined) delete state.items[key];
        continue;
      }
      if (localChanged && !remoteChanged) {
        await push(id, L, mint());
        continue;
      }
      if (!localChanged && remoteChanged) {
        if (lHash !== rHash) {
          applyLocal.push({ id, data: rData });
          report.pulled++;
        }
        state.items[key] = { rev: R!.rev, hash: rHash! };
        continue;
      }
      // Cả hai cùng đổi.
      if (lHash === rHash) {
        state.items[key] = { rev: R!.rev, hash: rHash };
        continue;
      }
      const localRev = mint();
      let localWins: boolean;
      if (L === undefined && !R!.deleted) localWins = false; // sửa thắng xóa
      else if (L !== undefined && R!.deleted) localWins = true;
      else localWins = compareRev(localRev, R!.rev) > 0;
      if (localWins) {
        if (!R!.deleted) {
          await saveConflict(R!);
          report.conflicts.push({ ns: ad.ns, id, winner: "local" });
        }
        await push(id, L, localRev);
      } else {
        if (L !== undefined) {
          await saveConflict({ ns: ad.ns, id, rev: localRev, data: L });
          report.conflicts.push({ ns: ad.ns, id, winner: "remote" });
        }
        applyLocal.push({ id, data: rData });
        report.pulled++;
        state.items[key] = { rev: R!.rev, hash: rHash! };
      }
    }

    // Thu gom tombstone quá hạn (chỉ khi cục bộ cũng không còn mục đó).
    for (const [id, it] of remote) {
      if (it.deleted && now() - it.rev.time > TOMBSTONE_TTL_MS && !local.has(id) && !applyLocal.some((c) => c.id === id && c.data !== undefined)) {
        await fs.rm(itemPath(root, ad.ns, id));
        delete state.items[`${ad.ns}/${id}`];
        report.gcRemoved++;
      }
    }

    if (applyLocal.length) {
      await ad.apply(applyLocal);
      report.changedNamespaces.push(ad.ns);
    }
  }

  // Thiết bị
  const t = now();
  await fs.writeFile(path.join(root, "devices", `${encodeId(opts.deviceId)}.json`), JSON.stringify({ deviceId: opts.deviceId, name: opts.deviceName, lastSync: t }));
  report.devices = await readDevices(fs, root);
  return { state, report };
}

function itemPath(root: string, ns: string, id: string) {
  return path.join(root, "items", encodeId(ns), `${encodeId(id)}.json`);
}

async function ensureFormat(fs: SyncFs, root: string) {
  const f = path.join(root, "format.json");
  let raw: string | null = null;
  try {
    raw = await fs.readFile(f);
  } catch {
    raw = null;
  }
  if (raw === null) {
    await fs.mkdirp(root);
    await fs.writeFile(f, JSON.stringify({ format: "taki-sync", version: SYNC_FORMAT_VERSION }));
    return;
  }
  let j: { format?: unknown; version?: unknown };
  try {
    j = JSON.parse(raw);
  } catch {
    return; // đang tải dở — các tệp mục vẫn được kiểm từng cái
  }
  if (j.format !== "taki-sync") throw new SyncFormatError("formatForeign");
  if (typeof j.version === "number" && j.version > SYNC_FORMAT_VERSION) throw new SyncFormatError("formatNewer");
}

async function readRemote(fs: SyncFs, root: string, ns: string, report: SyncReport) {
  const dir = path.join(root, "items", encodeId(ns));
  const items = new Map<string, SyncItem>();
  const unreadable = new Set<string>();
  for (const name of await fs.readdir(dir)) {
    if (name.startsWith(".")) continue; // tệp tạm của ta / tệp ẩn
    const rel = path.join("items", encodeId(ns), name);
    if (!/^[a-z0-9_~-]+\.json$/.test(name)) {
      report.skipped.push({ file: rel, reason: /\(|conflict|xung đột/i.test(name) ? "conflictCopy" : "foreign" });
      continue;
    }
    const p = path.join(dir, name);
    const size = await fs.size(p);
    if (size === null) continue;
    const stem = name.slice(0, -5);
    if (size > MAX_ITEM_BYTES) {
      report.skipped.push({ file: rel, reason: "tooLarge" });
      continue;
    }
    let it: SyncItem;
    try {
      it = JSON.parse(await fs.readFile(p));
    } catch {
      report.skipped.push({ file: rel, reason: "invalidJson" });
      // Không biết id thật; nếu tên tệp là id mã hóa trực tiếp thì đánh dấu id đó để không ghi đè.
      const id = decodeId(stem);
      if (id !== null) unreadable.add(id);
      continue;
    }
    if (!it || typeof it !== "object" || it.ns !== ns || typeof it.id !== "string" || !validRev(it.rev) || (!it.deleted && !("data" in it))) {
      report.skipped.push({ file: rel, reason: "invalidItem" });
      continue;
    }
    if (encodeId(it.id) !== stem) {
      // "x-conflict-…": tên tệp không khớp id bên trong
      report.skipped.push({ file: rel, reason: /conflict/i.test(name) ? "conflictCopy" : "invalidItem" });
      continue;
    }
    items.set(it.id, it);
  }
  return { items, unreadable };
}

function decodeId(stem: string): string | null {
  if (stem.startsWith("h-")) return null;
  const bytes: number[] = [];
  for (let i = 0; i < stem.length; i++) {
    if (stem[i] === "~") {
      const h = stem.slice(i + 1, i + 3);
      if (!/^[0-9a-f]{2}$/.test(h)) return null;
      bytes.push(parseInt(h, 16));
      i += 2;
    } else bytes.push(stem.charCodeAt(i));
  }
  return Buffer.from(bytes).toString("utf8");
}

export async function readDevices(fs: SyncFs, root: string): Promise<DeviceInfo[]> {
  const out: DeviceInfo[] = [];
  for (const name of await fs.readdir(path.join(root, "devices"))) {
    if (!/^[a-z0-9_~-]+\.json$/.test(name)) continue;
    try {
      const d = JSON.parse(await fs.readFile(path.join(root, "devices", name))) as DeviceInfo;
      if (typeof d.deviceId === "string" && typeof d.name === "string" && Number.isFinite(d.lastSync)) out.push({ deviceId: d.deviceId, name: d.name.slice(0, 200), lastSync: d.lastSync });
    } catch {
      /* đang tải dở */
    }
  }
  return out.sort((a, b) => b.lastSync - a.lastSync);
}

export interface ConflictEntry {
  ns: string;
  id: string;
  device: string;
  time: number;
  file: string;
}
export async function listConflicts(folder: string, fs: SyncFs = nodeSyncFs): Promise<ConflictEntry[]> {
  const root = path.join(folder, SYNC_DIR_NAME, "conflicts");
  const out: ConflictEntry[] = [];
  for (const nsDir of await fs.readdir(root)) {
    if (nsDir.startsWith(".")) continue;
    for (const name of await fs.readdir(path.join(root, nsDir))) {
      if (name.startsWith(".") || !name.endsWith(".json")) continue;
      const p = path.join(root, nsDir, name);
      if ((await fs.size(p)) === null || (await fs.size(p))! > MAX_ITEM_BYTES) continue;
      try {
        const it = JSON.parse(await fs.readFile(p)) as SyncItem;
        if (typeof it.ns === "string" && typeof it.id === "string" && validRev(it.rev)) out.push({ ns: it.ns, id: it.id, device: it.rev.device, time: it.rev.time, file: p });
      } catch {
        /* bỏ qua */
      }
    }
  }
  return out.sort((a, b) => b.time - a.time);
}
