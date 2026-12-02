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
/** seq lớn hơn mức này bị coi là mục hỏng/giả: số thực lớn làm `seq + 1 === seq`, phá thứ tự Lamport. */
export const MAX_SEQ = 2 ** 40;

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

/**
 * Bảo mật: thư mục đồng bộ có thể bị người khác ghi (NAS, thư mục chia sẻ). Mọi thành phần đường dẫn từ
 * "TAKI Office Sync" trở xuống phải là thư mục thật, không phải liên kết tượng trưng — nếu không, một liên kết
 * do kẻ khác đặt sẽ chuyển việc ghi/xóa của ta ra ngoài thư mục đồng bộ. Thư mục người dùng chọn (phía trên)
 * được phép là liên kết (vd. ~/OneDrive).
 */
export async function assertNoSyncSymlink(p: string, opts: { file?: boolean } = {}): Promise<void> {
  const parts: string[] = [];
  let cur = opts.file ? p : path.join(p, "_");
  for (let i = 0; i < 64; i++) {
    const parent = path.dirname(cur);
    if (parent === cur) return; // không nằm trong thư mục đồng bộ: không kiểm
    cur = parent;
    parts.push(cur);
    if (path.basename(cur) === SYNC_DIR_NAME) break;
  }
  if (path.basename(parts[parts.length - 1] ?? "") !== SYNC_DIR_NAME) return;
  const targets = opts.file ? [p, ...parts] : parts;
  for (const d of targets) {
    const st = await fsp.lstat(d).catch(() => null);
    if (st?.isSymbolicLink()) throw Object.assign(new Error(`symlink in sync folder: ${d}`), { code: "ESYNCSYMLINK" });
  }
}

export const nodeSyncFs: SyncFs = {
  async readFile(p) {
    await assertNoSyncSymlink(p, { file: true });
    return fsp.readFile(p, "utf8");
  },
  async writeFile(p, data) {
    await assertNoSyncSymlink(path.dirname(p));
    await fsp.mkdir(path.dirname(p), { recursive: true });
    await assertNoSyncSymlink(path.dirname(p));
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
      await assertNoSyncSymlink(p);
      const st = await fsp.lstat(p).catch(() => null);
      if (st?.isSymbolicLink()) throw Object.assign(new Error(`symlink in sync folder: ${p}`), { code: "ESYNCSYMLINK" });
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
  async mkdirp(p) {
    await assertNoSyncSymlink(p);
    await fsp.mkdir(p, { recursive: true });
    await assertNoSyncSymlink(p);
  },
  async rm(p) {
    await assertNoSyncSymlink(path.dirname(p));
    await fsp.rm(p, { force: true });
  },
};

/** Một thay đổi cần áp vào dữ liệu cục bộ. `expectHash` = băm giá trị cục bộ lúc `read()` (để phát hiện sửa giữa lượt). */
export interface ApplyChange {
  id: string;
  data: unknown | undefined;
  expectHash?: string;
}
export interface ApplyResult {
  /** Mục cục bộ đã đổi kể từ `read()` (người dùng sửa giữa lượt): không áp, giữ cơ sở cũ để lượt sau xử lý như xung đột. */
  deferred?: string[];
  /** Dữ liệu từ thư mục không hợp lệ: không áp (giá trị cục bộ sẽ được đẩy lại). */
  rejected?: string[];
}

/** Dữ liệu cục bộ theo namespace: đọc tất cả mục, áp thay đổi (data undefined = xóa). */
export interface SyncAdapter {
  ns: string;
  read(): Promise<Map<string, unknown>>;
  apply(changes: ApplyChange[]): Promise<ApplyResult | void>;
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
  /** Định danh ngẫu nhiên của thư mục đồng bộ (format.json). Khác → thư mục đã bị thay: coi như nối lần đầu. */
  folderId?: string;
  maxSeq: number;
  items: Record<string, BaseEntry>;
  /** Thời điểm (đồng hồ máy này) lần đầu thấy tombstone — dùng để thu gom, không tin đồng hồ máy đã xóa. */
  tombSeen?: Record<string, number>;
}
export const emptyState = (root: string | null = null): SyncState => ({ version: 1, root, maxSeq: 0, items: {}, tombSeen: {} });

export type SkipReason = "conflictCopy" | "tooLarge" | "invalidJson" | "invalidItem" | "foreign" | "unreadable" | "invalidData";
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
  /** Có mục bị hoãn (người dùng sửa giữa lượt) → nên chạy thêm một lượt. */
  retry: boolean;
  /** Thư mục đã bị thay bằng thư mục đồng bộ khác (folderId khác) → cơ sở đã được đặt lại. */
  folderReplaced: boolean;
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
  return (
    !!x &&
    typeof x === "object" &&
    Number.isFinite(x.time) &&
    Math.abs(x.time) < 1e14 &&
    Number.isSafeInteger(x.seq) &&
    x.seq >= 0 &&
    x.seq <= MAX_SEQ &&
    typeof x.device === "string" &&
    x.device.length > 0 &&
    x.device.length <= 128
  );
}

export interface EngineOptions {
  /** Thư mục người dùng chọn (engine dùng thư mục con SYNC_DIR_NAME). */
  folder: string;
  deviceId: string;
  deviceName: string;
  adapters: SyncAdapter[];
  fs?: SyncFs;
  now?: () => number;
  /**
   * Thời điểm/seq Lamport của lần sửa cục bộ gần nhất trong namespace (ghi lúc sửa, không phải lúc đồng bộ),
   * để "revision lớn hơn = bản sửa mới hơn" kể cả khi máy đồng bộ muộn.
   */
  localChange?: (ns: string) => { time: number; seq: number } | undefined;
}

/** Một lượt đồng bộ. Trả về trạng thái mới (caller tự lưu) và báo cáo. Không ném lỗi vì tệp hỏng; ném khi thư mục không truy cập được. */
export async function syncOnce(opts: EngineOptions, prev: SyncState): Promise<{ state: SyncState; report: SyncReport }> {
  const fs = opts.fs ?? nodeSyncFs;
  const now = opts.now ?? Date.now;
  const root = path.join(opts.folder, SYNC_DIR_NAME);
  let state: SyncState = prev.root === root ? structuredClone(prev) : emptyState(root);
  state.tombSeen ??= {};
  const report: SyncReport = { pushed: 0, pulled: 0, conflicts: [], skipped: [], tooLargeLocal: [], gcRemoved: 0, changedNamespaces: [], devices: [], retry: false, folderReplaced: false };

  const folderId = await ensureFormat(fs, root, now);
  if (folderId) {
    if (state.folderId && state.folderId !== folderId) {
      // Cùng đường dẫn nhưng là thư mục đồng bộ khác (liên kết lại ứng dụng đám mây…): bỏ cơ sở, xử lý như lần nối đầu.
      state = { ...emptyState(root), maxSeq: state.maxSeq };
      report.folderReplaced = true;
    }
    state.folderId = folderId;
  }

  for (const ad of opts.adapters) {
    const local = await ad.read();
    const known = new Set<string>(local.keys());
    for (const k of Object.keys(state.items)) if (k.startsWith(`${ad.ns}/`)) known.add(k.slice(ad.ns.length + 1));
    const { items: remote, unreadable } = await readRemote(fs, root, ad.ns, report, known);
    for (const it of remote.values()) state.maxSeq = Math.max(state.maxSeq, it.rev.seq);
    const keys = new Set<string>([...local.keys(), ...remote.keys()]);
    for (const k of Object.keys(state.items)) if (k.startsWith(`${ad.ns}/`)) keys.add(k.slice(ad.ns.length + 1));
    const applyLocal: ApplyChange[] = [];
    /** Cơ sở trước khi áp (để khôi phục nếu adapter hoãn mục). */
    const prevBase = new Map<string, BaseEntry | undefined>();
    const pull = (id: string, data: unknown | undefined, L: unknown) => {
      applyLocal.push({ id, data, expectHash: hashData(L) });
      report.pulled++;
    };
    const setBase = (key: string, e: BaseEntry) => {
      if (!prevBase.has(key)) prevBase.set(key, state.items[key]);
      state.items[key] = e;
    };

    const mint = (): Rev => ({ time: now(), device: opts.deviceId, seq: ++state.maxSeq });
    /** Revision cho bản sửa cục bộ: thời điểm và seq Lamport lúc SỬA (nếu biết), luôn lớn hơn cơ sở của mục. */
    const lc = opts.localChange?.(ad.ns);
    const mintLocal = (base: Rev | undefined): Rev => {
      if (!lc) return mint();
      const seq = Math.max(lc.seq, (base?.seq ?? 0) + 1);
      state.maxSeq = Math.max(state.maxSeq, seq);
      return { time: lc.time, device: opts.deviceId, seq };
    };
    const push = async (id: string, data: unknown | undefined, rev: Rev) => {
      const item: SyncItem = data === undefined ? { ns: ad.ns, id, rev, deleted: true } : { ns: ad.ns, id, rev, data };
      await fs.writeFile(itemPath(root, ad.ns, id), JSON.stringify(item));
      state.items[`${ad.ns}/${id}`] = { rev, hash: hashData(data) };
      if (data === undefined) state.tombSeen![`${ad.ns}/${id}`] ??= now();
      report.pushed++;
    };
    const saveConflict = async (item: SyncItem) => {
      const f = path.join(root, "conflicts", encodeId(ad.ns), `${encodeId(item.id)}.${encodeId(item.rev.device)}.${item.rev.time}.json`);
      await fs.writeFile(f, JSON.stringify(item));
    };

    for (const id of keys) {
      if (ad.skip?.(id)) continue;
      if (unreadable.has(id)) continue; // tệp đang tải dở/hỏng/quá lớn/không đọc được: không đoán, không ghi đè — đợi lượt sau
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
          if (L !== undefined) await push(id, L, mintLocal(undefined));
          continue;
        }
        // Lần đầu thấy mục này: bản trong thư mục thắng; bản cục bộ khác (và không phải mặc định) vào conflicts/.
        if (L !== undefined && lHash !== rHash && !ad.isDefault?.(id, L)) {
          await saveConflict({ ns: ad.ns, id, rev: { time: now(), device: opts.deviceId, seq: 0 }, data: L });
          report.conflicts.push({ ns: ad.ns, id, winner: "remote" });
        }
        if (lHash !== rHash && !(L === undefined && R.deleted)) pull(id, rData, L);
        setBase(key, { rev: R.rev, hash: rHash! });
        continue;
      }

      const localChanged = lHash !== B.hash;
      // Mục trong thư mục biến mất (thư mục bị dọn/tombstone đã thu gom): coi như không đổi phía xa.
      const remoteChanged = !!R && !sameRev(R.rev, B.rev);

      if (!localChanged && !remoteChanged) {
        // Tệp thật sự không có trong thư mục (đã loại các tệp không đọc được ở trên). Cơ sở là tombstone
        // (đã được thu gom) → chỉ quên mục; ngược lại → khôi phục tệp bị mất.
        if (!R && L !== undefined) await push(id, L, B.rev);
        else if (!R && L === undefined) {
          delete state.items[key];
          delete state.tombSeen![key];
        }
        continue;
      }
      if (localChanged && !remoteChanged) {
        await push(id, L, mintLocal(B.rev));
        continue;
      }
      if (!localChanged && remoteChanged) {
        if (lHash !== rHash) pull(id, rData, L);
        setBase(key, { rev: R!.rev, hash: rHash! });
        continue;
      }
      // Cả hai cùng đổi.
      if (lHash === rHash) {
        setBase(key, { rev: R!.rev, hash: rHash });
        continue;
      }
      const localRev = mintLocal(B.rev);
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
        pull(id, rData, L);
        setBase(key, { rev: R!.rev, hash: rHash! });
      }
    }

    // Thu gom tombstone quá hạn (chỉ khi cục bộ cũng không còn mục đó). Hạn tính từ lúc MÁY NÀY thấy tombstone
    // lần đầu — không dùng rev.time của máy đã xóa (đồng hồ máy đó có thể chậm hàng tháng).
    for (const [id, it] of remote) {
      const key = `${ad.ns}/${id}`;
      if (!it.deleted) {
        // (Bản đọc đầu lượt; nếu lượt này vừa đẩy tombstone thì cơ sở đã là tombstone — giữ mốc.)
        if (state.items[key]?.hash !== ABSENT) delete state.tombSeen![key];
        continue;
      }
      const seen = (state.tombSeen![key] ??= now());
      if (now() - seen > TOMBSTONE_TTL_MS && !local.has(id) && !applyLocal.some((c) => c.id === id && c.data !== undefined)) {
        await fs.rm(itemPath(root, ad.ns, id));
        // Giữ cơ sở là tombstone: máy này sẽ không "khôi phục" mục khi tệp không còn trong thư mục.
        state.items[key] = { rev: it.rev, hash: ABSENT };
        report.gcRemoved++;
      }
    }

    if (applyLocal.length) {
      const res = (await ad.apply(applyLocal)) || {};
      const deferred = new Set(res.deferred ?? []);
      for (const id of deferred) {
        const key = `${ad.ns}/${id}`;
        // Không áp: trả cơ sở về như trước để lượt sau thấy "cả hai cùng đổi" → xử lý xung đột, không mất bản nào.
        const pb = prevBase.get(key);
        if (pb) state.items[key] = pb;
        else delete state.items[key];
        report.pulled--;
        report.retry = true;
      }
      for (const id of res.rejected ?? []) {
        if (deferred.has(id)) continue;
        report.pulled--;
        report.skipped.push({ file: path.join("items", encodeId(ad.ns), `${encodeId(id)}.json`), reason: "invalidData" });
      }
      if (applyLocal.length > deferred.size + (res.rejected?.filter((x) => !deferred.has(x)).length ?? 0)) report.changedNamespaces.push(ad.ns);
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

/** Kiểm/tạo format.json. Trả về folderId (null nếu không xác định được — tệp cũ không có id hoặc đang tải dở). */
async function ensureFormat(fs: SyncFs, root: string, now: () => number): Promise<string | null> {
  const f = path.join(root, "format.json");
  let raw: string | null = null;
  try {
    raw = await fs.readFile(f);
  } catch (e) {
    // Chỉ "không tồn tại" mới được tạo mới. EACCES, tệp giữ chỗ chưa tải của ứng dụng đám mây… → báo lỗi, không ghi đè.
    if ((e as NodeJS.ErrnoException)?.code !== "ENOENT") throw e;
    raw = null;
  }
  if (raw === null) {
    const folderId = `${now().toString(36)}-${randomBytes(8).toString("hex")}`;
    await fs.mkdirp(root);
    await fs.writeFile(f, JSON.stringify({ format: "taki-sync", version: SYNC_FORMAT_VERSION, folderId }));
    return folderId;
  }
  let j: { format?: unknown; version?: unknown; folderId?: unknown };
  try {
    j = JSON.parse(raw);
  } catch {
    return null; // đang tải dở — các tệp mục vẫn được kiểm từng cái
  }
  if (!j || typeof j !== "object" || j.format !== "taki-sync") throw new SyncFormatError("formatForeign");
  if (typeof j.version === "number" && j.version > SYNC_FORMAT_VERSION) throw new SyncFormatError("formatNewer");
  return typeof j.folderId === "string" && /^[a-z0-9-]{8,80}$/.test(j.folderId) ? j.folderId : null;
}

async function readRemote(fs: SyncFs, root: string, ns: string, report: SyncReport, known: Iterable<string> = []) {
  const dir = path.join(root, "items", encodeId(ns));
  const items = new Map<string, SyncItem>();
  const unreadable = new Set<string>();
  // Tên tệp → id: giải mã trực tiếp, hoặc tra bảng id đã biết (cơ sở + cục bộ) cho tên băm "h-…".
  const byStem = new Map<string, string>();
  for (const id of known) byStem.set(encodeId(id), id);
  /** Tệp đúng tên của một mục nhưng không dùng được (dở, hỏng, quá lớn, stat lỗi) → chặn id đó cả lượt. */
  const block = (stem: string) => {
    const id = byStem.get(stem) ?? decodeId(stem);
    if (id !== null) unreadable.add(id);
  };
  for (const name of await fs.readdir(dir)) {
    if (name.startsWith(".")) continue; // tệp tạm của ta / tệp ẩn
    const rel = path.join("items", encodeId(ns), name);
    if (!/^[a-z0-9_~-]+\.json$/.test(name)) {
      report.skipped.push({ file: rel, reason: /\(|conflict|xung đột/i.test(name) ? "conflictCopy" : "foreign" });
      continue;
    }
    const p = path.join(dir, name);
    const stem = name.slice(0, -5);
    const size = await fs.size(p);
    if (size === null) {
      // Có trong danh sách thư mục nhưng stat lỗi (tệp giữ chỗ, đang thay thế…): không coi là "đã mất".
      report.skipped.push({ file: rel, reason: "unreadable" });
      block(stem);
      continue;
    }
    if (size > MAX_ITEM_BYTES) {
      report.skipped.push({ file: rel, reason: "tooLarge" });
      block(stem);
      continue;
    }
    let it: SyncItem;
    try {
      it = JSON.parse(await fs.readFile(p));
    } catch {
      report.skipped.push({ file: rel, reason: "invalidJson" });
      block(stem);
      continue;
    }
    if (!it || typeof it !== "object" || it.ns !== ns || typeof it.id !== "string" || !validRev(it.rev) || (!it.deleted && !("data" in it))) {
      report.skipped.push({ file: rel, reason: "invalidItem" });
      block(stem);
      continue;
    }
    if (encodeId(it.id) !== stem) {
      // "x-conflict-…": tên tệp không khớp id bên trong. Nếu tên tệp là của một mục đã biết thì cũng không ghi đè.
      report.skipped.push({ file: rel, reason: /conflict/i.test(name) ? "conflictCopy" : "invalidItem" });
      block(stem);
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
