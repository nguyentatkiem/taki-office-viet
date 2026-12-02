import { createHash, randomUUID } from "node:crypto";
import { promises as fsp, mkdirSync, rmSync, readFileSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { atomicWrite } from "./fs-utils";

/**
 * COLLAB-01 · Cộng tác trên thư mục dùng chung (docs/P2_DAC_TA.md §4).
 * Khóa mềm: tệp `.~taki-lock.<tên>.json` cạnh tài liệu + nhận diện khóa của Microsoft Office / LibreOffice.
 * Không bao giờ chặn việc mở tệp vì ghi/đọc khóa thất bại.
 */

export interface TakiLockFile {
  app: "TAKI Office";
  v: 1;
  user: string;
  device: string;
  deviceId: string;
  since: number;
  heartbeat: number;
  lastSave?: number;
}

/** Khóa của người/máy khác đang giữ tài liệu. */
export interface ForeignLock {
  kind: "taki" | "office" | "libreoffice";
  user: string;
  device?: string;
  since?: number;
  lastSave?: number;
}

export interface CollabConfig {
  enabled: boolean;
  staleLockMinutes: number;
  enforceLocks: boolean;
}

export const HEARTBEAT_MS = 60_000;
const MAX_LOCK_BYTES = 64 * 1024;

/**
 * Làm sạch chuỗi lấy từ tệp khóa/cài đặt trước khi hiện cho người dùng: bỏ ký tự điều khiển,
 * ký tự định hướng (RLO/LRI… dùng để giả tên), gộp khoảng trắng, cắt độ dài.
 */
export function cleanLabel(v: unknown, max = 100): string {
  if (typeof v !== "string") return "";
  return v
    .replace(/[\u0000-\u001f\u007f-\u009f\u061c\u200b-\u200f\u202a-\u202e\u2060-\u2069\ufeff]/g, " ")
    .replace(/\s+/g, " ")
    .trim()
    .slice(0, max)
    .trim();
}

export const lockPathFor = (file: string) => path.join(path.dirname(file), `.~taki-lock.${path.basename(file)}.json`);
export const libreLockPathFor = (file: string) => path.join(path.dirname(file), `.~lock.${path.basename(file)}#`);

/** Tệp khóa/tệp chủ sở hữu của TAKI, Office, LibreOffice — không bao giờ hiện như tài liệu. */
export function isLockArtifact(p: string): boolean {
  const b = path.basename(p);
  return b.startsWith("~$") || b.startsWith(".~lock.") || b.startsWith(".~taki-lock.");
}

/**
 * Các tên tệp chủ sở hữu Office có thể có. Excel/PowerPoint: "~$" + tên đầy đủ.
 * Word rút gọn: tên gốc ≤ 6 ký tự → "~$" + tên; 7 ký tự → bỏ 1 ký tự đầu; ≥ 8 → bỏ 2 ký tự đầu.
 */
export function officeOwnerCandidates(file: string): string[] {
  const dir = path.dirname(file);
  const name = path.basename(file);
  const out = [path.join(dir, "~$" + name)];
  if (/\.(docx?|docm|dotx?|dotm|rtf)$/i.test(name)) {
    const stem = name.replace(/\.[^.]+$/, "");
    if (stem.length === 7) out.push(path.join(dir, "~$" + name.slice(1)));
    else if (stem.length >= 8) out.push(path.join(dir, "~$" + name.slice(2)));
  }
  return [...new Set(out)];
}

/**
 * Đọc tên người dùng trong tệp chủ sở hữu Office (~$…): byte 0 = độ dài tên ANSI, tiếp theo là tên ANSI;
 * tại offset 54 là độ dài (byte) rồi tên UTF-16LE từ offset 56. Ưu tiên UTF-16 (giữ dấu tiếng Việt).
 */
export function parseOfficeOwner(b: Uint8Array): string | null {
  if (b.length < 2) return null;
  const clean = (s: string) => cleanLabel(s);
  if (b.length >= 58) {
    const m = b[54];
    if (m > 0 && m <= 52 && b[55] === 0 && b.length >= 56 + 2 * m) {
      const u = clean(Buffer.from(b.subarray(56, 56 + 2 * m)).toString("utf16le"));
      if (u && !/[�]/.test(u)) return u.slice(0, 100);
    }
  }
  const n = b[0];
  if (n > 0 && n <= 53 && b.length >= 1 + n) {
    const a = clean(Buffer.from(b.subarray(1, 1 + n)).toString("latin1"));
    if (a) return a.slice(0, 100);
  }
  return null;
}

/** Tệp khóa LibreOffice: "Tên,máy,người dùng,dd.mm.yyyy hh:mm,url;". */
export function parseLibreLock(text: string): ForeignLock | null {
  const line = text.replace(/^﻿/, "").split(/\r?\n/)[0] ?? "";
  if (!line.trim()) return null;
  const f = splitLibreFields(line);
  const user = cleanLabel(f[0]) || cleanLabel(f[2]) || "LibreOffice";
  const device = cleanLabel(f[1]) || undefined;
  let since: number | undefined;
  const m = /^(\d{1,2})\.(\d{1,2})\.(\d{4})\s+(\d{1,2}):(\d{2})/.exec((f[3] ?? "").trim());
  if (m) since = new Date(+m[3], +m[2] - 1, +m[1], +m[4], +m[5]).getTime();
  return { kind: "libreoffice", user, device, since };
}

/** LibreOffice thoát `,` `;` `\\` bằng dấu `\\` — tách theo dấu phẩy không bị thoát rồi bỏ thoát. */
export function splitLibreFields(line: string): string[] {
  const out: string[] = [];
  let cur = "";
  for (let i = 0; i < line.length; i++) {
    const c = line[i];
    if (c === "\\" && i + 1 < line.length) {
      cur += line[++i];
    } else if (c === ",") {
      out.push(cur);
      cur = "";
    } else if (c === ";") {
      break;
    } else cur += c;
  }
  out.push(cur);
  return out;
}

export function parseTakiLock(text: string): TakiLockFile | null {
  try {
    const j = JSON.parse(text) as Partial<TakiLockFile>;
    if (j.app !== "TAKI Office" || typeof j.deviceId !== "string" || typeof j.heartbeat !== "number" || typeof j.user !== "string") return null;
    return {
      app: "TAKI Office",
      v: 1,
      user: cleanLabel(j.user) || "Người dùng khác",
      device: cleanLabel(j.device),
      deviceId: j.deviceId.slice(0, 200),
      since: Number.isFinite(j.since) ? (j.since as number) : j.heartbeat,
      heartbeat: Number.isFinite(j.heartbeat) ? j.heartbeat : 0,
      lastSave: Number.isFinite(j.lastSave) ? j.lastSave : undefined,
    };
  } catch {
    return null;
  }
}

async function readSmall(p: string): Promise<Uint8Array | null> {
  return (await readSmallStat(p))?.bytes ?? null;
}

async function readSmallStat(p: string): Promise<{ bytes: Uint8Array; mtimeMs: number } | null> {
  try {
    const st = await fsp.stat(p);
    if (!st.isFile() || st.size > MAX_LOCK_BYTES) return null;
    return { bytes: new Uint8Array(await fsp.readFile(p)), mtimeMs: st.mtimeMs };
  } catch {
    return null;
  }
}

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

/**
 * Mã máy ổn định (phân biệt khóa của mình sau khi ứng dụng bị tắt đột ngột).
 * Gắn thêm băm tên máy: trên Windows `userData` nằm trong hồ sơ roaming — cùng người dùng trên hai máy
 * không được dùng chung một mã (nếu không, máy này coi khóa của máy kia là của mình và xóa nó).
 * Không ghi được tệp → mã suy ra từ tên máy + thư mục dữ liệu (vẫn ổn định giữa các lần chạy).
 */
export function loadDeviceId(userData: string, hostname: string = os.hostname()): string {
  const host = createHash("sha256").update(hostname.toLowerCase()).digest("hex").slice(0, 12);
  const f = path.join(userData, "collab-device-id");
  try {
    const id = readFileSync(f, "utf8").trim();
    if (/^[0-9a-f-]{36}$/.test(id)) return `${id}.${host}`;
  } catch {
    /* tạo mới */
  }
  const id = randomUUID();
  try {
    mkdirSync(userData, { recursive: true });
    writeFileSync(f, id);
    return `${id}.${host}`;
  } catch {
    const derived = createHash("sha256").update(`${hostname}\0${path.resolve(userData)}`).digest("hex");
    return `${derived.slice(0, 36)}.${host}`;
  }
}

export function osUserName(): string {
  try {
    return os.userInfo().username || "Người dùng";
  } catch {
    return process.env.USERNAME || process.env.USER || "Người dùng";
  }
}

export class LockManager {
  /** Tệp mình đang giữ khóa (đường dẫn tài liệu → thời điểm bắt đầu). */
  private held = new Map<string, number>();
  private lastSave = new Map<string, number>();
  /** Chuỗi thao tác theo từng tệp: acquire/heartbeat/markSaved/release không bao giờ chen nhau. */
  private chains = new Map<string, Promise<unknown>>();
  /** Lần quan sát heartbeat gần nhất của khóa người khác (đường dẫn khóa → giá trị, thời điểm thấy đổi theo đồng hồ máy này). */
  private seen = new Map<string, { hb: number; changedAt: number }>();

  constructor(
    private opts: {
      deviceId: string;
      device?: string;
      userName: () => string | Promise<string>;
      config: () => CollabConfig;
      now?: () => number;
    },
  ) {}

  private now() {
    return this.opts.now?.() ?? Date.now();
  }
  private get cfg() {
    return this.opts.config();
  }

  heldPaths(): string[] {
    return [...this.held.keys()];
  }

  private serial<T>(file: string, fn: () => Promise<T>): Promise<T> {
    const key = path.resolve(file);
    const prev = this.chains.get(key) ?? Promise.resolve();
    const next = prev.catch(() => undefined).then(fn);
    const tail = next.catch(() => undefined);
    this.chains.set(key, tail);
    void tail.then(() => {
      if (this.chains.get(key) === tail) this.chains.delete(key);
    });
    return next;
  }

  /**
   * Khóa còn hiệu lực? Không tin riêng đồng hồ của máy ghi khóa:
   * - bằng chứng mới nhất = max(mtime tệp khóa — do máy chủ tệp/ổ đĩa đặt, heartbeat trong tệp);
   * - heartbeat ở tương lai quá một cửa sổ quá hạn → bỏ (đồng hồ lệch hoặc khóa giả chặn vĩnh viễn), chỉ dùng mtime;
   * - heartbeat thay đổi so với lần quan sát trước (trong cửa sổ) → chắc chắn còn sống, bất kể đồng hồ.
   */
  private isLive(lockPath: string, l: TakiLockFile, mtimeMs: number): boolean {
    const now = this.now();
    const win = this.cfg.staleLockMinutes * 60_000;
    const prev = this.seen.get(lockPath);
    if (!prev) this.seen.set(lockPath, { hb: l.heartbeat, changedAt: Number.NEGATIVE_INFINITY });
    else if (prev.hb !== l.heartbeat) this.seen.set(lockPath, { hb: l.heartbeat, changedAt: now });
    const obs = this.seen.get(lockPath)!;
    if (now - obs.changedAt <= win) return true;
    const hb = l.heartbeat > now + win ? Number.NEGATIVE_INFINITY : l.heartbeat;
    return now - Math.max(mtimeMs, hb) <= win;
  }

  /** Khóa TAKI hợp lệ của người/máy khác (chưa quá hạn), hoặc null. */
  async foreignTaki(file: string): Promise<TakiLockFile | null> {
    const lp = lockPathFor(file);
    const r = await readSmallStat(lp);
    if (!r) return null;
    const l = parseTakiLock(Buffer.from(r.bytes).toString("utf8"));
    if (!l || l.deviceId === this.opts.deviceId) return null;
    if (!this.isLive(lp, l, r.mtimeMs)) return null;
    return l;
  }

  /** Kiểm tra mọi loại khóa của người khác trên tệp. Tắt theo chính sách → luôn null. */
  async foreign(file: string): Promise<ForeignLock | null> {
    if (!this.cfg.enabled) return null;
    const t = await this.foreignTaki(file);
    if (t) return { kind: "taki", user: t.user, device: t.device || undefined, since: t.since, lastSave: t.lastSave };
    for (const c of officeOwnerCandidates(file)) {
      const b = await readSmall(c);
      if (b) return { kind: "office", user: parseOfficeOwner(b) ?? "Microsoft Office" };
    }
    const lb = await readSmall(libreLockPathFor(file));
    if (lb) {
      const l = parseLibreLock(Buffer.from(lb).toString("utf8"));
      if (l) return l;
    }
    return null;
  }

  private async body(file: string, since: number): Promise<Uint8Array> {
    const body: TakiLockFile = {
      app: "TAKI Office",
      v: 1,
      user: cleanLabel(await this.opts.userName()) || cleanLabel(osUserName()) || "Người dùng",
      device: cleanLabel(this.opts.device ?? os.hostname()),
      deviceId: this.opts.deviceId,
      since,
      heartbeat: this.now(),
      lastSave: this.lastSave.get(file),
    };
    return new TextEncoder().encode(JSON.stringify(body));
  }

  /** Đọc lại khóa sau khi ghi: nếu máy khác vừa ghi đè (chiếm cùng lúc), mình không giữ. */
  private async verifyOwn(file: string): Promise<boolean> {
    const b = await readSmall(lockPathFor(file));
    const l = b ? parseTakiLock(Buffer.from(b).toString("utf8")) : null;
    return l?.deviceId === this.opts.deviceId;
  }

  /** Ghi (đè) khóa của mình. Gọi trong `serial`. */
  private async write(file: string): Promise<boolean> {
    const since = this.held.get(file) ?? this.now();
    try {
      await atomicWrite(lockPathFor(file), await this.body(file, since));
    } catch {
      return false;
    }
    if (!(await this.verifyOwn(file))) {
      this.held.delete(file);
      return false;
    }
    this.held.set(file, since);
    return true;
  }

  /**
   * Khóa đang tồn tại nhưng chưa đọc được (máy khác đang ghi dở): đợi một chút rồi đọc lại.
   * Vẫn hỏng sau vài lần → coi như khóa hỏng, được phép ghi đè.
   */
  private async settledForeign(file: string): Promise<TakiLockFile | null> {
    for (let i = 0; i < 4; i++) {
      const b = await readSmall(lockPathFor(file));
      if (!b) return null;
      if (parseTakiLock(Buffer.from(b).toString("utf8"))) return this.foreignTaki(file);
      await sleep(50);
    }
    return null;
  }

  /**
   * Giữ khóa sửa. Không ghi đè khóa còn hiệu lực của người khác (người dùng chọn "Vẫn sửa" → cả hai cùng sửa,
   * khóa của họ được giữ nguyên). Trả false nếu không ghi (tắt, có khóa người khác, thư mục chỉ đọc…).
   * Chưa có tệp khóa → tạo độc quyền (`wx`): hai máy cùng mở một lúc thì chỉ một máy giữ khóa.
   */
  acquire(file: string): Promise<boolean> {
    return this.serial(file, () => this.acquireNow(file));
  }

  private async acquireNow(file: string): Promise<boolean> {
    if (!this.cfg.enabled) return false;
    if (await this.foreignTaki(file)) return false;
    const lp = lockPathFor(file);
    if (!this.held.has(file)) {
      let created = false;
      try {
        await fsp.writeFile(lp, await this.body(file, this.now()), { flag: "wx" });
        created = true;
      } catch (e) {
        const code = (e as NodeJS.ErrnoException).code;
        if (code !== "EEXIST") return false;
      }
      if (created) {
        if (!(await this.verifyOwn(file))) return false;
        this.held.set(file, this.now());
        return true;
      }
      // Đã có tệp khóa (của mình sau khi tắt đột ngột, quá hạn, hoặc máy khác vừa tạo xong).
      if (await this.settledForeign(file)) return false;
    }
    return this.write(file);
  }

  /** Ghi thời điểm lưu vào khóa của mình (để người khác biết ai đã lưu). */
  markSaved(file: string): Promise<void> {
    return this.serial(file, async () => {
      this.lastSave.set(file, this.now());
      if (this.held.has(file)) await this.write(file);
      else await this.acquireNow(file);
    });
  }

  /** Cập nhật heartbeat cho mọi khóa đang giữ; khóa bị người khác chiếm (ví dụ sau khi quá hạn) thì thôi giữ. */
  async heartbeat(): Promise<void> {
    if (!this.cfg.enabled) return;
    for (const f of [...this.held.keys()]) {
      await this.serial(f, async () => {
        // Đã bỏ khóa (đóng tài liệu) trong lúc chờ → không ghi lại.
        if (!this.held.has(f)) return;
        if (await this.foreignTaki(f)) {
          this.held.delete(f);
          return;
        }
        await this.write(f);
      });
    }
  }

  /** Bỏ khóa — chỉ xóa tệp nếu đúng là khóa của máy này. */
  release(file: string): Promise<void> {
    // Bỏ khỏi danh sách giữ ngay (heartbeat/markSaved đang chờ sẽ thấy và không ghi lại).
    this.held.delete(file);
    return this.serial(file, async () => {
      this.held.delete(file);
      this.lastSave.delete(file);
      this.seen.delete(lockPathFor(file));
      const p = lockPathFor(file);
      const b = await readSmall(p);
      if (!b) return;
      const l = parseTakiLock(Buffer.from(b).toString("utf8"));
      if (l?.deviceId === this.opts.deviceId) await fsp.rm(p, { force: true }).catch(() => undefined);
    });
  }

  /** Đồng bộ (dùng khi thoát ứng dụng). */
  releaseAllSync(): void {
    for (const f of this.held.keys()) {
      const p = lockPathFor(f);
      try {
        const l = parseTakiLock(readFileSync(p, "utf8"));
        if (l?.deviceId === this.opts.deviceId) rmSync(p, { force: true });
      } catch {
        /* bỏ qua */
      }
    }
    this.held.clear();
  }
}

/** Cấu hình hiệu lực từ chính sách tổ chức (mặc định: bật, quá hạn sau 5 phút, cho phép "Vẫn sửa"). */
export function collabConfigFrom(p: { collab?: { enabled?: boolean; staleLockMinutes?: number; enforceLocks?: boolean }; features?: { disabled?: string[] } }): CollabConfig {
  return {
    // `features.disabled: ["COLLAB-01"]` tắt hẳn như `collab.enabled: false` (không đọc/ghi khóa).
    enabled: p.collab?.enabled !== false && !p.features?.disabled?.includes("COLLAB-01"),
    staleLockMinutes: p.collab?.staleLockMinutes ?? 5,
    enforceLocks: p.collab?.enforceLocks === true,
  };
}

/**
 * Quyết định cách mở cuối cùng ở Main (renderer không đáng tin): khi chính sách bắt buộc tôn trọng khóa
 * mà tệp đang có khóa của người khác, "edit" bị hạ xuống "readOnly".
 */
export function effectiveOpenMode(requested: "edit" | "readOnly" | "copy" | undefined, lock: ForeignLock | null, cfg: CollabConfig): "edit" | "readOnly" | "copy" {
  const m = requested ?? "edit";
  if (m === "edit" && lock && cfg.enabled && cfg.enforceLocks) return "readOnly";
  return m;
}
