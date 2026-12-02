import { randomUUID } from "node:crypto";
import { promises as fsp, rmSync, readFileSync } from "node:fs";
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
  const clean = (s: string) => s.replace(/[\u0000-\u001f]/g, "").trim();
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
  const f = line.split(",");
  const user = (f[0] || f[2] || "").trim() || "LibreOffice";
  const device = (f[1] ?? "").trim() || undefined;
  let since: number | undefined;
  const m = /^(\d{1,2})\.(\d{1,2})\.(\d{4})\s+(\d{1,2}):(\d{2})/.exec((f[3] ?? "").trim());
  if (m) since = new Date(+m[3], +m[2] - 1, +m[1], +m[4], +m[5]).getTime();
  return { kind: "libreoffice", user: user.slice(0, 100), device: device?.slice(0, 100), since };
}

export function parseTakiLock(text: string): TakiLockFile | null {
  try {
    const j = JSON.parse(text) as Partial<TakiLockFile>;
    if (j.app !== "TAKI Office" || typeof j.deviceId !== "string" || typeof j.heartbeat !== "number" || typeof j.user !== "string") return null;
    return {
      app: "TAKI Office",
      v: 1,
      user: j.user.slice(0, 100),
      device: typeof j.device === "string" ? j.device.slice(0, 100) : "",
      deviceId: j.deviceId.slice(0, 100),
      since: typeof j.since === "number" ? j.since : j.heartbeat,
      heartbeat: j.heartbeat,
      lastSave: typeof j.lastSave === "number" ? j.lastSave : undefined,
    };
  } catch {
    return null;
  }
}

async function readSmall(p: string): Promise<Uint8Array | null> {
  try {
    const st = await fsp.stat(p);
    if (!st.isFile() || st.size > MAX_LOCK_BYTES) return null;
    return new Uint8Array(await fsp.readFile(p));
  } catch {
    return null;
  }
}

/** Mã máy ổn định theo thư mục dữ liệu người dùng (phân biệt khóa của mình sau khi ứng dụng bị tắt đột ngột). */
export function loadDeviceId(userData: string): string {
  const f = path.join(userData, "collab-device-id");
  try {
    const id = readFileSync(f, "utf8").trim();
    if (/^[0-9a-f-]{36}$/.test(id)) return id;
  } catch {
    /* tạo mới */
  }
  const id = randomUUID();
  void fsp.mkdir(userData, { recursive: true }).then(() => fsp.writeFile(f, id)).catch(() => undefined);
  return id;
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

  /** Khóa TAKI hợp lệ của người/máy khác (chưa quá hạn), hoặc null. */
  async foreignTaki(file: string): Promise<TakiLockFile | null> {
    const b = await readSmall(lockPathFor(file));
    if (!b) return null;
    const l = parseTakiLock(Buffer.from(b).toString("utf8"));
    if (!l || l.deviceId === this.opts.deviceId) return null;
    if (this.now() - l.heartbeat > this.cfg.staleLockMinutes * 60_000) return null;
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

  private async write(file: string): Promise<boolean> {
    const since = this.held.get(file) ?? this.now();
    const body: TakiLockFile = {
      app: "TAKI Office",
      v: 1,
      user: ((await this.opts.userName()) || osUserName()).slice(0, 100),
      device: (this.opts.device ?? os.hostname()).slice(0, 100),
      deviceId: this.opts.deviceId,
      since,
      heartbeat: this.now(),
      lastSave: this.lastSave.get(file),
    };
    try {
      await atomicWrite(lockPathFor(file), new TextEncoder().encode(JSON.stringify(body)));
      this.held.set(file, since);
      return true;
    } catch {
      return false;
    }
  }

  /**
   * Giữ khóa sửa. Không ghi đè khóa còn hiệu lực của người khác (người dùng chọn "Vẫn sửa" → cả hai cùng sửa,
   * khóa của họ được giữ nguyên). Trả false nếu không ghi (tắt, có khóa người khác, thư mục chỉ đọc…).
   */
  async acquire(file: string): Promise<boolean> {
    if (!this.cfg.enabled) return false;
    if (await this.foreignTaki(file)) return false;
    return this.write(file);
  }

  /** Ghi thời điểm lưu vào khóa của mình (để người khác biết ai đã lưu). */
  async markSaved(file: string): Promise<void> {
    this.lastSave.set(file, this.now());
    if (this.held.has(file)) await this.write(file);
    else await this.acquire(file);
  }

  /** Cập nhật heartbeat cho mọi khóa đang giữ; khóa bị người khác chiếm (ví dụ sau khi quá hạn) thì thôi giữ. */
  async heartbeat(): Promise<void> {
    if (!this.cfg.enabled) return;
    for (const f of [...this.held.keys()]) {
      if (await this.foreignTaki(f)) {
        this.held.delete(f);
        continue;
      }
      await this.write(f);
    }
  }

  /** Bỏ khóa — chỉ xóa tệp nếu đúng là khóa của máy này. */
  async release(file: string): Promise<void> {
    this.held.delete(file);
    this.lastSave.delete(file);
    const p = lockPathFor(file);
    const b = await readSmall(p);
    if (!b) return;
    const l = parseTakiLock(Buffer.from(b).toString("utf8"));
    if (l?.deviceId === this.opts.deviceId) await fsp.rm(p, { force: true }).catch(() => undefined);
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
export function collabConfigFrom(p: { collab?: { enabled?: boolean; staleLockMinutes?: number; enforceLocks?: boolean } }): CollabConfig {
  return {
    enabled: p.collab?.enabled !== false,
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
