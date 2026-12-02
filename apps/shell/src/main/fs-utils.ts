import { createHash, randomBytes } from "node:crypto";
import { promises as fsp } from "node:fs";
import path from "node:path";
import { fromSystemError, type FileFingerprint } from "@taki/core";

export async function fingerprintOf(p: string, withHash = false): Promise<FileFingerprint> {
  const st = await fsp.stat(p);
  const fp: FileFingerprint = { identity: `${st.dev}:${st.ino}`, size: st.size, mtimeMs: Math.floor(st.mtimeMs) };
  if (withHash) fp.hash = sha256(await fsp.readFile(p));
  return fp;
}

export function sha256(b: Uint8Array): string {
  return createHash("sha256").update(b).digest("hex");
}

export function sameFingerprint(a: FileFingerprint | null, b: FileFingerprint | null): boolean {
  if (!a || !b) return a === b;
  if (a.hash && b.hash) return a.hash === b.hash;
  return a.size === b.size && a.mtimeMs === b.mtimeMs;
}

const locks = new Map<string, Promise<unknown>>();

/** Khóa tuần tự theo tệp đích (trong tiến trình). */
export async function withFileLock<T>(target: string, fn: () => Promise<T>): Promise<T> {
  const key = process.platform === "win32" || process.platform === "darwin" ? target.toLowerCase() : target;
  const prev = locks.get(key) ?? Promise.resolve();
  let release!: () => void;
  const next = new Promise<void>((r) => (release = r));
  const chained = prev.then(() => next);
  locks.set(key, chained);
  await prev.catch(() => undefined);
  try {
    return await fn();
  } finally {
    release();
    if (locks.get(key) === chained) locks.delete(key);
  }
}

/**
 * Ghi nguyên tử: tệp tạm cùng thư mục → fsync → kiểm kích thước → rename đè.
 * Lỗi giữa chừng không phá tệp đích cũ; tệp tạm được dọn.
 */
export async function atomicWrite(target: string, data: Uint8Array): Promise<void> {
  const dir = path.dirname(target);
  const tmp = path.join(dir, `.${path.basename(target)}.taki-${randomBytes(4).toString("hex")}.tmp`);
  let handle: fsp.FileHandle | null = null;
  try {
    handle = await fsp.open(tmp, "wx");
    await handle.writeFile(data);
    await handle.sync();
    await handle.close();
    handle = null;
    const st = await fsp.stat(tmp);
    if (st.size !== data.byteLength) throw Object.assign(new Error("size mismatch"), { code: "EIO" });
    // Giữ quyền tệp gốc nếu có.
    try {
      const orig = await fsp.stat(target);
      await fsp.chmod(tmp, orig.mode & 0o7777);
    } catch {
      /* tệp mới */
    }
    await renameWithRetry(tmp, target);
  } catch (e) {
    if (handle) await handle.close().catch(() => undefined);
    await fsp.rm(tmp, { force: true }).catch(() => undefined);
    throw fromSystemError(e);
  }
}

async function renameWithRetry(from: string, to: string): Promise<void> {
  // Windows: antivirus/indexer có thể giữ tệp trong thời gian ngắn.
  let lastErr: unknown;
  for (let i = 0; i < (process.platform === "win32" ? 5 : 1); i++) {
    try {
      await fsp.rename(from, to);
      return;
    } catch (e) {
      lastErr = e;
      const code = (e as NodeJS.ErrnoException).code;
      if (code !== "EPERM" && code !== "EBUSY" && code !== "EACCES") break;
      await new Promise((r) => setTimeout(r, 100 * (i + 1)));
    }
  }
  const code = (lastErr as NodeJS.ErrnoException).code;
  if (process.platform === "win32" && (code === "EPERM" || code === "EBUSY")) {
    throw Object.assign(new Error("locked"), { code: "EBUSY" });
  }
  throw lastErr;
}

/** Kho JSON có ghi nguyên tử và migration theo schemaVersion. */
export class JsonStore<T> {
  constructor(private file: string, private defaults: () => T, private migrate?: (raw: unknown) => T) {}
  async read(): Promise<T> {
    try {
      const raw = JSON.parse(await fsp.readFile(this.file, "utf8"));
      return this.migrate ? this.migrate(raw) : (raw as T);
    } catch {
      return this.defaults();
    }
  }
  async write(v: T): Promise<void> {
    await fsp.mkdir(path.dirname(this.file), { recursive: true });
    await withFileLock(this.file, () => atomicWrite(this.file, new TextEncoder().encode(JSON.stringify(v, null, 2))));
  }
}
