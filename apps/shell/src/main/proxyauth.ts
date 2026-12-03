import { promises as fsp } from "node:fs";
import path from "node:path";

/**
 * Thông tin đăng nhập proxy (HTTP 407 Basic, SOCKS5 tên/mật khẩu) — chỉ ở tiến trình Main.
 *
 * - Không bao giờ đi qua renderer, không ghi vào cài đặt/nhật ký.
 * - "Ghi nhớ" chỉ khi kho bảo mật hệ điều hành dùng được (safeStorage, không phải `basic_text` trên Linux);
 *   nếu không, chỉ giữ trong bộ nhớ đến khi thoát ứng dụng.
 * - Đăng nhập thất bại → xóa mục đã lưu (cả bộ nhớ lẫn tệp).
 */

export interface ProxyCredentials {
  user: string;
  pass: string;
}

/** Khóa: "<kiểu>:<máy>:<cổng>" — kiểu = http | socks5. */
export type ProxyKey = string;

export interface ProxyPromptInfo {
  key: ProxyKey;
  kind: "http" | "socks5";
  host: string;
  port: number;
  realm?: string;
  /** Lần trước bị từ chối (để hộp thoại báo "sai tên hoặc mật khẩu"). */
  retry: boolean;
  /** Kho bảo mật dùng được → hiện ô "Ghi nhớ". */
  canRemember: boolean;
  /** Yêu cầu bị hủy → đóng hộp thoại (trả null). */
  signal?: AbortSignal;
}

/** Giới hạn RFC 1929 (và hộp thoại): tên và mật khẩu tối đa 255 BYTE UTF-8. */
export const PROXY_CRED_MAX_BYTES = 255;
export const credsTooLong = (c: ProxyCredentials) => Buffer.byteLength(c.user, "utf8") > PROXY_CRED_MAX_BYTES || Buffer.byteLength(c.pass, "utf8") > PROXY_CRED_MAX_BYTES;

export type ProxyPromptFn = (info: ProxyPromptInfo) => Promise<(ProxyCredentials & { remember: boolean }) | null>;

/** Lớp tối thiểu của Electron `safeStorage` (kiểm thử có thể thay). */
export interface SafeStorageLike {
  isEncryptionAvailable(): boolean;
  encryptString(s: string): Buffer;
  decryptString(b: Buffer): string;
  getSelectedStorageBackend?: () => string;
}

export class ProxyCredStore {
  private mem = new Map<ProxyKey, ProxyCredentials>();
  private loaded = false;
  private disk = new Map<ProxyKey, string>();
  /** Ghi tệp tuần tự (nhiều set() cùng lúc không tranh tệp tạm). */
  private writing: Promise<void> = Promise.resolve();
  private seq = 0;
  constructor(
    private file: string | null,
    private safe: SafeStorageLike | null,
  ) {}

  canPersist(): boolean {
    if (!this.file || !this.safe) return false;
    try {
      if (!this.safe.isEncryptionAvailable()) return false;
      const be = this.safe.getSelectedStorageBackend?.();
      return be !== "basic_text";
    } catch {
      return false;
    }
  }

  private async load() {
    if (this.loaded) return;
    this.loaded = true;
    if (!this.file || !this.canPersist()) return;
    try {
      const raw = JSON.parse(await fsp.readFile(this.file, "utf8")) as Record<string, string>;
      for (const [k, v] of Object.entries(raw)) if (typeof v === "string" && k.length < 600) this.disk.set(k, v);
    } catch {
      /* chưa có hoặc hỏng */
    }
  }

  private flush(): Promise<void> {
    const run = async () => {
      if (!this.file || !this.canPersist()) return;
      await fsp.mkdir(path.dirname(this.file), { recursive: true });
      const tmp = `${this.file}.${process.pid}.${++this.seq}.tmp`;
      try {
        await fsp.writeFile(tmp, JSON.stringify(Object.fromEntries(this.disk)), { mode: 0o600 });
        await fsp.rename(tmp, this.file);
      } catch (e) {
        await fsp.rm(tmp, { force: true }).catch(() => undefined);
        throw e;
      }
    };
    const next = this.writing.then(run, run);
    this.writing = next.catch(() => undefined);
    return next;
  }

  async get(key: ProxyKey): Promise<ProxyCredentials | null> {
    const m = this.mem.get(key);
    if (m) return m;
    await this.load();
    const enc = this.disk.get(key);
    if (!enc || !this.safe) return null;
    try {
      const v = JSON.parse(this.safe.decryptString(Buffer.from(enc, "base64"))) as ProxyCredentials;
      if (typeof v.user === "string" && typeof v.pass === "string") {
        this.mem.set(key, v);
        return v;
      }
    } catch {
      /* không giải mã được (đổi máy/người dùng) → coi như chưa có */
    }
    return null;
  }

  async set(key: ProxyKey, c: ProxyCredentials, remember: boolean): Promise<void> {
    this.mem.set(key, { user: c.user, pass: c.pass });
    if (!remember || !this.canPersist() || !this.safe) return;
    await this.load();
    this.disk.set(key, this.safe.encryptString(JSON.stringify({ user: c.user, pass: c.pass })).toString("base64"));
    await this.flush().catch(() => undefined);
  }

  /**
   * Xóa mục. Có `expected` → chỉ xóa nếu mục hiện tại đúng là thông tin đã bị từ chối (so sánh rồi xóa): yêu cầu cũ bị từ
   * chối không được xóa thông tin MỚI mà người dùng vừa nhập ở yêu cầu khác.
   */
  async clear(key: ProxyKey, expected?: ProxyCredentials): Promise<void> {
    if (expected) {
      const cur = await this.get(key);
      if (!cur || cur.user !== expected.user || cur.pass !== expected.pass) return;
    }
    this.mem.delete(key);
    await this.load();
    if (this.disk.delete(key)) await this.flush().catch(() => undefined);
  }
}

/**
 * Gộp các lời hỏi trùng khóa đang chờ (nhiều yêu cầu cùng gặp 407 → chỉ một hộp thoại) và cho một hộp thoại tại một thời điểm.
 * - Mỗi người chờ có thể hủy riêng (signal) mà không phải chờ hàng đợi; hộp thoại chỉ đóng khi MỌI người chờ đã hủy.
 * - Hộp thoại quá `timeoutMs` → đóng, trả null; hàng đợi không bao giờ kẹt vì một lời hỏi treo.
 */
export function dedupePrompt(prompt: ProxyPromptFn, timeoutMs = 5 * 60_000): ProxyPromptFn {
  type R = (ProxyCredentials & { remember: boolean }) | null;
  const pending = new Map<ProxyKey, { result: Promise<R>; waiters: number; ctrl: AbortController }>();
  let chain: Promise<unknown> = Promise.resolve();
  const join = (entry: { result: Promise<R>; waiters: number; ctrl: AbortController }, signal?: AbortSignal): Promise<R> => {
    entry.waiters++;
    if (!signal) return entry.result;
    return new Promise<R>((resolve, reject) => {
      const onAbort = () => {
        if (--entry.waiters <= 0) entry.ctrl.abort();
        resolve(null);
      };
      if (signal.aborted) return onAbort();
      signal.addEventListener("abort", onAbort, { once: true });
      entry.result.then(
        (v) => {
          signal.removeEventListener("abort", onAbort);
          resolve(v);
        },
        (e) => {
          signal.removeEventListener("abort", onAbort);
          reject(e);
        },
      );
    });
  };
  return (info) => {
    const existing = pending.get(info.key);
    if (existing) return join(existing, info.signal);
    const ctrl = new AbortController();
    const entry = { result: null as unknown as Promise<R>, waiters: 0, ctrl };
    entry.result = chain
      .then(async (): Promise<R> => {
        if (ctrl.signal.aborted) return null;
        const timer = setTimeout(() => ctrl.abort(), timeoutMs);
        try {
          return await Promise.race([
            prompt({ ...info, signal: ctrl.signal }),
            new Promise<R>((r) => ctrl.signal.addEventListener("abort", () => r(null), { once: true })),
          ]);
        } finally {
          clearTimeout(timer);
        }
      })
      .finally(() => {
        if (pending.get(info.key) === entry) pending.delete(info.key);
      });
    chain = entry.result.catch(() => undefined);
    pending.set(info.key, entry);
    return join(entry, info.signal);
  };
}
