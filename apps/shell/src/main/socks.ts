import net from "node:net";
import { TakiError } from "@taki/core";

/**
 * Máy khách SOCKS tối thiểu cho tầng tải mạng (TPL-01/AG-04): SOCKS4, SOCKS4a, SOCKS5 (RFC 1928) với đăng nhập
 * tên/mật khẩu (RFC 1929). Chỉ lệnh CONNECT; trả về socket đã thông tới đích để TLS chạy tiếp từ ứng dụng.
 *
 * - `address` là IP (đã ghim, phân giải tại chỗ) hoặc tên máy (proxy phân giải — SOCKS4a/SOCKS5 "h").
 * - Lỗi xác thực ném `SocksAuthError` để tầng trên hỏi/xóa thông tin đăng nhập; lỗi khác là TakiError.
 */

export interface SocksTarget {
  /** IP (v4/v6) hoặc tên máy. */
  address: string;
  port: number;
}

export interface SocksOptions {
  version: 4 | 5;
  proxy: { host: string; port: number };
  target: SocksTarget;
  credentials?: { user: string; pass: string } | null;
  signal?: AbortSignal;
  timeoutMs: number;
  /** Mở kết nối TCP tới proxy (kiểm thử có thể thay). */
  connect?: (host: string, port: number) => net.Socket;
}

/** Proxy SOCKS5 đòi đăng nhập (không có/ sai thông tin). `rejected` = đã gửi thông tin nhưng bị từ chối. */
export class SocksAuthError extends Error {
  constructor(readonly rejected: boolean) {
    super(rejected ? "socks auth rejected" : "socks auth required");
  }
}

const SOCKS5_REPLY: Record<number, string> = {
  1: "general failure",
  2: "not allowed by ruleset",
  3: "network unreachable",
  4: "host unreachable",
  5: "connection refused",
  6: "TTL expired",
  7: "command not supported",
  8: "address type not supported",
};

/** Trần bộ đệm bắt tay: proxy gửi nhiều hơn mức này trước khi bắt tay xong là sai giao thức. */
const MAX_HANDSHAKE_BUFFER = 64 * 1024;

/** Đọc dần đúng n byte từ socket; đệm tuyến tính (danh sách mảnh), có trần; chỉ gỡ đúng các trình nghe của mình. */
class Reader {
  private chunks: Buffer[] = [];
  private size = 0;
  private waiters: { n: number; resolve: (b: Buffer) => void; reject: (e: unknown) => void }[] = [];
  private err: unknown = null;
  private onData = (d: Buffer) => {
    this.chunks.push(d);
    this.size += d.length;
    if (this.size > MAX_HANDSHAKE_BUFFER) return this.fail(new TakiError("PROCESS_FAILED", "netProxyProtocol", { retryable: true }));
    this.flush();
  };
  private onErr = (e: unknown) => this.fail(e);
  private onClose = () => this.fail(new TakiError("PROCESS_FAILED", "netProxyConnect", { retryable: true }));
  constructor(private sock: net.Socket) {
    sock.on("data", this.onData);
    sock.on("error", this.onErr);
    sock.on("close", this.onClose);
  }
  private fail(e: unknown) {
    if (this.err) return;
    this.err = e;
    for (const w of this.waiters.splice(0)) w.reject(e);
  }
  private take(n: number): Buffer {
    const all = this.chunks.length === 1 ? this.chunks[0] : Buffer.concat(this.chunks, this.size);
    const out = Buffer.from(all.subarray(0, n));
    const rest = all.subarray(n);
    this.chunks = rest.length ? [rest] : [];
    this.size = rest.length;
    return out;
  }
  private flush() {
    while (this.waiters.length && this.size >= this.waiters[0].n) {
      const w = this.waiters.shift()!;
      w.resolve(this.take(w.n));
    }
  }
  read(n: number): Promise<Buffer> {
    if (this.err) return Promise.reject(this.err);
    return new Promise((resolve, reject) => {
      this.waiters.push({ n, resolve, reject });
      this.flush();
    });
  }
  /** Phần đã nhận quá handshake (không nên có) — trả lại để không mất byte. */
  rest(): Buffer {
    return this.take(this.size);
  }
  detach() {
    this.sock.off("data", this.onData);
    this.sock.off("error", this.onErr);
    this.sock.off("close", this.onClose);
  }
}

function ipv4Bytes(ip: string): Buffer {
  return Buffer.from(ip.split(".").map((x) => Number(x)));
}

function ipv6Bytes(ip: string): Buffer {
  // Chuẩn hóa qua URL rồi tự mở rộng "::".
  const [head, tail] = ip.includes("::") ? ip.split("::") : [ip, null];
  const parse = (s: string) => (s ? s.split(":") : []);
  let parts: string[];
  if (tail === null) parts = parse(head);
  else {
    const h = parse(head);
    const t = parse(tail);
    parts = [...h, ...Array(8 - h.length - t.length).fill("0"), ...t];
  }
  // Đuôi IPv4 nhúng (::ffff:1.2.3.4).
  const last = parts[parts.length - 1];
  if (last && last.includes(".")) {
    const b = ipv4Bytes(last);
    parts.splice(parts.length - 1, 1, ((b[0] << 8) | b[1]).toString(16), ((b[2] << 8) | b[3]).toString(16));
  }
  const out = Buffer.alloc(16);
  parts.forEach((p, i) => out.writeUInt16BE(parseInt(p || "0", 16), i * 2));
  return out;
}

export function socksConnect(o: SocksOptions): Promise<net.Socket> {
  return new Promise((resolve, reject) => {
    const sock = (o.connect ?? ((h, p) => net.connect({ host: h, port: p })))(o.proxy.host, o.proxy.port);
    const reader = new Reader(sock);
    let done = false;
    const finish = (e: unknown, s?: net.Socket) => {
      if (done) return;
      done = true;
      sock.off("error", onSockErr);
      clearTimeout(timer);
      o.signal?.removeEventListener("abort", onAbort);
      if (e) {
        sock.destroy();
        reject(e);
      } else resolve(s!);
    };
    const timer = setTimeout(() => finish(new TakiError("PROCESS_FAILED", "netProxyTimeout", { retryable: true })), o.timeoutMs);
    const onAbort = () => finish(new TakiError("CANCELED"));
    o.signal?.addEventListener("abort", onAbort, { once: true });
    const onSockErr = (e: unknown) => finish(e instanceof TakiError ? e : new TakiError("PROCESS_FAILED", "netProxyConnect", { retryable: true, cause: e }));
    sock.on("error", onSockErr);
    if (o.signal?.aborted) onAbort();

    const run = async () => {
      await new Promise<void>((res, rej) => {
        if (!sock.connecting) return res();
        sock.once("connect", () => res());
        sock.once("error", rej);
      });
      if (o.credentials && (Buffer.byteLength(o.credentials.user, "utf8") > 255 || Buffer.byteLength(o.credentials.pass, "utf8") > 255)) {
        // RFC 1929: tối đa 255 byte — báo rõ TRƯỚC khi gửi gì (không cắt ngầm).
        throw new TakiError("PERMISSION_DENIED", "netProxyCredsTooLong");
      }
      const { address, port } = o.target;
      const ipType = net.isIP(address);
      if (port < 1 || port > 65535) throw new TakiError("PERMISSION_DENIED", "netBadPort");
      if (o.version === 4) {
        if (ipType === 6) throw new TakiError("FEATURE_UNAVAILABLE", "netSocks4Ipv6");
        const portB = Buffer.alloc(2);
        portB.writeUInt16BE(port);
        const user = Buffer.from(o.credentials?.user ?? "", "utf8");
        const parts: Buffer[] = [Buffer.from([4, 1]), portB];
        if (ipType === 4) parts.push(ipv4Bytes(address), user, Buffer.from([0]));
        else {
          // SOCKS4a: IP 0.0.0.x (x ≠ 0), sau userid là tên máy.
          if (Buffer.byteLength(address) > 255) throw new TakiError("PERMISSION_DENIED", "netBadHost");
          parts.push(Buffer.from([0, 0, 0, 1]), user, Buffer.from([0]), Buffer.from(address, "utf8"), Buffer.from([0]));
        }
        sock.write(Buffer.concat(parts));
        const r = await reader.read(8);
        if (r[0] !== 0) throw new TakiError("PROCESS_FAILED", "netProxyProtocol", { retryable: true });
        if (r[1] !== 0x5a) throw new TakiError("PROCESS_FAILED", `netSocks:${r[1]}`, { retryable: r[1] === 0x5b });
      } else {
        const creds = o.credentials;
        sock.write(Buffer.from(creds ? [5, 2, 0, 2] : [5, 1, 0]));
        const m = await reader.read(2);
        if (m[0] !== 5) throw new TakiError("PROCESS_FAILED", "netProxyProtocol", { retryable: true });
        if (m[1] === 0xff) throw new SocksAuthError(false);
        if (m[1] === 2) {
          if (!creds) throw new SocksAuthError(false);
          const u = Buffer.from(creds.user, "utf8");
          const p = Buffer.from(creds.pass, "utf8");
          sock.write(Buffer.concat([Buffer.from([1, u.length]), u, Buffer.from([p.length]), p]));
          const a = await reader.read(2);
          if (a[0] !== 1) throw new TakiError("PROCESS_FAILED", "netProxyProtocol", { retryable: true });
          if (a[1] !== 0) throw new SocksAuthError(true);
        } else if (m[1] !== 0) throw new TakiError("PROCESS_FAILED", "netProxyProtocol", { retryable: true });
        let addr: Buffer;
        if (ipType === 4) addr = Buffer.concat([Buffer.from([1]), ipv4Bytes(address)]);
        else if (ipType === 6) addr = Buffer.concat([Buffer.from([4]), ipv6Bytes(address)]);
        else {
          const h = Buffer.from(address, "utf8");
          if (h.length > 255 || !h.length) throw new TakiError("PERMISSION_DENIED", "netBadHost");
          addr = Buffer.concat([Buffer.from([3, h.length]), h]);
        }
        const portB = Buffer.alloc(2);
        portB.writeUInt16BE(port);
        sock.write(Buffer.concat([Buffer.from([5, 1, 0]), addr, portB]));
        const head = await reader.read(4);
        if (head[0] !== 5) throw new TakiError("PROCESS_FAILED", "netProxyProtocol", { retryable: true });
        if (head[1] !== 0) throw new TakiError("PROCESS_FAILED", `netSocks:${SOCKS5_REPLY[head[1]] ? head[1] : "x"}`, { retryable: head[1] !== 2 });
        // Bỏ qua địa chỉ ràng buộc trong trả lời.
        const atyp = head[3];
        const len = atyp === 1 ? 4 : atyp === 4 ? 16 : atyp === 3 ? (await reader.read(1))[0] : -1;
        if (len < 0) throw new TakiError("PROCESS_FAILED", "netProxyProtocol", { retryable: true });
        await reader.read(len + 2);
      }
      const extra = reader.rest();
      reader.detach();
      if (extra.length) sock.unshift(extra);
      return sock;
    };
    run().then(
      (s) => finish(null, s),
      (e) => finish(e),
    );
  });
}
