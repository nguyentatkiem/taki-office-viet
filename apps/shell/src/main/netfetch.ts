import { promises as dnsp } from "node:dns";
import http from "node:http";
import https from "node:https";
import net from "node:net";
import tls from "node:tls";
import { Readable } from "node:stream";
import { TakiError } from "@taki/core";
import { isPrivateHost, parseIPv6 } from "./catalog-core";

/**
 * Tải HTTP(S) từ tiến trình Main cho kho mẫu (TPL-01) và Trợ lý AI (AG-04):
 *
 * 1. **Ghim DNS (chống DNS rebinding):** phân giải tên máy MỘT lần, kiểm mọi địa chỉ nhận được; nếu yêu cầu không được
 *    phép tới mạng nội bộ mà tên trỏ vào loopback/mạng riêng/link-local/ULA/CGNAT/ánh xạ IPv4 → từ chối. Kết nối đi tới
 *    đúng địa chỉ đã kiểm (tùy chọn `lookup`), SNI/Host/kiểm chứng chỉ vẫn theo tên máy gốc.
 * 2. **Proxy công ty:** hỏi cấu hình proxy (Electron `session.resolveProxy` — cài đặt hệ thống/PAC; hoặc biến môi trường
 *    HTTPS_PROXY/HTTP_PROXY/NO_PROXY). Proxy HTTP được dùng bằng đường hầm CONNECT; TLS vẫn đi thẳng từ ứng dụng tới máy chủ
 *    đích (proxy không đọc được nội dung). Qua proxy, tên máy do proxy phân giải: ứng dụng vẫn phân giải thử tại chỗ và từ chối
 *    nếu ra địa chỉ nội bộ; không phân giải được tại chỗ (DNS chia tách) thì để proxy quyết định.
 * 3. Không theo chuyển hướng (người gọi tự xử lý từng chặng), không cookie, không thông tin xác thực.
 *
 * Đánh đổi so với Electron `net.fetch` (theo proxy hệ thống và kho chứng chỉ hệ điều hành): `net.fetch` không cho ghim DNS.
 * Ở đây dùng Node `https` → chứng chỉ theo bộ CA của Node; proxy chặn-giải-mã TLS của công ty cần thêm CA gốc qua
 * NODE_EXTRA_CA_CERTS (xem docs/QUAN_TRI_TO_CHUC.md).
 */

export type LookupFn = (hostname: string) => Promise<{ address: string; family: number }[]>;
/** Kết quả kiểu PAC: "DIRECT", "PROXY host:port; DIRECT", "HTTPS host:port"… */
export type ResolveProxyFn = (url: string) => Promise<string>;

export interface SecureFetchInit {
  method?: string;
  headers?: Record<string, string>;
  body?: string | Uint8Array;
  signal?: AbortSignal;
  /** Cho phép đích là địa chỉ nội bộ (kho mẫu đặt trên máy nội bộ, Ollama trên máy). Mặc định: không. */
  allowPrivate?: boolean;
  redirect?: "manual";
}

export interface SecureFetchOptions {
  lookup?: LookupFn;
  resolveProxy?: ResolveProxyFn;
  env?: NodeJS.ProcessEnv;
  /** Thời gian chờ kết nối/đường hầm (ms). */
  connectTimeoutMs?: number;
  /** CA bổ sung (kiểm thử; quản trị dùng NODE_EXTRA_CA_CERTS). */
  ca?: string | Buffer;
  /** Trần byte thân phản hồi; vượt thì luồng bị hủy (đọc thân báo lỗi) thay vì nuốt hết bộ nhớ. */
  maxResponseBytes?: number;
}

const defaultLookup: LookupFn = (h) => dnsp.lookup(h, { all: true, verbatim: true });

/** Proxy theo biến môi trường (HTTPS_PROXY/HTTP_PROXY/ALL_PROXY, NO_PROXY) cho URL đích. Trả về "DIRECT" hoặc "PROXY host:port". */
export function envProxyFor(target: URL, env: NodeJS.ProcessEnv = process.env): string {
  const pick = (...names: string[]) => names.map((n) => env[n] ?? env[n.toLowerCase()]).find((v) => !!v);
  const raw = target.protocol === "https:" ? pick("HTTPS_PROXY", "ALL_PROXY") : pick("HTTP_PROXY", "ALL_PROXY");
  if (!raw) return "DIRECT";
  if (noProxyMatches(target, pick("NO_PROXY") ?? "")) return "DIRECT";
  try {
    const u = new URL(raw.includes("://") ? raw : `http://${raw}`);
    // Proxy https://, socks… chưa hỗ trợ: KHÔNG lặng lẽ đi thẳng (có thể vi phạm chính sách mạng công ty) — báo lỗi rõ.
    if (u.protocol !== "http:") return `UNSUPPORTED ${u.protocol}`;
    if (u.username || u.password) return "UNSUPPORTED auth";
    return `PROXY ${u.hostname.includes(":") ? `[${u.hostname}]` : u.hostname}:${u.port || 80}`;
  } catch {
    return "UNSUPPORTED invalid";
  }
}

/**
 * NO_PROXY theo quy ước curl/Go: "*" = tất cả; "vidu.vn" khớp vidu.vn và mọi tên con; ".vidu.vn"/"*.vidu.vn" như nhau;
 * "máy:cổng"; IP và dải CIDR (IPv4 "10.0.0.0/8", IPv6 "fd00::/8").
 */
export function noProxyMatches(target: URL, list: string): boolean {
  const host = target.hostname.replace(/^\[|\]$/g, "").toLowerCase();
  const port = target.port || (target.protocol === "https:" ? "443" : "80");
  for (let e of list.split(/[\s,]+/).filter(Boolean)) {
    e = e.toLowerCase();
    if (e === "*") return true;
    if (e.includes("/")) {
      if (cidrContains(e, host)) return true;
      continue;
    }
    let p = "";
    const v6 = /^\[([^\]]+)\](?::(\d+))?$/.exec(e);
    if (v6) {
      e = v6[1];
      p = v6[2] ?? "";
    } else {
      const m = /^([^:]+):(\d+)$/.exec(e);
      if (m) {
        e = m[1];
        p = m[2];
      }
    }
    if (p && p !== port) continue;
    const bare = e.replace(/^\*?\./, "");
    if (host === bare || host.endsWith(`.${bare}`)) return true;
  }
  return false;
}

function ipBytes(h: string): Uint8Array | null {
  if (net.isIPv4(h)) return Uint8Array.from(h.split(".").map(Number));
  if (net.isIPv6(h)) return parseIPv6(h);
  return null;
}

/** Địa chỉ IP `host` có nằm trong dải CIDR không (cùng họ địa chỉ). */
export function cidrContains(cidr: string, host: string): boolean {
  const [net0, bitsRaw] = cidr.split("/");
  const a = ipBytes(net0.replace(/^\[|\]$/g, ""));
  const b = ipBytes(host);
  const bits = Number(bitsRaw);
  if (!a || !b || a.length !== b.length || !Number.isInteger(bits) || bits < 0 || bits > a.length * 8) return false;
  for (let i = 0; i < bits; i++) {
    const byte = i >> 3;
    const mask = 0x80 >> (i & 7);
    if ((a[byte] & mask) !== (b[byte] & mask)) return false;
  }
  return true;
}

/** Tách chuỗi kiểu PAC thành danh sách lựa chọn; chỉ hỗ trợ PROXY (HTTP CONNECT) và DIRECT. */
export function parseProxyList(pac: string): ({ kind: "direct" } | { kind: "proxy"; host: string; port: number } | { kind: "unsupported"; raw: string })[] {
  const out: ({ kind: "direct" } | { kind: "proxy"; host: string; port: number } | { kind: "unsupported"; raw: string })[] = [];
  for (const part of pac.split(";").map((s) => s.trim()).filter(Boolean)) {
    const [kw, hp] = part.split(/\s+/, 2);
    const k = kw.toUpperCase();
    if (k === "DIRECT") out.push({ kind: "direct" });
    else if (k === "PROXY" && hp) {
      const m = /^\[?([^\]]+?)\]?:(\d+)$/.exec(hp);
      if (m) out.push({ kind: "proxy", host: m[1], port: Number(m[2]) });
      else out.push({ kind: "unsupported", raw: part });
    } else out.push({ kind: "unsupported", raw: part });
  }
  return out.length ? out : [{ kind: "direct" }];
}

const isIp = (h: string) => net.isIP(h.replace(/^\[|\]$/g, "")) !== 0;

/** Lỗi kèm giai đoạn: `beforeSend` = chưa kết nối xong nên chưa byte nào của yêu cầu đi ra — được thử đường khác. */
class NetPhaseError extends Error {
  constructor(
    readonly inner: unknown,
    readonly beforeSend: boolean,
  ) {
    super(String((inner as Error)?.message ?? inner));
  }
}

/** Phân giải và kiểm địa chỉ. Trả về TẤT CẢ địa chỉ đã kiểm (để thử lần lượt), hoặc null khi không phân giải được và `soft`. */
async function pinAddress(hostname: string, allowPrivate: boolean, lookup: LookupFn, soft: boolean): Promise<{ address: string; family: number }[] | null> {
  const bare = hostname.replace(/^\[|\]$/g, "");
  if (isIp(bare)) {
    if (!allowPrivate && isPrivateHost(bare)) throw new TakiError("PERMISSION_DENIED", "netPrivateAddress");
    return [{ address: bare, family: net.isIP(bare) }];
  }
  let addrs: { address: string; family: number }[];
  try {
    addrs = await lookup(bare);
  } catch (e) {
    if (soft) return null;
    throw new TakiError("PROCESS_FAILED", "netDns", { retryable: true, cause: e });
  }
  if (!addrs.length) {
    if (soft) return null;
    throw new TakiError("PROCESS_FAILED", "netDns", { retryable: true });
  }
  // Mọi địa chỉ đều phải hợp lệ (không chọn một địa chỉ "sạch" trong khi tên còn trỏ vào nội bộ).
  if (!allowPrivate && addrs.some((a) => isPrivateHost(a.address))) throw new TakiError("PERMISSION_DENIED", "netPrivateAddress");
  return addrs.map((a) => ({ address: a.address, family: a.family === 6 ? 6 : 4 }));
}

function openTunnel(proxy: { host: string; port: number }, target: { host: string; port: number }, signal: AbortSignal | undefined, timeoutMs: number): Promise<net.Socket> {
  return new Promise((resolve, reject) => {
    const authority = `${target.host.includes(":") ? `[${target.host}]` : target.host}:${target.port}`;
    const req = http.request({ host: proxy.host, port: proxy.port, method: "CONNECT", path: authority, headers: { host: authority }, timeout: timeoutMs });
    const onAbort = () => req.destroy(new TakiError("CANCELED"));
    signal?.addEventListener("abort", onAbort, { once: true });
    req.on("connect", (res, socket) => {
      signal?.removeEventListener("abort", onAbort);
      if (res.statusCode !== 200) {
        socket.destroy();
        reject(new TakiError("PROCESS_FAILED", res.statusCode === 407 ? "netProxyAuth" : `netProxy:${res.statusCode}`, { retryable: res.statusCode !== 407 }));
        return;
      }
      resolve(socket);
    });
    req.on("timeout", () => req.destroy(new TakiError("PROCESS_FAILED", "netProxyTimeout", { retryable: true })));
    req.on("error", (e) => {
      signal?.removeEventListener("abort", onAbort);
      reject(e instanceof TakiError ? e : new TakiError("PROCESS_FAILED", "netProxyConnect", { retryable: true, cause: e }));
    });
    req.end();
  });
}

/** Tạo hàm fetch (tương thích tối thiểu với WHATWG fetch: trả về `Response`) có ghim DNS và proxy. */
export function makeSecureFetch(opts: SecureFetchOptions = {}) {
  const lookup = opts.lookup ?? defaultLookup;
  const env = opts.env ?? process.env;
  const connectTimeout = opts.connectTimeoutMs ?? 15000;
  const resolveProxy: ResolveProxyFn = opts.resolveProxy ?? (async (u) => envProxyFor(new URL(u), env));

  return async function secureFetch(input: string, init: SecureFetchInit = {}): Promise<Response> {
    const url = new URL(input);
    if (url.protocol !== "https:" && url.protocol !== "http:") throw new TakiError("PERMISSION_DENIED", "netScheme");
    if (url.username || url.password) throw new TakiError("PERMISSION_DENIED", "netUserinfo");
    if (init.signal?.aborted) throw new TakiError("CANCELED");
    const allowPrivate = !!init.allowPrivate;
    const port = Number(url.port || (url.protocol === "https:" ? 443 : 80));
    const hostname = url.hostname.replace(/^\[|\]$/g, "");
    // Máy nội bộ/loopback không bao giờ đi qua proxy.
    const loopbackish = isPrivateHost(hostname);
    let choices = loopbackish ? [{ kind: "direct" as const }] : parseProxyList(await resolveProxy(url.toString()).catch(() => "DIRECT"));
    if (url.protocol === "http:") choices = choices.filter((c) => c.kind === "direct"); // http chỉ dùng cho loopback/nội bộ
    const usable = choices.filter((c) => c.kind !== "unsupported") as ({ kind: "direct" } | { kind: "proxy"; host: string; port: number })[];
    if (!usable.length) throw new TakiError("FEATURE_UNAVAILABLE", "netProxyUnsupported");

    let lastErr: unknown;
    for (const choice of usable) {
      try {
        return await once(url, hostname, port, choice, init, allowPrivate);
      } catch (e) {
        lastErr = e;
        // Chỉ thử đường kế tiếp khi lỗi ở giai đoạn KẾT NỐI (chưa gửi byte nào của yêu cầu): không gửi lại nội dung
        // (POST) lần hai; lỗi chính sách/hủy/chứng chỉ không thử đường khác.
        if (!(e instanceof NetPhaseError) || !e.beforeSend) throw e instanceof NetPhaseError ? e.inner : e;
        lastErr = e.inner;
      }
    }
    throw lastErr instanceof NetPhaseError ? lastErr.inner : lastErr;
  };

  async function once(url: URL, hostname: string, port: number, choice: { kind: "direct" } | { kind: "proxy"; host: string; port: number }, init: SecureFetchInit, allowPrivate: boolean): Promise<Response> {
    const pinned = await pinAddress(hostname, allowPrivate, lookup, choice.kind === "proxy");
    const headers: Record<string, string> = { ...(init.headers ?? {}), host: url.host };
    const body = typeof init.body === "string" ? Buffer.from(init.body) : init.body ? Buffer.from(init.body) : undefined;
    if (body) headers["content-length"] = String(body.byteLength);
    const https_ = url.protocol === "https:";
    const ipTarget = isIp(hostname);
    // Kiểm danh tính máy chủ LUÔN theo tên/IP đích gốc (kể cả khi đi qua đường hầm proxy).
    const identity = (_h: string, cert: tls.PeerCertificate) => tls.checkServerIdentity(hostname, cert);
    const reqOpts: https.RequestOptions = {
      method: init.method ?? "GET",
      host: hostname,
      port,
      path: `${url.pathname}${url.search}`,
      headers,
      agent: false,
      ...(opts.ca ? { ca: opts.ca } : {}),
    };
    if (https_) {
      (reqOpts as tls.ConnectionOptions).checkServerIdentity = identity;
      if (!ipTarget) (reqOpts as tls.ConnectionOptions).servername = hostname;
    }
    if (choice.kind === "direct") {
      // Ghim: chỉ kết nối tới các địa chỉ đã kiểm (thử lần lượt/autoSelectFamily); SNI/chứng chỉ theo tên máy.
      const list = pinned!;
      reqOpts.lookup = ((_h: string, o: unknown, cb: unknown) => {
        const callback = (typeof o === "function" ? o : cb) as (err: Error | null, address: string | { address: string; family: number }[], family?: number) => void;
        const all = typeof o === "object" && o !== null && (o as { all?: boolean }).all;
        if (all) callback(null, list.map((x) => ({ ...x })));
        else callback(null, list[0].address, list[0].family);
      }) as never;
      (reqOpts as { autoSelectFamily?: boolean }).autoSelectFamily = true;
    } else {
      let tunnel: net.Socket;
      try {
        tunnel = await openTunnel(choice, { host: hostname, port }, init.signal, connectTimeout);
      } catch (e) {
        // Lỗi dựng đường hầm: chưa gửi gì → được thử đường kế tiếp (trừ hủy).
        throw new NetPhaseError(e, !(e instanceof TakiError && e.code === "CANCELED"));
      }
      // Node chỉ dùng createConnection khi KHÔNG có agent (agent:false tạo agent mới và bỏ qua nó).
      delete reqOpts.agent;
      reqOpts.createConnection = (() =>
        https_
          ? tls.connect({
              socket: tunnel,
              host: hostname,
              servername: ipTarget ? undefined : hostname,
              checkServerIdentity: identity,
              ALPNProtocols: ["http/1.1"],
              ...(opts.ca ? { ca: opts.ca } : {}),
            })
          : tunnel) as never;
    }

    return new Promise<Response>((resolve, reject) => {
      const mod = https_ ? https : http;
      // Đã kết nối xong (TCP với http, bắt tay TLS với https) → từ đây byte yêu cầu có thể đã đi: không thử đường khác.
      let connected = false;
      const req = mod.request(reqOpts, (res) => {
        init.signal?.removeEventListener("abort", onAbort);
        const h = new Headers();
        for (const [k, v] of Object.entries(res.headers)) {
          if (v === undefined) continue;
          if (Array.isArray(v)) v.forEach((x) => h.append(k, x));
          else h.set(k, String(v));
        }
        const status = res.statusCode ?? 0;
        const noBody = status === 204 || status === 304 || (init.method ?? "GET") === "HEAD";
        if (init.signal) init.signal.addEventListener("abort", () => res.destroy(), { once: true });
        const stream = noBody ? null : (Readable.toWeb(res) as unknown as ReadableStream<Uint8Array>);
        if (noBody) res.resume();
        else if (opts.maxResponseBytes) {
          const cap = opts.maxResponseBytes;
          let n = 0;
          if (Number(res.headers["content-length"] ?? 0) > cap) res.destroy(new TakiError("PROCESS_FAILED", "netResponseTooLarge"));
          else
            res.on("data", (c: Buffer) => {
              n += c.length;
              if (n > cap) res.destroy(new TakiError("PROCESS_FAILED", "netResponseTooLarge"));
            });
        }
        resolve(new Response(stream, { status: status < 200 || status > 599 ? 502 : status, headers: h }));
      });
      req.on("socket", (sock) => {
        const mark = () => (connected = true);
        if (https_) sock.once("secureConnect", mark);
        else if ((sock as net.Socket).connecting === false) mark();
        else sock.once("connect", mark);
      });
      const onAbort = () => req.destroy(new TakiError("CANCELED"));
      init.signal?.addEventListener("abort", onAbort, { once: true });
      // Không đặt thời gian chờ rảnh ở đây: mô hình AI có thể im lặng lâu trước khi trả lời; người gọi tự hủy theo hạn của mình.
      req.on("error", (e) => {
        init.signal?.removeEventListener("abort", onAbort);
        if (e instanceof TakiError) return reject(e.code === "CANCELED" ? e : new NetPhaseError(e, !connected));
        // Lỗi chứng chỉ/TLS: báo rõ, không âm thầm đổi đường (không đi thẳng khi proxy bị từ chối vì chứng chỉ).
        const code = String((e as NodeJS.ErrnoException).code ?? "");
        if (/CERT|SELF_SIGNED|UNABLE_TO_VERIFY|ERR_TLS|HOSTNAME|IP_ADDRESS|ALTNAME|ERR_SSL/.test(code) || /altnames|certificate/i.test(e.message)) {
          return reject(new TakiError("PROCESS_FAILED", "netTls", { retryable: false, cause: e }));
        }
        reject(new NetPhaseError(new TakiError("PROCESS_FAILED", "netConnect", { retryable: true, cause: e }), !connected));
      });
      if (body) req.write(body);
      req.end();
    });
  }
}
