import { promises as dnsp } from "node:dns";
import http from "node:http";
import https from "node:https";
import net from "node:net";
import tls from "node:tls";
import { Readable } from "node:stream";
import { TakiError } from "@taki/core";
import { isPrivateHost, parseIPv6 } from "./catalog-core";
import { credsTooLong, type ProxyCredentials, type ProxyKey, type ProxyPromptFn } from "./proxyauth";
import { SocksAuthError, socksConnect } from "./socks";
import { buildTrust } from "./systemca";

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
 * 3. Proxy SOCKS4/4a/5: SOCKS4 và `socks5://` phân giải TẠI CHỖ rồi gửi IP đã ghim (ghim DNS đầy đủ); SOCKS4a, `socks5h://`
 *    và mục PAC "SOCKS5" để proxy phân giải (kiểm thử tại chỗ như đường CONNECT).
 * 4. Proxy cần đăng nhập: HTTP 407 kiểu Basic và SOCKS5 tên/mật khẩu — lấy từ biến môi trường (`http://u:p@proxy`), kho đã
 *    lưu (mã hóa safeStorage) hoặc hộp thoại do Main sở hữu; thử lại một lần; sai thì xóa mục đã lưu. NTLM/Negotiate (Kerberos)
 *    chưa hỗ trợ trên đường này (cần Electron `net` — không ghim DNS được) → báo `netProxyAuthUnsupported`.
 * 5. Chứng chỉ: tin bộ gốc của Node + kho chứng chỉ của hệ điều hành (systemca.ts) + NODE_EXTRA_CA_CERTS.
 * 6. Không theo chuyển hướng (người gọi tự xử lý từng chặng), không cookie.
 *
 * Đánh đổi so với Electron `net.fetch` (tự theo proxy hệ thống, NTLM/Kerberos, kho chứng chỉ hệ điều hành): `net.fetch` không
 * cho ghim DNS nên không chống được DNS rebinding. Ở đây dùng Node `https` và tự đọc kho chứng chỉ của hệ điều hành.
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
  /** Đăng nhập proxy: kho (mã hóa) + hộp thoại do Main sở hữu. Không có → chỉ dùng thông tin trong biến môi trường. */
  proxyAuth?: {
    store: { get(k: ProxyKey): Promise<ProxyCredentials | null>; set(k: ProxyKey, c: ProxyCredentials, remember: boolean): Promise<void>; clear(k: ProxyKey, expected?: ProxyCredentials): Promise<void>; canPersist(): boolean };
    prompt?: ProxyPromptFn;
  };
  /** Chứng chỉ gốc của hệ điều hành (mặc định: đọc kho hệ thống; kiểm thử có thể thay). `false` = không dùng. */
  systemCa?: (() => Promise<string[]>) | false;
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
    const host = u.hostname.includes(":") ? `[${u.hostname.replace(/^\[|\]$/g, "")}]` : u.hostname;
    // socks4 / socks5 = phân giải tại chỗ (như curl); socks4a / socks5h = proxy phân giải.
    const kw = ENV_SCHEMES[u.protocol];
    // Proxy https:// (TLS tới proxy) chưa hỗ trợ: KHÔNG lặng lẽ đi thẳng (có thể vi phạm chính sách mạng công ty) — báo lỗi rõ.
    if (!kw) return `UNSUPPORTED ${u.protocol}`;
    return `${kw} ${host}:${u.port || (kw === "PROXY" ? 80 : 1080)}`;
  } catch {
    return "UNSUPPORTED invalid";
  }
}

const ENV_SCHEMES: Record<string, string> = { "http:": "PROXY", "socks4:": "SOCKS4", "socks4a:": "SOCKS4A", "socks5:": "SOCKS5-LOCAL", "socks5h:": "SOCKS5", "socks:": "SOCKS5-LOCAL" };

/** Khóa kho đăng nhập proxy theo loại + máy + cổng. */
export const proxyKey = (kind: "http" | "socks5" | "socks4", host: string, port: number): ProxyKey => `${kind}:${host.toLowerCase()}:${port}`;

/** Thông tin đăng nhập có sẵn trong biến môi trường proxy (`http://user:pass@proxy:3128`, `socks5://u:p@…`). */
export function envProxyCredentials(env: NodeJS.ProcessEnv = process.env): Map<ProxyKey, ProxyCredentials> {
  const out = new Map<ProxyKey, ProxyCredentials>();
  for (const n of ["HTTPS_PROXY", "HTTP_PROXY", "ALL_PROXY"]) {
    const raw = env[n] ?? env[n.toLowerCase()];
    if (!raw) continue;
    try {
      const u = new URL(raw.includes("://") ? raw : `http://${raw}`);
      if (!u.username) continue;
      const kw = ENV_SCHEMES[u.protocol];
      if (!kw) continue;
      const kind = kw === "PROXY" ? "http" : kw.startsWith("SOCKS4") ? "socks4" : "socks5";
      const host = u.hostname.replace(/^\[|\]$/g, "");
      out.set(proxyKey(kind, host, Number(u.port || (kind === "http" ? 80 : 1080))), { user: decodeURIComponent(u.username), pass: decodeURIComponent(u.password) });
    } catch {
      /* bỏ qua */
    }
  }
  return out;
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

export type ProxyChoice =
  | { kind: "direct" }
  | { kind: "proxy"; host: string; port: number }
  | { kind: "socks"; version: 4 | 5; remoteDns: boolean; host: string; port: number }
  | { kind: "unsupported"; raw: string };

/**
 * Tách chuỗi kiểu PAC thành danh sách lựa chọn: DIRECT, PROXY (HTTP CONNECT), SOCKS/SOCKS4 (phân giải tại chỗ như Chromium),
 * SOCKS4A, SOCKS5 (proxy phân giải như Chromium) và mục nội bộ SOCKS5-LOCAL (từ `socks5://` trong biến môi trường).
 */
export function parseProxyList(pac: string): ProxyChoice[] {
  const out: ProxyChoice[] = [];
  for (const part of pac.split(";").map((s) => s.trim()).filter(Boolean)) {
    const [kw, hp] = part.split(/\s+/, 2);
    const k = kw.toUpperCase();
    if (k === "DIRECT") {
      out.push({ kind: "direct" });
      continue;
    }
    const m = hp ? /^\[?([^\]]+?)\]?:(\d+)$/.exec(hp) : null;
    const port = m ? Number(m[2]) : 0;
    if (!m || port < 1 || port > 65535) {
      out.push({ kind: "unsupported", raw: part });
      continue;
    }
    if (k === "PROXY") out.push({ kind: "proxy", host: m[1], port });
    else if (k === "SOCKS" || k === "SOCKS4") out.push({ kind: "socks", version: 4, remoteDns: false, host: m[1], port });
    else if (k === "SOCKS4A") out.push({ kind: "socks", version: 4, remoteDns: true, host: m[1], port });
    else if (k === "SOCKS5") out.push({ kind: "socks", version: 5, remoteDns: true, host: m[1], port });
    else if (k === "SOCKS5-LOCAL") out.push({ kind: "socks", version: 5, remoteDns: false, host: m[1], port });
    else out.push({ kind: "unsupported", raw: part });
  }
  return out.length ? out : [{ kind: "direct" }];
}

/** Proxy đòi đăng nhập (407 hoặc SOCKS5). `schemes` rỗng = SOCKS. */
class ProxyAuthNeeded extends Error {
  constructor(
    readonly schemes: string[],
    readonly realm?: string,
  ) {
    super("proxy auth needed");
  }
}

function parseProxyAuthenticate(h: string | string[] | undefined): { schemes: string[]; realm?: string } {
  const list = (Array.isArray(h) ? h : h ? [h] : []).flatMap((x) => x.split(/,(?=\s*[A-Za-z]+(?:\s|$))/));
  const schemes: string[] = [];
  let realm: string | undefined;
  for (const item of list) {
    const m = /^\s*([A-Za-z-]+)/.exec(item);
    if (!m) continue;
    schemes.push(m[1].toLowerCase());
    const r = /realm\s*=\s*"([^"]{0,200})"/i.exec(item);
    if (r && !realm) realm = r[1];
  }
  return { schemes, realm };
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

function openTunnel(proxy: { host: string; port: number }, target: { host: string; port: number }, signal: AbortSignal | undefined, timeoutMs: number, creds?: ProxyCredentials | null): Promise<net.Socket> {
  return new Promise((resolve, reject) => {
    const authority = `${target.host.includes(":") ? `[${target.host}]` : target.host}:${target.port}`;
    const headers: Record<string, string> = { host: authority };
    if (creds) headers["proxy-authorization"] = `Basic ${Buffer.from(`${creds.user}:${creds.pass}`, "utf8").toString("base64")}`;
    const req = http.request({ host: proxy.host, port: proxy.port, method: "CONNECT", path: authority, headers, timeout: timeoutMs });
    const onAbort = () => req.destroy(new TakiError("CANCELED"));
    signal?.addEventListener("abort", onAbort, { once: true });
    req.on("connect", (res, socket, head) => {
      signal?.removeEventListener("abort", onAbort);
      // Trình nghe lỗi canh giữ: http gỡ hết trình nghe sau 'connect'; RST lúc này không được làm sập tiến trình.
      socket.on("error", () => undefined);
      // Thời gian chờ kết nối không được thành thời gian chờ RẢNH của đường hầm (AI có thể im lặng lâu).
      socket.setTimeout(0);
      if (res.statusCode !== 200) {
        socket.destroy();
        if (res.statusCode === 407) {
          const a = parseProxyAuthenticate(res.headers["proxy-authenticate"]);
          reject(new ProxyAuthNeeded(a.schemes, a.realm));
          return;
        }
        reject(new TakiError("PROCESS_FAILED", `netProxy:${res.statusCode}`, { retryable: true }));
        return;
      }
      if (signal?.aborted) {
        socket.destroy();
        reject(new TakiError("CANCELED"));
        return;
      }
      // Byte máy chủ đích gửi ngay sau "200" (đã nằm trong bộ đệm của trình phân tích HTTP) → trả lại socket.
      if (head?.length) socket.unshift(head);
      resolve(socket);
    });
    req.on("timeout", () => req.destroy(new TakiError("PROCESS_FAILED", "netProxyTimeout", { retryable: true })));
    req.on("error", (e) => {
      signal?.removeEventListener("abort", onAbort);
      reject(e instanceof TakiError ? e : new TakiError("PROCESS_FAILED", "netProxyConnect", { retryable: true, cause: e }));
    });
    if (signal?.aborted) onAbort();
    req.end();
  });
}

/**
 * Proxy đã TRẢ LỜI từ chối (CONNECT ≠ 200/407, SOCKS báo lỗi) → là quyết định chính sách: không lặng lẽ thử mục kế tiếp
 * (nhất là DIRECT). Chỉ lỗi vận chuyển (không kết nối được proxy, hết giờ, đứt, sai giao thức) mới được thử mục kế tiếp.
 */
const isProxyRefusal = (e: unknown) => e instanceof TakiError && /^net(Proxy|Socks):/.test(e.detail ?? "");

const throwIfAborted = (signal: AbortSignal | undefined) => {
  if (signal?.aborted) throw new TakiError("CANCELED");
};

/** Tạo hàm fetch (tương thích tối thiểu với WHATWG fetch: trả về `Response`) có ghim DNS và proxy. */
export function makeSecureFetch(opts: SecureFetchOptions = {}) {
  const lookup = opts.lookup ?? defaultLookup;
  const env = opts.env ?? process.env;
  const connectTimeout = opts.connectTimeoutMs ?? 15000;
  const resolveProxy: ResolveProxyFn = opts.resolveProxy ?? (async (u) => envProxyFor(new URL(u), env));
  // Bộ CA gộp (gốc Node + hệ điều hành + NODE_EXTRA_CA_CERTS + `ca` kiểm thử) → MỘT SecureContext dùng lại cho mọi yêu cầu
  // (không phân tích lại hàng trăm chứng chỉ mỗi lần). Kho hệ thống đọc lỗi/rỗng → thử lại sau 60 giây.
  let trustCache: { p: Promise<tls.SecureContext | undefined>; until: number } | null = null;
  const trust = (): Promise<tls.SecureContext | undefined> => {
    if (trustCache && Date.now() < trustCache.until) return trustCache.p;
    const wantSystem = opts.systemCa !== false;
    const entry = { p: Promise.resolve<tls.SecureContext | undefined>(undefined), until: Number.POSITIVE_INFINITY };
    if (wantSystem || opts.ca) {
      entry.p = buildTrust({ system: wantSystem ? opts.systemCa || undefined : async () => [], env, extra: opts.ca ? [opts.ca] : [] })
        .then(({ ca, systemOk }) => {
          if (wantSystem && !systemOk) entry.until = Date.now() + 60_000;
          return tls.createSecureContext({ ca });
        })
        .catch(() => {
          entry.until = Date.now() + 60_000;
          return opts.ca ? tls.createSecureContext({ ca: opts.ca }) : undefined;
        });
    }
    trustCache = entry;
    return entry.p;
  };

  /**
   * Chạy `attempt` với thông tin đăng nhập proxy; 407/SOCKS từ chối → xóa mục đã lưu (chỉ khi vẫn là mục bị từ chối), hỏi
   * người dùng (tối đa 2 lần). Kiểm hủy sau MỌI bước chờ. Lưu thông tin KHÔNG chờ (không giữ socket trần trong lúc ghi đĩa).
   */
  async function withProxyAuth<T extends net.Socket>(kind: "http" | "socks5" | "socks4", host: string, port: number, signal: AbortSignal | undefined, attempt: (c: ProxyCredentials | null) => Promise<T>): Promise<T> {
    const key = proxyKey(kind, host, port);
    const fromEnv = envProxyCredentials(env).get(key) ?? null;
    const store = opts.proxyAuth?.store;
    let creds: ProxyCredentials | null = fromEnv ?? (store ? await store.get(key).catch(() => null) : null);
    throwIfAborted(signal);
    let pendingSave: { remember: boolean } | null = null;
    for (let prompts = 0; ; ) {
      try {
        const r = await attempt(creds);
        if (signal?.aborted) {
          r.destroy();
          throw new TakiError("CANCELED");
        }
        if (pendingSave && creds && store) void store.set(key, creds, pendingSave.remember).catch(() => undefined);
        return r;
      } catch (e) {
        if (!(e instanceof ProxyAuthNeeded)) throw e;
        if (kind === "http" && e.schemes.length && !e.schemes.includes("basic")) {
          throw new TakiError("FEATURE_UNAVAILABLE", "netProxyAuthUnsupported", { retryable: false });
        }
        const rejected = creds;
        if (rejected && !fromEnv && store) await store.clear(key, rejected).catch(() => undefined);
        throwIfAborted(signal);
        const prompt = opts.proxyAuth?.prompt;
        if (fromEnv || !prompt || prompts >= 2) throw new TakiError("PERMISSION_DENIED", "netProxyAuth", { retryable: false });
        // Yêu cầu khác có thể vừa nhập thông tin mới (đã lưu) → thử thông tin đó trước khi hỏi.
        const fresh = store && !pendingSave ? await store.get(key).catch(() => null) : null;
        throwIfAborted(signal);
        if (fresh && !(rejected && fresh.user === rejected.user && fresh.pass === rejected.pass)) {
          creds = fresh;
          pendingSave = null;
          continue;
        }
        prompts++;
        const got = await prompt({ key, kind: kind === "http" ? "http" : "socks5", host, port, realm: e.realm, retry: !!rejected, canRemember: !!store?.canPersist(), signal });
        throwIfAborted(signal);
        if (!got) throw new TakiError("PERMISSION_DENIED", "netProxyAuthCanceled", { retryable: false });
        creds = { user: got.user, pass: got.pass };
        if (credsTooLong(creds)) throw new TakiError("PERMISSION_DENIED", "netProxyCredsTooLong", { retryable: false });
        pendingSave = { remember: got.remember };
      }
    }
  }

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
    const usable = choices.filter((c) => c.kind !== "unsupported") as Exclude<ProxyChoice, { kind: "unsupported" }>[];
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

  async function once(url: URL, hostname: string, port: number, choice: Exclude<ProxyChoice, { kind: "unsupported" }>, init: SecureFetchInit, allowPrivate: boolean): Promise<Response> {
    const https_ = url.protocol === "https:";
    // Proxy phân giải tên (CONNECT, SOCKS4a, SOCKS5 "h"): kiểm thử tại chỗ (mềm). Còn lại: ghim cứng.
    const remoteResolves = choice.kind === "proxy" || (choice.kind === "socks" && choice.remoteDns);
    const signal = init.signal;
    throwIfAborted(signal);
    const pinned = await pinAddress(hostname, allowPrivate, lookup, remoteResolves);
    throwIfAborted(signal);
    const secureContext = https_ ? await trust() : undefined;
    throwIfAborted(signal);
    const headers: Record<string, string> = { ...(init.headers ?? {}), host: url.host };
    const body = typeof init.body === "string" ? Buffer.from(init.body) : init.body ? Buffer.from(init.body) : undefined;
    if (body) headers["content-length"] = String(body.byteLength);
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
      ...(secureContext ? { secureContext } : {}),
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
        if (choice.kind === "proxy") {
          tunnel = await withProxyAuth("http", choice.host, choice.port, signal, (c) => openTunnel(choice, { host: hostname, port }, signal, connectTimeout, c));
        } else {
          // SOCKS: phân giải tại chỗ → gửi IP đã ghim (SOCKS4 chỉ IPv4), thử lần lượt từng địa chỉ; proxy phân giải → gửi tên máy.
          let addresses = [hostname];
          if (!choice.remoteDns) {
            addresses = pinned!.filter((a) => choice.version === 5 || a.family === 4).map((a) => a.address);
            if (!addresses.length) throw new TakiError("FEATURE_UNAVAILABLE", "netSocks4Ipv6");
          }
          const kind = choice.version === 5 ? "socks5" : "socks4";
          tunnel = await withProxyAuth(kind, choice.host, choice.port, signal, async (c) => {
            let last: unknown;
            for (const address of addresses) {
              try {
                return await socksConnect({ version: choice.version, proxy: choice, target: { address, port }, credentials: c, signal, timeoutMs: connectTimeout });
              } catch (e) {
                if (e instanceof SocksAuthError) throw new ProxyAuthNeeded([], undefined);
                last = e;
                // Chỉ lỗi riêng của ĐÍCH (mạng/máy không tới được, từ chối kết nối, TTL) mới thử địa chỉ kế tiếp.
                if (!(e instanceof TakiError && /^netSocks:(3|4|5|6|91)$/.test(e.detail ?? ""))) throw e;
              }
            }
            throw last;
          });
          tunnel.on("error", () => undefined); // canh giữ (xem openTunnel)
        }
      } catch (e) {
        // Lỗi dựng đường hầm: chưa gửi gì → được thử đường kế tiếp CHỈ khi là lỗi vận chuyển. Hủy, đăng nhập, chính sách tổ chức
        // và proxy trả lời từ chối → báo rõ, không âm thầm đổi đường (không đi thẳng khi proxy cấm).
        const noFallback = isProxyRefusal(e) || (e instanceof TakiError && (e.code === "CANCELED" || e.code === "PERMISSION_DENIED" || e.code === "FEATURE_UNAVAILABLE"));
        throw new NetPhaseError(e, !noFallback);
      }
      if (signal?.aborted || tunnel.destroyed || !tunnel.writable) {
        tunnel.destroy();
        if (signal?.aborted) throw new TakiError("CANCELED");
        throw new NetPhaseError(new TakiError("PROCESS_FAILED", "netProxyConnect", { retryable: true }), true);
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
              ...(secureContext ? { secureContext } : {}),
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
      if (init.signal?.aborted) onAbort();
      // Không đặt thời gian chờ rảnh ở đây: mô hình AI có thể im lặng lâu trước khi trả lời; người gọi tự hủy theo hạn của mình.
      req.on("error", (e) => {
        init.signal?.removeEventListener("abort", onAbort);
        if (e instanceof TakiError) return reject(e.code === "CANCELED" ? e : new NetPhaseError(e, !connected));
        // Lỗi chứng chỉ/TLS: báo rõ, không âm thầm đổi đường (không đi thẳng khi proxy bị từ chối vì chứng chỉ).
        const code = String((e as NodeJS.ErrnoException).code ?? "");
        if (/CERT|SELF_SIGNED|UNABLE_TO_VERIFY|ERR_TLS|HOSTNAME|IP_ADDRESS|ALTNAME|ERR_SSL/.test(code) || /altnames|certificate/i.test(e.message)) {
          return reject(new TakiError("PROCESS_FAILED", tlsDetail(code, e.message), { retryable: false, cause: e }));
        }
        reject(new NetPhaseError(new TakiError("PROCESS_FAILED", "netConnect", { retryable: true, cause: e }), !connected));
      });
      if (body) req.write(body);
      req.end();
    });
  }
}

/** Phân loại lỗi chứng chỉ để báo tiếng Việt rõ ràng. */
export function tlsDetail(code: string, message: string): string {
  if (/SELF_SIGNED|UNABLE_TO_GET_ISSUER|UNABLE_TO_VERIFY_LEAF|UNABLE_TO_VERIFY|CERT_UNTRUSTED|SELF_SIGNED_CERT_IN_CHAIN/.test(code)) return "netTlsUntrusted";
  if (/CERT_HAS_EXPIRED|CERT_NOT_YET_VALID/.test(code)) return "netTlsExpired";
  if (/HOSTNAME|ALTNAME|IP_ADDRESS/.test(code) || /altnames|does not match/i.test(message)) return "netTlsName";
  return "netTls";
}

