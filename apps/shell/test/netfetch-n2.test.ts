import { execFileSync } from "node:child_process";
import { existsSync, mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import http from "node:http";
import https from "node:https";
import net from "node:net";
import os from "node:os";
import path from "node:path";
import { afterAll, beforeAll, describe, expect, it } from "vitest";
import { envProxyCredentials, envProxyFor, makeSecureFetch, parseProxyList, type SecureFetchOptions } from "../src/main/netfetch";
import { dedupePrompt, ProxyCredStore, type ProxyPromptInfo, type SafeStorageLike } from "../src/main/proxyauth";
import { buildTrustStore, cachedSystemCAs, loadSystemCAs, resetSystemCaCache, splitPems, windowsPowerShellPath } from "../src/main/systemca";
import { socksConnect } from "../src/main/socks";
import { netErrorText } from "../src/shared/neterrors";

/**
 * N2: đăng nhập proxy (407 Basic, SOCKS5), SOCKS4/4a/5 và kho chứng chỉ hệ điều hành (giả lập bằng tiêm).
 * Mọi tên máy/người dùng đều hư cấu; máy chủ chạy trên 127.0.0.1.
 */

const PUBLIC = "93.184.216.34";
const lookupPublic: SecureFetchOptions["lookup"] = async () => [{ address: PUBLIC, family: 4 }];

let pkiDir = "";
let ca = ""; // CA "của công ty" (giả lập cài trong kho hệ điều hành)
let tlsServer: https.Server;
let tlsPort = 0;
let wrongNameServer: https.Server;
let wrongNamePort = 0;

let httpProxy: http.Server;
let httpProxyPort = 0;
let httpProxyAuths: (string | undefined)[] = [];
let ntlmProxy: http.Server;
let ntlmProxyPort = 0;

interface SocksLog {
  version: number;
  atyp?: number;
  address: string;
  port: number;
  user?: string;
}
let socksLog: SocksLog[] = [];
let socks5Open: net.Server;
let socks5OpenPort = 0;
let socks5Auth: net.Server;
let socks5AuthPort = 0;
let socks4: net.Server;
let socks4Port = 0;

function sh(args: string[], cwd: string) {
  execFileSync("openssl", args, { cwd, stdio: "ignore" });
}

/** CA riêng + chứng chỉ máy chủ ký bởi CA đó. */
function makePki(dir: string) {
  sh(["req", "-x509", "-newkey", "rsa:2048", "-nodes", "-keyout", "ca.key", "-out", "ca.pem", "-days", "3", "-subj", "/CN=Cong ty Hu cau Root CA", "-addext", "basicConstraints=critical,CA:TRUE", "-addext", "keyUsage=critical,keyCertSign,cRLSign"], dir);
  const leaf = (name: string, san: string) => {
    sh(["req", "-newkey", "rsa:2048", "-nodes", "-keyout", `${name}.key`, "-out", `${name}.csr`, "-subj", `/CN=${name}`], dir);
    writeFileSync(path.join(dir, `${name}.ext`), `subjectAltName=${san}\nbasicConstraints=CA:FALSE\nextendedKeyUsage=serverAuth\n`);
    sh(["x509", "-req", "-in", `${name}.csr`, "-CA", "ca.pem", "-CAkey", "ca.key", "-CAcreateserial", "-out", `${name}.pem`, "-days", "2", "-extfile", `${name}.ext`], dir);
    return { key: readFileSync(path.join(dir, `${name}.key`)), cert: readFileSync(path.join(dir, `${name}.pem`)) };
  };
  return { ca: readFileSync(path.join(dir, "ca.pem"), "utf8"), good: leaf("api", "DNS:api.vidu.example"), other: leaf("khac", "DNS:khac.vidu.example") };
}

const listen = (s: net.Server) => new Promise<number>((r) => s.listen(0, "127.0.0.1", () => r((s.address() as net.AddressInfo).port)));

/** Mọi đích của proxy giả đều trỏ về máy chủ TLS cục bộ (theo cổng đích). */
const upstream = (port: number) => net.connect(port, "127.0.0.1");

function readExact(sock: net.Socket) {
  let buf = Buffer.alloc(0);
  const waiters: { n: number; r: (b: Buffer) => void }[] = [];
  const pump = () => {
    while (waiters.length && buf.length >= waiters[0].n) {
      const w = waiters.shift()!;
      const out = buf.subarray(0, w.n);
      buf = buf.subarray(w.n);
      w.r(Buffer.from(out));
    }
  };
  const onData = (d: Buffer) => {
    buf = Buffer.concat([buf, d]);
    pump();
  };
  sock.on("data", onData);
  return {
    read: (n: number) =>
      new Promise<Buffer>((r) => {
        waiters.push({ n, r });
        pump();
      }),
    readUntilNul: async () => {
      const parts: number[] = [];
      for (;;) {
        const b = (await new Promise<Buffer>((r) => {
          waiters.push({ n: 1, r });
          pump();
        }))[0];
        if (b === 0) return Buffer.from(parts).toString("utf8");
        parts.push(b);
      }
    },
    detach: () => {
      sock.off("data", onData);
      return buf;
    },
  };
}

function socks5Server(requireAuth: { user: string; pass: string } | null) {
  return net.createServer(async (c) => {
    c.on("error", () => undefined);
    const r = readExact(c);
    const [, n] = await r.read(2);
    const methods = [...(await r.read(n))];
    let user: string | undefined;
    if (requireAuth) {
      if (!methods.includes(2)) return c.end(Buffer.from([5, 0xff]));
      c.write(Buffer.from([5, 2]));
      const [, ul] = await r.read(2);
      user = (await r.read(ul)).toString();
      const [pl] = await r.read(1);
      const pass = (await r.read(pl)).toString();
      const ok = user === requireAuth.user && pass === requireAuth.pass;
      c.write(Buffer.from([1, ok ? 0 : 1]));
      if (!ok) return c.end();
    } else c.write(Buffer.from([5, 0]));
    const [, , , atyp] = await r.read(4);
    let address: string;
    if (atyp === 1) address = [...(await r.read(4))].join(".");
    else if (atyp === 3) address = (await r.read((await r.read(1))[0])).toString();
    else address = (await r.read(16)).toString("hex");
    const port = (await r.read(2)).readUInt16BE(0);
    socksLog.push({ version: 5, atyp, address, port, user });
    const up = upstream(port);
    up.on("error", () => c.destroy());
    up.on("connect", () => {
      c.write(Buffer.from([5, 0, 0, 1, 127, 0, 0, 1, 0, 0]));
      const rest = r.detach();
      if (rest.length) up.write(rest);
      c.pipe(up).pipe(c);
    });
  });
}

function socks4Server() {
  return net.createServer(async (c) => {
    c.on("error", () => undefined);
    const r = readExact(c);
    const head = await r.read(8);
    const port = head.readUInt16BE(2);
    const ip = [...head.subarray(4, 8)];
    const user = await r.readUntilNul();
    const address = ip[0] === 0 && ip[1] === 0 && ip[2] === 0 && ip[3] !== 0 ? await r.readUntilNul() : ip.join(".");
    socksLog.push({ version: 4, address, port, user });
    const up = upstream(port);
    up.on("error", () => c.destroy());
    up.on("connect", () => {
      c.write(Buffer.from([0, 0x5a, 0, 0, 0, 0, 0, 0]));
      const rest = r.detach();
      if (rest.length) up.write(rest);
      c.pipe(up).pipe(c);
    });
  });
}

const GOOD = { user: "nguoidung.hucau", pass: "matkhau-hu-cau" };

beforeAll(async () => {
  const dir = mkdtempSync(path.join(os.tmpdir(), "taki-n2-"));
  const pki = makePki(dir);
  pkiDir = dir;
  ca = pki.ca;
  tlsServer = https.createServer({ key: pki.good.key, cert: pki.good.cert }, (_q, s) => s.end("xin chao"));
  tlsPort = await listen(tlsServer);
  wrongNameServer = https.createServer({ key: pki.other.key, cert: pki.other.cert }, (_q, s) => s.end("sai ten"));
  wrongNamePort = await listen(wrongNameServer);

  httpProxy = http.createServer((_q, s) => s.writeHead(405).end());
  httpProxy.on("connect", (req, socket, head) => {
    socket.on("error", () => undefined);
    const auth = req.headers["proxy-authorization"] as string | undefined;
    httpProxyAuths.push(auth);
    const expected = `Basic ${Buffer.from(`${GOOD.user}:${GOOD.pass}`).toString("base64")}`;
    if (auth !== expected) {
      socket.end('HTTP/1.1 407 Proxy Authentication Required\r\nProxy-Authenticate: Basic realm="Proxy Hu Cau"\r\nContent-Length: 0\r\n\r\n');
      return;
    }
    const up = upstream(Number(String(req.url).split(":").pop()));
    up.on("error", () => socket.destroy());
    up.on("connect", () => {
      socket.write("HTTP/1.1 200 Connection Established\r\n\r\n");
      up.write(head);
      up.pipe(socket).pipe(up);
    });
  });
  httpProxyPort = await listen(httpProxy);

  ntlmProxy = http.createServer((_q, s) => s.writeHead(405).end());
  ntlmProxy.on("connect", (_req, socket) => {
    socket.on("error", () => undefined);
    socket.end("HTTP/1.1 407 Proxy Authentication Required\r\nProxy-Authenticate: NTLM\r\nProxy-Authenticate: Negotiate\r\nContent-Length: 0\r\n\r\n");
  });
  ntlmProxyPort = await listen(ntlmProxy);

  socks5Open = socks5Server(null);
  socks5OpenPort = await listen(socks5Open);
  socks5Auth = socks5Server(GOOD);
  socks5AuthPort = await listen(socks5Auth);
  socks4 = socks4Server();
  socks4Port = await listen(socks4);
});

afterAll(() => {
  for (const s of [tlsServer, wrongNameServer, httpProxy, ntlmProxy, socks5Open, socks5Auth, socks4]) s?.close();
});

/** safeStorage giả: "mã hóa" bằng XOR để bản rõ không xuất hiện trong tệp. */
const fakeSafe = (backend = "gnome_libsecret"): SafeStorageLike => ({
  isEncryptionAvailable: () => true,
  encryptString: (s) => Buffer.from(Buffer.from(s, "utf8").map((b) => b ^ 0x5a)),
  decryptString: (b) => Buffer.from(b.map((x) => x ^ 0x5a)).toString("utf8"),
  getSelectedStorageBackend: () => backend,
});

function recordingPrompt(answers: ({ user: string; pass: string; remember: boolean } | null)[]) {
  const seen: ProxyPromptInfo[] = [];
  const fn = async (info: ProxyPromptInfo) => {
    seen.push(info);
    return answers.shift() ?? null;
  };
  return { seen, fn };
}

const url = (port = tlsPort) => `https://api.vidu.example:${port}/`;

describe("N2 — proxy HTTP 407 Basic", () => {
  it("hỏi một lần, thử lại, ghi nhớ (mã hóa) và lần sau không hỏi nữa", async () => {
    const file = path.join(mkdtempSync(path.join(os.tmpdir(), "taki-n2s-")), "proxy-auth.bin");
    const store = new ProxyCredStore(file, fakeSafe());
    const p = recordingPrompt([{ ...GOOD, remember: true }]);
    const f = makeSecureFetch({ lookup: lookupPublic, resolveProxy: async () => `PROXY 127.0.0.1:${httpProxyPort}`, systemCa: async () => [ca], proxyAuth: { store, prompt: p.fn } });
    httpProxyAuths = [];
    const r = await f(url());
    expect(await r.text()).toBe("xin chao");
    expect(p.seen).toHaveLength(1);
    expect(p.seen[0]).toMatchObject({ kind: "http", host: "127.0.0.1", port: httpProxyPort, realm: "Proxy Hu Cau", retry: false, canRemember: true });
    expect(httpProxyAuths[0]).toBeUndefined();
    expect(httpProxyAuths).toHaveLength(2);
    // Lưu chạy nền (không giữ đường hầm trong lúc ghi đĩa) → chờ tệp xuất hiện. Tệp không chứa mật khẩu dạng rõ.
    for (let i = 0; i < 100 && !existsSync(file); i++) await new Promise((r) => setTimeout(r, 10));
    const raw = readFileSync(file, "utf8");
    expect(raw).not.toContain(GOOD.pass);
    expect(raw).not.toContain(GOOD.user);
    // Phiên mới (khởi động lại ứng dụng): đọc từ kho, không hỏi.
    const p2 = recordingPrompt([]);
    const f2 = makeSecureFetch({ lookup: lookupPublic, resolveProxy: async () => `PROXY 127.0.0.1:${httpProxyPort}`, systemCa: async () => [ca], proxyAuth: { store: new ProxyCredStore(file, fakeSafe()), prompt: p2.fn } });
    expect((await f2(url())).status).toBe(200);
    expect(p2.seen).toHaveLength(0);
  });

  it("thông tin đã lưu bị từ chối → xóa khỏi kho, hỏi lại (báo sai), sai tiếp thì dừng với netProxyAuth", async () => {
    const file = path.join(mkdtempSync(path.join(os.tmpdir(), "taki-n2s-")), "proxy-auth.bin");
    const store = new ProxyCredStore(file, fakeSafe());
    const key = `http:127.0.0.1:${httpProxyPort}`;
    await store.set(key, { user: "cu", pass: "het-han" }, true);
    const p = recordingPrompt([
      { user: "sai", pass: "sai", remember: true },
      { user: "sai2", pass: "sai2", remember: true },
    ]);
    const f = makeSecureFetch({ lookup: lookupPublic, resolveProxy: async () => `PROXY 127.0.0.1:${httpProxyPort}`, systemCa: async () => [ca], proxyAuth: { store, prompt: p.fn } });
    await expect(f(url())).rejects.toMatchObject({ code: "PERMISSION_DENIED", detail: "netProxyAuth" });
    expect(p.seen.map((x) => x.retry)).toEqual([true, true]);
    expect(await new ProxyCredStore(file, fakeSafe()).get(key)).toBeNull();
    expect(await store.get(key)).toBeNull();
  });

  it("người dùng bấm Hủy → netProxyAuthCanceled; không có hộp thoại → netProxyAuth; không rơi sang DIRECT", async () => {
    const store = new ProxyCredStore(null, null);
    const f = makeSecureFetch({ lookup: lookupPublic, resolveProxy: async () => `PROXY 127.0.0.1:${httpProxyPort}; DIRECT`, systemCa: async () => [ca], proxyAuth: { store, prompt: async () => null } });
    await expect(f(url())).rejects.toMatchObject({ detail: "netProxyAuthCanceled" });
    const g = makeSecureFetch({ lookup: lookupPublic, resolveProxy: async () => `PROXY 127.0.0.1:${httpProxyPort}; DIRECT`, systemCa: async () => [ca] });
    await expect(g(url())).rejects.toMatchObject({ detail: "netProxyAuth" });
  });

  it("thông tin trong HTTPS_PROXY=http://user:pass@… dùng trực tiếp; sai thì không hỏi", async () => {
    const env = { HTTPS_PROXY: `http://${GOOD.user}:${encodeURIComponent(GOOD.pass)}@127.0.0.1:${httpProxyPort}` };
    expect(envProxyFor(new URL(url()), env)).toBe(`PROXY 127.0.0.1:${httpProxyPort}`);
    expect(envProxyCredentials(env).get(`http:127.0.0.1:${httpProxyPort}`)).toEqual(GOOD);
    const prompt = recordingPrompt([]);
    const f = makeSecureFetch({ lookup: lookupPublic, env, systemCa: async () => [ca], proxyAuth: { store: new ProxyCredStore(null, null), prompt: prompt.fn } });
    expect((await f(url())).status).toBe(200);
    const bad = { HTTPS_PROXY: `http://x:y@127.0.0.1:${httpProxyPort}` };
    const g = makeSecureFetch({ lookup: lookupPublic, env: bad, systemCa: async () => [ca], proxyAuth: { store: new ProxyCredStore(null, null), prompt: prompt.fn } });
    await expect(g(url())).rejects.toMatchObject({ detail: "netProxyAuth" });
    expect(prompt.seen).toHaveLength(0);
  });

  it("proxy chỉ nhận NTLM/Negotiate → netProxyAuthUnsupported, không hỏi mật khẩu", async () => {
    const p = recordingPrompt([{ ...GOOD, remember: false }]);
    const f = makeSecureFetch({ lookup: lookupPublic, resolveProxy: async () => `PROXY 127.0.0.1:${ntlmProxyPort}`, systemCa: async () => [ca], proxyAuth: { store: new ProxyCredStore(null, null), prompt: p.fn } });
    await expect(f(url())).rejects.toMatchObject({ detail: "netProxyAuthUnsupported" });
    expect(p.seen).toHaveLength(0);
    expect(netErrorText("netProxyAuthUnsupported")).toMatch(/NTLM/);
  });

  it("kho không có safeStorage thật (basic_text) → không ghi tệp, không hiện “Ghi nhớ”; dedupePrompt gộp lời hỏi trùng", async () => {
    const file = path.join(mkdtempSync(path.join(os.tmpdir(), "taki-n2s-")), "proxy-auth.bin");
    const store = new ProxyCredStore(file, fakeSafe("basic_text"));
    expect(store.canPersist()).toBe(false);
    await store.set("http:p:1", GOOD, true);
    expect(await store.get("http:p:1")).toEqual(GOOD); // chỉ trong bộ nhớ
    expect(() => readFileSync(file)).toThrow();
    let calls = 0;
    const d = dedupePrompt(async () => {
      calls++;
      await new Promise((r) => setTimeout(r, 20));
      return { ...GOOD, remember: false };
    });
    const info: ProxyPromptInfo = { key: "http:p:1", kind: "http", host: "p", port: 1, retry: false, canRemember: false };
    await Promise.all([d(info), d(info), d(info)]);
    expect(calls).toBe(1);
  });
});

describe("N2 — SOCKS4 / 4a / 5", () => {
  it("socks5h:// (proxy phân giải): gửi tên máy; DNS cục bộ hỏng vẫn đi được", async () => {
    socksLog = [];
    const f = makeSecureFetch({ lookup: async () => Promise.reject(Object.assign(new Error("ENOTFOUND"), { code: "ENOTFOUND" })), env: { ALL_PROXY: `socks5h://127.0.0.1:${socks5OpenPort}` }, systemCa: async () => [ca] });
    expect(await (await f(url())).text()).toBe("xin chao");
    expect(socksLog).toEqual([{ version: 5, atyp: 3, address: "api.vidu.example", port: tlsPort, user: undefined }]);
  });

  it("socks5:// (phân giải tại chỗ): gửi IP đã ghim; IP nội bộ bị chặn trước khi chạm proxy", async () => {
    socksLog = [];
    const f = makeSecureFetch({ lookup: lookupPublic, env: { ALL_PROXY: `socks5://127.0.0.1:${socks5OpenPort}` }, systemCa: async () => [ca] });
    expect((await f(url())).status).toBe(200);
    expect(socksLog).toEqual([{ version: 5, atyp: 1, address: PUBLIC, port: tlsPort, user: undefined }]);
    socksLog = [];
    const g = makeSecureFetch({ lookup: async () => [{ address: "10.0.0.5", family: 4 }], env: { ALL_PROXY: `socks5://127.0.0.1:${socks5OpenPort}` }, systemCa: async () => [ca] });
    await expect(g(url())).rejects.toMatchObject({ detail: "netPrivateAddress" });
    expect(socksLog).toHaveLength(0);
  });

  it("PAC “SOCKS5” (proxy phân giải) vẫn kiểm thử tại chỗ: tên trỏ về IP nội bộ → chặn", async () => {
    socksLog = [];
    const g = makeSecureFetch({ lookup: async () => [{ address: "192.168.1.9", family: 4 }], resolveProxy: async () => `SOCKS5 127.0.0.1:${socks5OpenPort}`, systemCa: async () => [ca] });
    await expect(g(url())).rejects.toMatchObject({ detail: "netPrivateAddress" });
    expect(socksLog).toHaveLength(0);
  });

  it("SOCKS5 tên/mật khẩu: hỏi, đúng thì đi; sai → xóa, hỏi lại có cờ retry", async () => {
    socksLog = [];
    const store = new ProxyCredStore(null, null);
    const p = recordingPrompt([{ user: "sai", pass: "sai", remember: false }, { ...GOOD, remember: false }]);
    const f = makeSecureFetch({ lookup: lookupPublic, resolveProxy: async () => `SOCKS5 127.0.0.1:${socks5AuthPort}`, systemCa: async () => [ca], proxyAuth: { store, prompt: p.fn } });
    expect(await (await f(url())).text()).toBe("xin chao");
    expect(p.seen.map((x) => [x.kind, x.retry])).toEqual([
      ["socks5", false],
      ["socks5", true],
    ]);
    expect(socksLog.at(-1)).toMatchObject({ user: GOOD.user, atyp: 3, address: "api.vidu.example" });
    expect(await store.get(`socks5:127.0.0.1:${socks5AuthPort}`)).toEqual(GOOD);
    // Không hộp thoại → báo lỗi đăng nhập rõ ràng.
    const g = makeSecureFetch({ lookup: lookupPublic, resolveProxy: async () => `SOCKS5 127.0.0.1:${socks5AuthPort}`, systemCa: async () => [ca] });
    await expect(g(url())).rejects.toMatchObject({ detail: "netProxyAuth" });
  });

  it("socks4a:// gửi tên máy; PAC “SOCKS” (SOCKS4) gửi IPv4 đã ghim", async () => {
    socksLog = [];
    const f = makeSecureFetch({ lookup: lookupPublic, env: { HTTPS_PROXY: `socks4a://127.0.0.1:${socks4Port}` }, systemCa: async () => [ca] });
    expect((await f(url())).status).toBe(200);
    const g = makeSecureFetch({ lookup: lookupPublic, resolveProxy: async () => `SOCKS 127.0.0.1:${socks4Port}`, systemCa: async () => [ca] });
    expect((await g(url())).status).toBe(200);
    expect(socksLog.map((x) => [x.version, x.address])).toEqual([
      [4, "api.vidu.example"],
      [4, PUBLIC],
    ]);
    const h = makeSecureFetch({ lookup: async () => [{ address: "2606:2800:220:1:248:1893:25c8:1946", family: 6 }], resolveProxy: async () => `SOCKS4 127.0.0.1:${socks4Port}`, systemCa: async () => [ca] });
    await expect(h(url())).rejects.toMatchObject({ detail: "netSocks4Ipv6" });
  });

  it("phân tích PAC/biến môi trường", () => {
    expect(parseProxyList("SOCKS5 s:1080; SOCKS4 t:1081; SOCKS u:1082; SOCKS4A v:1083; HTTPS w:443")).toEqual([
      { kind: "socks", version: 5, remoteDns: true, host: "s", port: 1080 },
      { kind: "socks", version: 4, remoteDns: false, host: "t", port: 1081 },
      { kind: "socks", version: 4, remoteDns: false, host: "u", port: 1082 },
      { kind: "socks", version: 4, remoteDns: true, host: "v", port: 1083 },
      { kind: "unsupported", raw: "HTTPS w:443" },
    ]);
    const t = new URL("https://x.vidu.example/");
    expect(envProxyFor(t, { ALL_PROXY: "socks5h://s.vidu.example" })).toBe("SOCKS5 s.vidu.example:1080");
    expect(envProxyFor(t, { ALL_PROXY: "socks4://s.vidu.example:9050" })).toBe("SOCKS4 s.vidu.example:9050");
    expect(envProxyFor(t, { HTTPS_PROXY: "https://p.vidu.example" })).toMatch(/^UNSUPPORTED/);
  });
});

describe("N2 — kho chứng chỉ hệ điều hành", () => {
  it("CA công ty chỉ có trong kho hệ điều hành: không có → netTlsUntrusted (tiếng Việt); có → kết nối được", async () => {
    const f = makeSecureFetch({ lookup: async () => [{ address: "127.0.0.1", family: 4 }], systemCa: async () => [], env: {} });
    const e = await f(url(), { allowPrivate: true }).catch((x) => x);
    expect(e).toMatchObject({ detail: "netTlsUntrusted" });
    expect(netErrorText(e.detail)).toMatch(/không được tin cậy/);
    const g = makeSecureFetch({ lookup: async () => [{ address: "127.0.0.1", family: 4 }], systemCa: async () => [ca], env: {} });
    expect(await (await g(url(), { allowPrivate: true })).text()).toBe("xin chao");
  });

  it("chứng chỉ hợp lệ nhưng sai tên miền → netTlsName", async () => {
    const g = makeSecureFetch({ lookup: async () => [{ address: "127.0.0.1", family: 4 }], systemCa: async () => [ca], env: {} });
    await expect(g(url(wrongNamePort), { allowPrivate: true })).rejects.toMatchObject({ detail: "netTlsName" });
  });

  it("NODE_EXTRA_CA_CERTS được cộng vào (vì truyền `ca` làm Node bỏ bộ mặc định)", async () => {
    const dir = mkdtempSync(path.join(os.tmpdir(), "taki-n2c-"));
    const extra = path.join(dir, "extra.pem");
    writeFileSync(extra, ca);
    const store = await buildTrustStore({ system: async () => [], env: { NODE_EXTRA_CA_CERTS: extra } });
    expect(store).toContain(splitPems(ca)[0]);
    expect(store.length).toBeGreaterThan(100); // còn bộ gốc của Node
    const g = makeSecureFetch({ lookup: async () => [{ address: "127.0.0.1", family: 4 }], systemCa: async () => [], env: { NODE_EXTRA_CA_CERTS: extra } });
    expect((await g(url(), { allowPrivate: true })).status).toBe(200);
  });

  it("đọc kho theo nền tảng (tiêm lệnh/tệp): Windows PowerShell, macOS security, Linux gói CA; bỏ rác/hết hạn/trùng", async () => {
    const pem = splitPems(ca)[0];
    const b64 = pem.replace(/-----[A-Z ]+-----|\s/g, "");
    const calls: string[] = [];
    const run = async (cmd: string, args: string[]) => {
      calls.push(`${cmd} ${args.at(-1)}`);
      return cmd.includes("powershell") ? `${b64}\r\n${b64}\r\nrac\r\n` : `${pem}\n-----BEGIN CERTIFICATE-----\nhong\n-----END CERTIFICATE-----\n`;
    };
    const noRead = async () => Promise.reject(new Error("ENOENT"));
    expect(await loadSystemCAs("win32", run, noRead, {})).toEqual([pem]);
    expect(calls[0]).toMatch(/Cert:\\LocalMachine\\Root/);
    expect(await loadSystemCAs("darwin", run, noRead, {})).toEqual([pem]);
    expect(calls.some((c) => c.includes("SystemRootCertificates.keychain"))).toBe(true);
    const files: Record<string, string> = { "/etc/pki/tls/certs/ca-bundle.crt": `${pem}\n${pem}` };
    expect(await loadSystemCAs("linux", run, async (p) => files[p] ?? Promise.reject(new Error("ENOENT")), {})).toEqual([pem]);
    expect(splitPems(pem, Date.now() + 365 * 86400_000)).toEqual([]); // hết hạn → bỏ
  });
});

/* ───────────── Hồi quy rà soát 4 (review4-net) ───────────── */

const nullStore = () => ({ get: async () => null, set: async () => undefined, clear: async () => undefined, canPersist: () => false });

/** Bắt lỗi không xử lý (uncaughtException) trong lúc chạy `fn`. */
async function catchUncaught(fn: () => Promise<unknown>) {
  const uncaught: unknown[] = [];
  const h = (e: unknown) => uncaught.push(e);
  const saved = process.listeners("uncaughtException");
  process.removeAllListeners("uncaughtException");
  process.on("uncaughtException", h);
  let outcome: string;
  try {
    await Promise.race([fn(), new Promise((_, rej) => setTimeout(() => rej(new Error("HUNG")), 4000))]);
    outcome = "resolved";
  } catch (e) {
    outcome = (e as { detail?: string; message: string }).detail ?? (e as Error).message;
  }
  await new Promise((r) => setTimeout(r, 150));
  process.removeListener("uncaughtException", h);
  saved.forEach((l) => process.on("uncaughtException", l));
  return { uncaught, outcome };
}

/** Máy chủ đếm yêu cầu tới đích (qua proxy) — dùng chung máy chủ TLS bằng cách bọc proxy. */
async function countingConnectProxy(onConnect: (sock: net.Socket, head: Buffer, auth?: string) => void) {
  const p = http.createServer((_q, s) => s.writeHead(405).end());
  p.on("connect", (req, sock, head) => {
    sock.on("error", () => undefined);
    onConnect(sock, head, req.headers["proxy-authorization"] as string | undefined);
  });
  return { server: p, port: await listen(p) };
}

function tunnelTo(sock: net.Socket, port: number, onHit?: () => void) {
  const up = upstream(port);
  up.on("error", () => sock.destroy());
  up.on("connect", () => {
    sock.write("HTTP/1.1 200 Connection Established\r\n\r\n");
    onHit?.();
    up.pipe(sock).pipe(up);
  });
}

describe("N2 — hồi quy rà soát 4", () => {
  it("A: hủy trong lúc hộp thoại proxy đang mở → CANCELED, yêu cầu KHÔNG được gửi; hộp thoại nhận signal", async () => {
    let tunnels = 0;
    const px = await countingConnectProxy((sock, _h, auth) => (auth ? tunnelTo(sock, tlsPort, () => tunnels++) : sock.end('HTTP/1.1 407 X\r\nProxy-Authenticate: Basic realm="r"\r\nContent-Length: 0\r\n\r\n')));
    const ctrl = new AbortController();
    let sawSignal: AbortSignal | undefined;
    const f = makeSecureFetch({
      lookup: lookupPublic,
      systemCa: async () => [ca],
      resolveProxy: async () => `PROXY 127.0.0.1:${px.port}`,
      proxyAuth: {
        store: nullStore(),
        prompt: async (info) => {
          sawSignal = info.signal;
          ctrl.abort();
          return { ...GOOD, remember: false };
        },
      },
    });
    await expect(f(url(), { method: "POST", body: "NOI DUNG AI", signal: ctrl.signal })).rejects.toMatchObject({ code: "CANCELED" });
    expect(sawSignal?.aborted).toBe(true);
    expect(tunnels).toBe(0);
    px.server.close();
  });

  it("A2: hủy trong lúc phân giải DNS / đọc kho CA → CANCELED, không kết nối", async () => {
    let hits = 0;
    const ctrl = new AbortController();
    const f = makeSecureFetch({ lookup: async () => (ctrl.abort(), [{ address: "127.0.0.1", family: 4 }]), systemCa: async () => [ca], env: {} });
    const onReq = () => hits++;
    tlsServer.on("request", onReq);
    await expect(f(url(), { signal: ctrl.signal, allowPrivate: true })).rejects.toMatchObject({ code: "CANCELED" });
    const c2 = new AbortController();
    const g = makeSecureFetch({ lookup: async () => [{ address: "127.0.0.1", family: 4 }], systemCa: async () => (c2.abort(), [ca]), env: {} });
    await expect(g(url(), { signal: c2.signal, allowPrivate: true })).rejects.toMatchObject({ code: "CANCELED" });
    await new Promise((r) => setTimeout(r, 50));
    tlsServer.off("request", onReq);
    expect(hits).toBe(0);
  });

  it("B: SOCKS5 bị RST ngay sau khi đăng nhập xong, trong lúc đang lưu thông tin → không lỗi không xử lý, không treo", async () => {
    const s = net.createServer((c) => {
      c.on("error", () => undefined);
      const r = readExact(c);
      void (async () => {
        const [, n] = await r.read(2);
        await r.read(n);
        c.write(Buffer.from([5, 2]));
        const [, ul] = await r.read(2);
        await r.read(ul);
        await r.read((await r.read(1))[0]);
        c.write(Buffer.from([1, 0]));
        await r.read(4);
        await r.read(4 + 2);
        c.write(Buffer.from([5, 0, 0, 1, 0, 0, 0, 0, 0, 0]));
        setTimeout(() => c.resetAndDestroy(), 30);
      })().catch(() => c.destroy());
    });
    const sp = await listen(s);
    const res = await catchUncaught(() =>
      makeSecureFetch({
        lookup: lookupPublic,
        systemCa: async () => [ca],
        resolveProxy: async () => `SOCKS5-LOCAL 127.0.0.1:${sp}`,
        proxyAuth: { store: { ...nullStore(), set: () => new Promise((r) => setTimeout(r, 200)), canPersist: () => true }, prompt: async () => ({ ...GOOD, remember: true }) },
      })("https://api.vidu.example:443/x"),
    );
    expect(res.uncaught).toEqual([]);
    expect(res.outcome).not.toBe("HUNG");
    s.close();
  });

  it("B2: CONNECT bị RST sau 200 trong lúc đang lưu thông tin → không lỗi không xử lý, không treo", async () => {
    const px = await countingConnectProxy((sock, _h, auth) => {
      if (!auth) return void sock.end('HTTP/1.1 407 X\r\nProxy-Authenticate: Basic realm="r"\r\nContent-Length: 0\r\n\r\n');
      sock.write("HTTP/1.1 200 OK\r\n\r\n");
      setTimeout(() => sock.resetAndDestroy(), 30);
    });
    const res = await catchUncaught(() =>
      makeSecureFetch({
        lookup: lookupPublic,
        systemCa: async () => [ca],
        resolveProxy: async () => `PROXY 127.0.0.1:${px.port}`,
        proxyAuth: { store: { ...nullStore(), set: () => new Promise((r) => setTimeout(r, 200)), canPersist: () => true }, prompt: async () => ({ ...GOOD, remember: true }) },
      })("https://api.vidu.example:443/x"),
    );
    expect(res.uncaught).toEqual([]);
    expect(res.outcome).not.toBe("HUNG");
    px.server.close();
  });

  it("E: proxy từ chối theo chính sách (CONNECT 403, SOCKS5 REP 2) → báo lỗi, KHÔNG rơi sang DIRECT", async () => {
    let hits = 0;
    const onReq = () => hits++;
    tlsServer.on("request", onReq);
    const px = await countingConnectProxy((sock) => sock.end("HTTP/1.1 403 Forbidden\r\nContent-Length: 0\r\n\r\n"));
    const s5 = net.createServer((c) => {
      c.on("error", () => undefined);
      let st = 0;
      c.on("data", () => (st++ === 0 ? c.write(Buffer.from([5, 0])) : c.end(Buffer.from([5, 2, 0, 1, 0, 0, 0, 0, 0, 0]))));
    });
    const sp = await listen(s5);
    const mk = (pac: string) => makeSecureFetch({ lookup: async () => [{ address: "127.0.0.1", family: 4 }], systemCa: async () => [ca], resolveProxy: async () => pac });
    await expect(mk(`PROXY 127.0.0.1:${px.port}; DIRECT`)(url(), { allowPrivate: true })).rejects.toMatchObject({ detail: "netProxy:403" });
    await expect(mk(`SOCKS5 127.0.0.1:${sp}; DIRECT`)(url(), { allowPrivate: true })).rejects.toMatchObject({ detail: "netSocks:2" });
    // Proxy không kết nối được (lỗi vận chuyển) → vẫn được thử mục kế tiếp.
    expect((await mk(`PROXY 127.0.0.1:1; DIRECT`)(url(), { allowPrivate: true })).status).toBe(200);
    expect(hits).toBe(1);
    expect(netErrorText("netProxy:403")).toMatch(/chính sách/);
    tlsServer.off("request", onReq);
    px.server.close();
    s5.close();
  });

  it("5: thông tin cũ bị từ chối không xóa thông tin MỚI (so sánh rồi xóa); yêu cầu khác vừa nhập → dùng luôn, không hỏi", async () => {
    const store = new ProxyCredStore(null, null);
    const key = "http:p:1";
    await store.set(key, GOOD, false);
    await store.clear(key, { user: "cu", pass: "cu" });
    expect(await store.get(key)).toEqual(GOOD);
    await store.clear(key, GOOD);
    expect(await store.get(key)).toBeNull();
    // Luồng thật: yêu cầu cũ dùng thông tin sai; trong lúc đó kho đã có thông tin đúng → thử lại bằng thông tin đúng, không hỏi.
    const s2 = new ProxyCredStore(null, null);
    const pk = `http:127.0.0.1:${httpProxyPort}`;
    let gets = 0;
    const racing = {
      get: async (k: string) => (gets++ === 0 ? { user: "cu", pass: "cu" } : s2.get(k)),
      set: (k: string, c: { user: string; pass: string }, r: boolean) => s2.set(k, c, r),
      clear: (k: string, e?: { user: string; pass: string }) => s2.clear(k, e),
      canPersist: () => false,
    };
    await s2.set(pk, GOOD, false);
    const p = recordingPrompt([]);
    const f = makeSecureFetch({ lookup: lookupPublic, resolveProxy: async () => `PROXY 127.0.0.1:${httpProxyPort}`, systemCa: async () => [ca], proxyAuth: { store: racing, prompt: p.fn } });
    expect((await f(url())).status).toBe(200);
    expect(p.seen).toHaveLength(0);
    expect(await s2.get(pk)).toEqual(GOOD);
  });

  it("F: nhiều set() đồng thời → tệp JSON hợp lệ, giữ đủ mọi mục", async () => {
    const file = path.join(mkdtempSync(path.join(os.tmpdir(), "taki-n2f-")), "proxy-auth.bin");
    const st = new ProxyCredStore(file, fakeSafe());
    const res = await Promise.allSettled(Array.from({ length: 30 }, (_, i) => st.set(`http:p${i}:1`, { user: `u${i}`, pass: "x".repeat(i * 50) }, true)));
    expect(res.every((r) => r.status === "fulfilled")).toBe(true);
    const st2 = new ProxyCredStore(file, fakeSafe());
    for (let i = 0; i < 30; i++) expect(await st2.get(`http:p${i}:1`)).toMatchObject({ user: `u${i}` });
  });

  it("D: thời gian chờ kết nối proxy không thành thời gian chờ rảnh của đường hầm", async () => {
    const slow = https.createServer({ key: readFileSync(path.join(pkiDir, "api.key")), cert: readFileSync(path.join(pkiDir, "api.pem")) }, (_q, s) => setTimeout(() => s.end("cham"), 900));
    const sp = await listen(slow);
    const store = new ProxyCredStore(null, null);
    await store.set(`http:127.0.0.1:${httpProxyPort}`, GOOD, false);
    const f = makeSecureFetch({ lookup: lookupPublic, connectTimeoutMs: 300, resolveProxy: async () => `PROXY 127.0.0.1:${httpProxyPort}`, systemCa: async () => [ca], proxyAuth: { store } });
    expect(await (await f(url(sp))).text()).toBe("cham");
    slow.close();
  });

  it("thông tin > 255 byte: báo netProxyCredsTooLong TRƯỚC khi gửi; RFC1929 sai phiên bản → lỗi giao thức; bộ đệm có trần", async () => {
    socksLog = [];
    const long = { user: "đ".repeat(130), pass: "x", remember: false }; // 260 byte
    const f = makeSecureFetch({ lookup: lookupPublic, resolveProxy: async () => `SOCKS5 127.0.0.1:${socks5AuthPort}`, systemCa: async () => [ca], proxyAuth: { store: nullStore(), prompt: async () => long } });
    await expect(f(url())).rejects.toMatchObject({ detail: "netProxyCredsTooLong" });
    expect(socksLog).toHaveLength(0);
    await expect(socksConnect({ version: 5, proxy: { host: "127.0.0.1", port: socks5AuthPort }, target: { address: "a.vidu.example", port: 443 }, credentials: { user: "x".repeat(256), pass: "" }, timeoutMs: 2000 })).rejects.toMatchObject({ detail: "netProxyCredsTooLong" });
    const badVer = net.createServer((c) => {
      c.on("error", () => undefined);
      let st = 0;
      c.on("data", () => (st++ === 0 ? c.write(Buffer.from([5, 2])) : c.write(Buffer.from([5, 0]))));
    });
    const bp = await listen(badVer);
    await expect(socksConnect({ version: 5, proxy: { host: "127.0.0.1", port: bp }, target: { address: "a.vidu.example", port: 443 }, credentials: GOOD, timeoutMs: 2000 })).rejects.toMatchObject({ detail: "netProxyProtocol" });
    const flood = net.createServer((c) => {
      c.on("error", () => undefined);
      c.once("data", () => c.write(Buffer.alloc(70 * 1024, 7)));
    });
    const fp = await listen(flood);
    await expect(socksConnect({ version: 4, proxy: { host: "127.0.0.1", port: fp }, target: { address: "a.vidu.example", port: 443 }, timeoutMs: 2000 })).rejects.toMatchObject({ detail: expect.stringMatching(/netProxyProtocol|netSocks/) });
    badVer.close();
    flood.close();
  });

  it("SOCKS5 tại chỗ: thử lần lượt mọi địa chỉ đã ghim khi proxy báo đích không tới được", async () => {
    const seen: string[] = [];
    const s = net.createServer((c) => {
      c.on("error", () => undefined);
      const r = readExact(c);
      void (async () => {
        const [, n] = await r.read(2);
        await r.read(n);
        c.write(Buffer.from([5, 0]));
        await r.read(4);
        const ip = [...(await r.read(4))].join(".");
        const port = (await r.read(2)).readUInt16BE(0);
        seen.push(ip);
        if (ip === "203.0.113.10") return void c.end(Buffer.from([5, 4, 0, 1, 0, 0, 0, 0, 0, 0]));
        const up = upstream(port);
        up.on("connect", () => {
          c.write(Buffer.from([5, 0, 0, 1, 0, 0, 0, 0, 0, 0]));
          c.pipe(up).pipe(c);
        });
      })().catch(() => c.destroy());
    });
    const sp = await listen(s);
    const f = makeSecureFetch({
      lookup: async () => [
        { address: "203.0.113.10", family: 4 },
        { address: PUBLIC, family: 4 },
      ],
      env: { ALL_PROXY: `socks5://127.0.0.1:${sp}` },
      systemCa: async () => [ca],
    });
    expect((await f(url())).status).toBe(200);
    expect(seen).toEqual(["203.0.113.10", PUBLIC]);
    s.close();
  });

  it("dedupePrompt: hộp thoại treo → hết giờ trả null; người chờ hủy không bị kẹt sau hàng đợi; hộp thoại đóng khi mọi người chờ hủy", async () => {
    let sigs: AbortSignal[] = [];
    const hang = dedupePrompt((info) => {
      sigs.push(info.signal!);
      return new Promise(() => undefined);
    }, 100);
    const base: ProxyPromptInfo = { key: "http:a:1", kind: "http", host: "a", port: 1, retry: false, canRemember: false };
    expect(await hang(base)).toBeNull();
    expect(sigs[0].aborted).toBe(true);
    // Hàng đợi: lời hỏi thứ nhất treo (hạn dài); lời hỏi khác khóa bị hủy → trả ngay.
    sigs = [];
    const d = dedupePrompt((info) => {
      sigs.push(info.signal!);
      return new Promise(() => undefined);
    }, 60_000);
    const c1 = new AbortController();
    const c2 = new AbortController();
    const first = d({ ...base, signal: c1.signal });
    const other = d({ ...base, key: "http:b:1", signal: c2.signal });
    c2.abort();
    expect(await other).toBeNull();
    // Hai người chờ cùng khóa: một người hủy → hộp thoại vẫn mở; cả hai hủy → đóng.
    const c3 = new AbortController();
    const joined = d({ ...base, signal: c3.signal });
    c1.abort();
    expect(await first).toBeNull();
    expect(sigs[0].aborted).toBe(false);
    c3.abort();
    expect(await joined).toBeNull();
    expect(sigs[0].aborted).toBe(true);
  });

  it("systemca: đường dẫn PowerShell tuyệt đối đã kiểm; macOS không đọc keychain đăng nhập; kho rỗng không bị nhớ mãi", async () => {
    expect(windowsPowerShellPath({ SystemRoot: "D:\\Windows" })).toBe("D:\\Windows\\System32\\WindowsPowerShell\\v1.0\\powershell.exe");
    expect(windowsPowerShellPath({ SystemRoot: "..\\evil" })).toBe("C:\\Windows\\System32\\WindowsPowerShell\\v1.0\\powershell.exe");
    expect(windowsPowerShellPath({ SystemRoot: "C:\\x;y" })).toMatch(/^C:\\Windows\\/);
    expect(windowsPowerShellPath({})).toMatch(/^C:\\Windows\\System32\\/);
    const calls: string[][] = [];
    const run = async (cmd: string, args: string[]) => (calls.push([cmd, ...args]), "");
    await loadSystemCAs("win32", run, async () => "", { SystemRoot: "E:\\Win" });
    expect(calls[0][0]).toBe("E:\\Win\\System32\\WindowsPowerShell\\v1.0\\powershell.exe");
    calls.length = 0;
    await loadSystemCAs("darwin", run, async () => "", {});
    expect(calls.map((c) => c.at(-1))).toEqual(["/System/Library/Keychains/SystemRootCertificates.keychain", "/Library/Keychains/System.keychain"]);
    resetSystemCaCache();
    let n = 0;
    const load = async () => (n++ === 0 ? [] : [ca]);
    expect(await cachedSystemCAs(1000, load)).toEqual([]);
    await new Promise((r) => setTimeout(r, 0));
    expect(await cachedSystemCAs(Date.now() + 61_000, load)).toEqual([ca]);
    expect(await cachedSystemCAs(Date.now() + 10 ** 9, load)).toEqual([ca]); // thành công → nhớ
    expect(n).toBe(2);
    resetSystemCaCache();
  });
});
