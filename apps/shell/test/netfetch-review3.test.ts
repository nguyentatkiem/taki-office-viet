import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync } from "node:fs";
import http from "node:http";
import https from "node:https";
import net from "node:net";
import os from "node:os";
import path from "node:path";
import { afterAll, beforeAll, describe, expect, it } from "vitest";
import { makeSecureFetch, noProxyMatches, envProxyFor } from "../src/main/netfetch";
import { isPrivateHost } from "../src/main/catalog-core";

let ipCertServer: https.Server; // cert SAN = IP:127.0.0.1 only
let ipPort = 0;
let ipCa = "";
let flaky: https.Server; // cert SAN = DNS:api.vidu.example; first request reset, later 200
let flakyPort = 0;
let flakyCa = "";
let bodies: string[] = [];
let proxy: net.Server;
let proxyPort = 0;
let plain: http.Server;
let plainPort = 0;

function cert(dir: string, san: string, cn: string) {
  execFileSync("openssl", ["req", "-x509", "-newkey", "rsa:2048", "-nodes", "-keyout", path.join(dir, "k.pem"), "-out", path.join(dir, "c.pem"), "-days", "2", "-subj", `/CN=${cn}`, "-addext", `subjectAltName=${san}`], { stdio: "ignore" });
  return { key: readFileSync(path.join(dir, "k.pem")), cert: readFileSync(path.join(dir, "c.pem"), "utf8") };
}

beforeAll(async () => {
  const d1 = mkdtempSync(path.join(os.tmpdir(), "zz3a-"));
  const c1 = cert(d1, "DNS:localhost", "localhost");
  ipCa = c1.cert;
  ipCertServer = https.createServer({ key: c1.key, cert: c1.cert }, (_q, s) => s.end("impersonated"));
  await new Promise<void>((r) => ipCertServer.listen(0, "127.0.0.1", r));
  ipPort = (ipCertServer.address() as net.AddressInfo).port;

  const d2 = mkdtempSync(path.join(os.tmpdir(), "zz3b-"));
  const c2 = cert(d2, "DNS:api.vidu.example", "api.vidu.example");
  flakyCa = c2.cert;
  let n = 0;
  flaky = https.createServer({ key: c2.key, cert: c2.cert }, (q, s) => {
    let b = "";
    q.on("data", (c) => (b += c));
    q.on("end", () => {
      bodies.push(b);
      if (n++ === 0) q.socket.destroy();
      else s.end("ok");
    });
  });
  await new Promise<void>((r) => flaky.listen(0, "127.0.0.1", r));
  flakyPort = (flaky.address() as net.AddressInfo).port;

  // proxy: tunnels any CONNECT target to the port encoded in the request (always to 127.0.0.1)
  proxy = http.createServer((_q, s) => s.writeHead(405).end());
  (proxy as http.Server).on("connect", (req, socket, head) => {
    const port = Number(String(req.url).split(":").pop());
    const up = net.connect(port === 443 ? ipPort : port, "127.0.0.1", () => {
      socket.write("HTTP/1.1 200 Connection Established\r\n\r\n");
      up.write(head);
      up.pipe(socket);
      socket.pipe(up);
    });
    up.on("error", () => socket.destroy());
  });
  await new Promise<void>((r) => proxy.listen(0, "127.0.0.1", r));
  proxyPort = (proxy.address() as net.AddressInfo).port;

  plain = http.createServer((_q, s) => s.end("plain-ok"));
  await new Promise<void>((r) => plain.listen(0, "127.0.0.1", r));
  plainPort = (plain.address() as net.AddressInfo).port;
});
afterAll(() => {
  ipCertServer?.close();
  flaky?.close();
  proxy?.close();
  plain?.close();
});

describe("netfetch — hồi quy rà soát lượt 3", () => {
  it("đích là IP qua đường hầm proxy: chứng chỉ phải khớp IP đích (không kiểm theo 'localhost')", async () => {
    const f = makeSecureFetch({ resolveProxy: async () => `PROXY 127.0.0.1:${proxyPort}`, ca: ipCa });
    // cert is for IP 127.0.0.1 (the proxy's address) — NOT for 93.184.216.34. Must be rejected.
    let out: string;
    try {
      const r = await f(`https://93.184.216.34/`);
      out = `ACCEPTED: ${await r.text()}`;
    } catch (e) {
      out = `REJECTED: ${(e as Error).message} ${(e as { cause?: Error }).cause?.message ?? ""}`;
    }
    expect(out.startsWith("REJECTED")).toBe(true);
  });

  it("thử lần lượt mọi địa chỉ đã kiểm (không chỉ địa chỉ đầu)", async () => {
    const f = makeSecureFetch({ lookup: async () => [{ address: "127.0.0.2", family: 4 }, { address: "127.0.0.1", family: 4 }] });
    const plainServerOnlyOn127001 = await (async () => {
      try {
        const r = await f(`http://multi.vidu.example:${plainPort}/`, { allowPrivate: true });
        return `OK ${r.status}`;
      } catch (e) {
        return `FAIL ${(e as { detail?: string }).detail}`;
      }
    })();
    expect(plainServerOnlyOn127001).toBe("OK 200");
  });

  it("isPrivateHost nhận NAT64 / IPv4-compatible / 6to4 / SIIT / đa hướng / site-local / ISATAP; IPv6 công cộng vẫn công cộng", () => {
    const cases = ["64:ff9b::a9fe:a9fe", "64:ff9b::7f00:1", "::7f00:1", "::a00:1", "2002:a00:1::1", "2002:7f00:1::", "::ffff:0:7f00:1", "ff02::1", "fec0::1", "2001::5efe:7f00:1"];
    const res = Object.fromEntries(cases.map((c) => [c, isPrivateHost(c)]));
    expect(Object.values(res).every((v) => v === true)).toBe(true);
    for (const pub of ["2606:4700::1111", "64:ff9b::808:808", "2002:808:808::1", "2a00:1450:4009::200e"]) expect(isPrivateHost(pub)).toBe(false);
  });

  it("AAAA NAT64 trỏ 169.254.169.254 bị chặn ở bước ghim", async () => {
    const f = makeSecureFetch({ lookup: async () => [{ address: "64:ff9b::a9fe:a9fe", family: 6 }], connectTimeoutMs: 500 });
    const ac = new AbortController();
    setTimeout(() => ac.abort(), 300);
    const e = await f("https://rebind.vidu.example/", { signal: ac.signal }).catch((x) => x);
    expect(e?.detail).toBe("netPrivateAddress");
  });

  it("NO_PROXY tên miền trần gồm cả tên con; CIDR; proxy https:// → báo không hỗ trợ (không đi thẳng); socks5 và có mật khẩu → hỗ trợ (N2)", async () => {
    expect(noProxyMatches(new URL("https://api.corp.example/"), "corp.example")).toBe(true);
    expect(noProxyMatches(new URL("https://notcorp.example/"), "corp.example")).toBe(false);
    expect(envProxyFor(new URL("https://x.example/"), { HTTPS_PROXY: "https://proxy.corp.example:3128" })).toMatch(/^UNSUPPORTED/);
    expect(envProxyFor(new URL("https://x.example/"), { HTTPS_PROXY: "socks5://p:1080" })).toBe("SOCKS5-LOCAL p:1080");
    expect(envProxyFor(new URL("https://x.example/"), { HTTPS_PROXY: "http://u:p@proxy:3128" })).toBe("PROXY proxy:3128");
    expect(noProxyMatches(new URL("https://203.0.113.5/"), "203.0.113.0/24")).toBe(true);
    expect(noProxyMatches(new URL("https://203.0.114.5/"), "203.0.113.0/24")).toBe(false);
    expect(noProxyMatches(new URL("https://[fd00::5]/"), "fd00::/8")).toBe(true);
    const f = makeSecureFetch({ lookup: async () => [{ address: "93.184.216.34", family: 4 }], env: { HTTPS_PROXY: "https://proxy.corp.example:3128" } });
    await expect(f("https://x.vidu.example/")).rejects.toMatchObject({ detail: "netProxyUnsupported" });
  });

  it("không gửi lại POST sang lựa chọn PAC kế tiếp khi yêu cầu đã được gửi", async () => {
    bodies = [];
    const f = makeSecureFetch({ lookup: async () => [{ address: "127.0.0.1", family: 4 }], resolveProxy: async () => `PROXY 127.0.0.1:${proxyPort}; DIRECT`, ca: flakyCa });
    const e = await f(`https://api.vidu.example:${flakyPort}/v1/messages`, { method: "POST", body: "SECRET-DOC-CONTENT", allowPrivate: true }).catch((x) => x);
    expect(e).toMatchObject({ detail: "netConnect" });
    expect(bodies.length).toBe(1);
  });
});

describe("trần kích thước phản hồi (S5)", () => {
  it("thân phản hồi vượt maxResponseBytes → đọc thân báo lỗi, không nuốt hết bộ nhớ", async () => {
    const big = http.createServer((_q, s) => {
      s.writeHead(200, { "content-type": "application/json" }); // không khai Content-Length (chunked)
      const chunk = Buffer.alloc(64 * 1024, 120);
      let i = 0;
      const tick = () => {
        if (i++ > 64 || s.destroyed) return s.end();
        s.write(chunk, tick);
      };
      tick();
    });
    await new Promise<void>((r) => big.listen(0, "127.0.0.1", r));
    const port = (big.address() as net.AddressInfo).port;
    try {
      const f = makeSecureFetch({ maxResponseBytes: 256 * 1024, env: {} });
      const res = await f(`http://127.0.0.1:${port}/x`, { method: "GET", allowPrivate: true });
      await expect(res.text()).rejects.toBeTruthy();
      // Không giới hạn → đọc đủ (đối chứng: lỗi ở trên là do trần, không do máy chủ).
      const all = await (await makeSecureFetch({ env: {} })(`http://127.0.0.1:${port}/x`, { method: "GET", allowPrivate: true })).text();
      expect(all.length).toBeGreaterThan(256 * 1024);
    } finally {
      big.close();
    }
  });
});
