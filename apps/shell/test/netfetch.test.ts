import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync } from "node:fs";
import http from "node:http";
import https from "node:https";
import net from "node:net";
import os from "node:os";
import path from "node:path";
import { afterAll, beforeAll, describe, expect, it } from "vitest";
import { envProxyFor, makeSecureFetch, noProxyMatches, parseProxyList } from "../src/main/netfetch";
import { CatalogService, fetchCapped } from "../src/main/catalog";
import { parsePolicy } from "@taki/core";

/** Máy chủ HTTP loopback ghi lại Host nhận được. */
let plain: http.Server;
let plainPort = 0;
const hosts: string[] = [];
/** Máy chủ HTTPS loopback với chứng chỉ tự ký cho tên "mau.vidu.example". */
let secure: https.Server;
let securePort = 0;
let ca = "";
/** Proxy HTTP CONNECT loopback (ghi lại đích CONNECT). */
let proxy: net.Server;
let proxyPort = 0;
const tunnels: string[] = [];

beforeAll(async () => {
  plain = http.createServer((req, res) => {
    hosts.push(String(req.headers.host));
    if (req.url === "/redir") {
      res.writeHead(302, { location: "http://noi-bo.vidu.example/x" });
      return res.end();
    }
    res.end("xin chào");
  });
  await new Promise<void>((r) => plain.listen(0, "127.0.0.1", r));
  plainPort = (plain.address() as net.AddressInfo).port;

  const dir = mkdtempSync(path.join(os.tmpdir(), "netf-"));
  execFileSync("openssl", ["req", "-x509", "-newkey", "rsa:2048", "-nodes", "-keyout", path.join(dir, "k.pem"), "-out", path.join(dir, "c.pem"), "-days", "2", "-subj", "/CN=mau.vidu.example", "-addext", "subjectAltName=DNS:mau.vidu.example"], { stdio: "ignore" });
  ca = readFileSync(path.join(dir, "c.pem"), "utf8");
  secure = https.createServer({ key: readFileSync(path.join(dir, "k.pem")), cert: ca }, (req, res) => {
    hosts.push(String(req.headers.host));
    res.end("qua đường hầm");
  });
  await new Promise<void>((r) => secure.listen(0, "127.0.0.1", r));
  securePort = (secure.address() as net.AddressInfo).port;

  // Proxy: chỉ hỗ trợ CONNECT; "mau.vidu.example" do PROXY phân giải về máy chủ HTTPS loopback.
  proxy = http.createServer((_q, s) => s.writeHead(405).end());
  proxy.on("connect", (req, socket, head) => {
    tunnels.push(String(req.url));
    const [h] = String(req.url).split(":");
    if (h !== "mau.vidu.example") {
      socket.end("HTTP/1.1 403 Forbidden\r\n\r\n");
      return;
    }
    const up = net.connect(securePort, "127.0.0.1", () => {
      socket.write("HTTP/1.1 200 Connection Established\r\n\r\n");
      up.write(head);
      up.pipe(socket);
      socket.pipe(up);
    });
    up.on("error", () => socket.destroy());
  });
  await new Promise<void>((r) => proxy.listen(0, "127.0.0.1", r));
  proxyPort = (proxy.address() as net.AddressInfo).port;
});
afterAll(() => {
  plain?.close();
  secure?.close();
  proxy?.close();
});

describe("ghim DNS (chống DNS rebinding)", () => {
  it("tên công cộng phân giải ra địa chỉ nội bộ → từ chối khi không cho phép nội bộ", async () => {
    const f = makeSecureFetch({ lookup: async () => [{ address: "127.0.0.1", family: 4 }], resolveProxy: async () => "DIRECT" });
    await expect(f(`http://mau.vidu.example:${plainPort}/`)).rejects.toMatchObject({ detail: "netPrivateAddress" });
  });

  it("một trong các địa chỉ là nội bộ → vẫn từ chối (không chọn địa chỉ 'sạch')", async () => {
    const f = makeSecureFetch({ lookup: async () => [{ address: "93.184.216.34", family: 4 }, { address: "10.0.0.5", family: 4 }], resolveProxy: async () => "DIRECT" });
    await expect(f("https://mau.vidu.example/")).rejects.toMatchObject({ detail: "netPrivateAddress" });
  });

  it("phân giải MỘT lần rồi kết nối đúng địa chỉ đã ghim; Host giữ tên gốc", async () => {
    let n = 0;
    // Lần phân giải thứ hai (nếu có) sẽ trỏ đi nơi khác — kết nối vẫn phải dùng kết quả lần đầu.
    const f = makeSecureFetch({ lookup: async () => (n++ === 0 ? [{ address: "127.0.0.1", family: 4 }] : [{ address: "203.0.113.9", family: 4 }]), resolveProxy: async () => "DIRECT" });
    const r = await f(`http://mau.vidu.example:${plainPort}/`, { allowPrivate: true });
    expect(await r.text()).toBe("xin chào");
    expect(n).toBe(1);
    expect(hosts.at(-1)).toBe(`mau.vidu.example:${plainPort}`);
  });

  it("IPv6 ánh xạ IPv4 / link-local / CGNAT đều là nội bộ", async () => {
    for (const address of ["::ffff:127.0.0.1", "fe80::1", "100.64.1.1", "169.254.169.254", "fd00::1"]) {
      const f = makeSecureFetch({ lookup: async () => [{ address, family: address.includes(":") ? 6 : 4 }], resolveProxy: async () => "DIRECT" });
      await expect(f("https://mau.vidu.example/")).rejects.toMatchObject({ detail: "netPrivateAddress" });
    }
  });

  it("không theo chuyển hướng: trả về 3xx cho người gọi tự xử lý", async () => {
    const f = makeSecureFetch({ resolveProxy: async () => "DIRECT" });
    const r = await f(`http://127.0.0.1:${plainPort}/redir`, { allowPrivate: true, redirect: "manual" });
    expect(r.status).toBe(302);
    expect(r.headers.get("location")).toBe("http://noi-bo.vidu.example/x");
  });

  it("danh mục ở máy công cộng: chặng chuyển hướng phân giải ra nội bộ → catalogRedirectPrivate", async () => {
    // Chặng 1 (tên công cộng → ghim 127.0.0.1 nhưng danh mục này coi như công cộng): mô phỏng bằng fetch giả.
    let hop = 0;
    const fake = async (u: string, init: { allowPrivate?: boolean }) => {
      hop++;
      if (hop === 1) return new Response(null, { status: 302, headers: { location: "https://bat-ngo.vidu.example/catalog.json" } });
      expect(init.allowPrivate).toBe(false);
      // Tên mới phân giải ra địa chỉ nội bộ → lớp tải từ chối.
      return makeSecureFetch({ lookup: async () => [{ address: "192.168.1.10", family: 4 }], resolveProxy: async () => "DIRECT" })(u, init);
    };
    await expect(fetchCapped("https://kho.vidu.example/catalog.json", 1000, fake as never, 5000)).rejects.toMatchObject({ detail: "catalogRedirectPrivate" });
  });
});

describe("proxy công ty", () => {
  it("HTTPS qua proxy CONNECT: TLS đi thẳng tới đích, proxy chỉ thấy host:port", async () => {
    const f = makeSecureFetch({ lookup: async () => Promise.reject(new Error("DNS chia tách — không phân giải tại chỗ")), resolveProxy: async () => `PROXY 127.0.0.1:${proxyPort}; DIRECT`, ca });
    const r = await f(`https://mau.vidu.example:${securePort}/catalog.json`);
    expect(await r.text()).toBe("qua đường hầm");
    expect(tunnels.at(-1)).toBe(`mau.vidu.example:${securePort}`);
  });

  it("qua proxy nhưng tên phân giải tại chỗ ra địa chỉ nội bộ → vẫn từ chối", async () => {
    const before = tunnels.length;
    const f = makeSecureFetch({ lookup: async () => [{ address: "10.1.2.3", family: 4 }], resolveProxy: async () => `PROXY 127.0.0.1:${proxyPort}`, ca });
    await expect(f(`https://mau.vidu.example:${securePort}/`)).rejects.toMatchObject({ detail: "netPrivateAddress" });
    expect(tunnels.length).toBe(before);
  });

  it("proxy từ chối (403) → thử lựa chọn kế tiếp; chỉ có proxy hỏng → lỗi rõ", async () => {
    const f = makeSecureFetch({ lookup: async () => [{ address: "93.184.216.34", family: 4 }], resolveProxy: async () => `PROXY 127.0.0.1:${proxyPort}`, ca });
    await expect(f("https://khac.vidu.example/")).rejects.toMatchObject({ detail: "netProxy:403" });
  });

  it("loopback không đi qua proxy; HTTPS-proxy không hỗ trợ → bỏ qua lựa chọn đó; SOCKS5 nay được hiểu (N2)", async () => {
    const f = makeSecureFetch({ resolveProxy: async () => `PROXY 127.0.0.1:1` });
    const r = await f(`http://127.0.0.1:${plainPort}/`, { allowPrivate: true });
    expect(r.status).toBe(200);
    expect(parseProxyList("SOCKS5 1.2.3.4:1080; PROXY p.vidu.example:3128; DIRECT").map((x) => x.kind)).toEqual(["socks", "proxy", "direct"]);
    expect(parseProxyList("HTTPS p.vidu.example:443; QUIC q:1").map((x) => x.kind)).toEqual(["unsupported", "unsupported"]);
    const g = makeSecureFetch({ lookup: async () => [{ address: "93.184.216.34", family: 4 }], resolveProxy: async () => "HTTPS 1.2.3.4:443" });
    await expect(g("https://mau.vidu.example/")).rejects.toMatchObject({ detail: "netProxyUnsupported" });
  });

  it("biến môi trường HTTPS_PROXY / NO_PROXY", () => {
    const env = { HTTPS_PROXY: "http://proxy.cty.vn:3128", NO_PROXY: "noibo.cty.vn,.lan,localhost:8080" };
    expect(envProxyFor(new URL("https://api.vidu.example/v1"), env)).toBe("PROXY proxy.cty.vn:3128");
    expect(envProxyFor(new URL("https://noibo.cty.vn/x"), env)).toBe("DIRECT");
    expect(envProxyFor(new URL("https://may.lan/x"), env)).toBe("DIRECT");
    expect(envProxyFor(new URL("http://ollama.vidu.example/"), env)).toBe("DIRECT"); // HTTP_PROXY không đặt
    expect(noProxyMatches(new URL("http://localhost:8080/"), "localhost:8080")).toBe(true);
    expect(noProxyMatches(new URL("http://localhost:9090/"), "localhost:8080")).toBe(false);
    expect(envProxyFor(new URL("https://x.vidu.example/"), { https_proxy: "proxy2:8080" })).toBe("PROXY proxy2:8080");
  });
});

describe("CatalogService dùng lớp tải an toàn", () => {
  it("danh mục công cộng có tên trỏ về nội bộ → catalogPrivateAddress (không có fetch thật nào tới máy nội bộ)", async () => {
    const dir = mkdtempSync(path.join(os.tmpdir(), "cat-net-"));
    const kv = { get: async () => null, set: async () => undefined, update: async () => undefined };
    const fetchImpl = makeSecureFetch({ lookup: async () => [{ address: "127.0.0.1", family: 4 }], resolveProxy: async () => "DIRECT" });
    const svc = new CatalogService({ dir, kv: kv as never, policy: () => parsePolicy("{}"), fetch: fetchImpl as never });
    await expect(svc.probe(`https://kho.vidu.example:${plainPort}/catalog.json`)).rejects.toMatchObject({ detail: "catalogPrivateAddress" });
  });
});

describe("Trợ lý AI qua lớp tải an toàn", () => {
  it("gọi Ollama loopback (cho phép nội bộ), không theo chuyển hướng", async () => {
    const srv = http.createServer((req, res) => {
      let b = "";
      req.on("data", (c) => (b += c));
      req.on("end", () => {
        res.setHeader("content-type", "application/json");
        res.end(JSON.stringify({ message: { content: JSON.parse(b).messages.at(-1).content.includes("xin chao") ? "xin chào" : "?" } }));
      });
    });
    await new Promise<void>((r) => srv.listen(0, "127.0.0.1", r));
    const port = (srv.address() as net.AddressInfo).port;
    const { runAi } = await import("@taki/ai-provider");
    const sf = makeSecureFetch({ resolveProxy: async () => "PROXY 127.0.0.1:1" });
    const r = await runAi(((u: string, init: object) => sf(u, { ...init, allowPrivate: true })) as never, { provider: "ollama", baseUrl: `http://127.0.0.1:${port}`, model: "m", timeoutMs: 5000 }, { task: "fix", scopeLabel: "x", content: "xin chao", kind: "prose" });
    expect(r.text).toBe("xin chào");
    srv.close();
  });
});
