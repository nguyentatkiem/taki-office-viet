import { mkdtempSync, promises as fsp } from "node:fs";
import os from "node:os";
import path from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { NO_POLICY, parsePolicy, TakiError, type PolicyState } from "@taki/core";
import { checkRef, compareVersions, imageSize, isPrivateHost, parseCatalog, previewDataUrl, resolveRef, sigUrlOf } from "../src/main/catalog-core";
import { CatalogService, fetchCapped, isTransport, KV_CATALOGS, type FetchFn } from "../src/main/catalog";
import { KvStore, TemplateStore } from "../src/main/stores";
import { catalogRoutes, makeKey, makeOoxml, PNG, serve, sha, signedCatalog, type Route } from "./catalog-fixture";

/** Hồi quy cho các lỗi tìm được ở vòng rà soát TPL-01. */
const code = async (p: Promise<unknown>) => {
  try {
    await p;
    return "ok";
  } catch (e) {
    return e instanceof TakiError ? `${e.code}:${e.detail}` : String(e);
  }
};
const detail = (fn: () => unknown) => {
  try {
    fn();
    return "ok";
  } catch (e) {
    return (e as TakiError).detail;
  }
};

describe("thuần: URL, phiên bản, ảnh", () => {
  it(".sig thêm vào đường dẫn, giữ query", () => {
    expect(sigUrlOf("https://a.vd/x/catalog.json?v=1")).toBe("https://a.vd/x/catalog.json.sig?v=1");
    expect(sigUrlOf("https://a.vd/x/catalog.json#frag")).toBe("https://a.vd/x/catalog.json.sig");
  });

  it("tham chiếu từ danh mục https phải https; danh mục công cộng không trỏ được vào mạng nội bộ", () => {
    const pub = "https://mau.example.com/k/catalog.json";
    expect(detail(() => resolveRef(pub, "http://127.0.0.1:9/x.docx"))).toBe("catalogRefInsecure");
    for (const h of ["https://10.0.0.5/x", "https://192.168.1.2/x", "https://169.254.169.254/x", "https://[::1]/x", "https://[fd00::1]/x", "https://[::ffff:7f00:1]/x", "https://localhost/x", "https://nas.local/x", "https://172.20.0.1/x", "https://100.64.0.1/x"])
      expect(detail(() => resolveRef(pub, h))).toBe("catalogRefPrivate");
    expect(resolveRef(pub, "https://cdn.example.net/x.docx").host).toBe("cdn.example.net");
    // Danh mục nội bộ thì tham chiếu nội bộ được phép; danh mục http loopback trỏ tới tệp loopback được.
    expect(resolveRef("https://10.0.0.5/k/catalog.json", "https://10.0.0.6/x").host).toBe("10.0.0.6");
    expect(resolveRef("http://127.0.0.1:8/c.json", "f.docx").toString()).toBe("http://127.0.0.1:8/f.docx");
    expect(isPrivateHost("example.com")).toBe(false);
    expect(isPrivateHost("172.32.0.1")).toBe(false);
    expect(detail(() => checkRef(new URL(pub), new URL("https://u:p@cdn.example.net/x")))).toBe("catalogUrlUserinfo");
  });

  it("phiên bản semver có hậu tố thử nghiệm", () => {
    expect(compareVersions("1.0.0", "1.0.0-beta")).toBe(1);
    expect(compareVersions("1.0.0-beta.2", "1.0.0-beta.10")).toBe(-1);
    expect(compareVersions("1.0.0-alpha", "1.0.0-beta")).toBe(-1);
    expect(compareVersions("1.0.0-1", "1.0.0-alpha")).toBe(-1);
    expect(compareVersions("1.0.0+abc", "1.0.0")).toBe(0);
    expect(compareVersions("1.10.0-rc.1", "1.9")).toBe(1);
  });

  it("danh mục có một mục '1.0.0-beta' vẫn dùng được (không bị từ chối cả danh mục)", async () => {
    const k = makeKey();
    const c = parseCatalog((await signedCatalog(k, { version: "1.2.0-beta.1" })).json);
    expect(c.templates.map((t) => t.version)).toContain("1.2.0-beta.1");
    expect(c.skipped).toEqual([]);
  });

  it("ảnh xem trước: đọc kích thước, chặn ảnh quá 4096 điểm mỗi chiều", () => {
    expect(imageSize(PNG)).toMatchObject({ mime: "image/png", width: 1, height: 1 });
    const huge = Uint8Array.from(PNG);
    new DataView(huge.buffer).setUint32(16, 50_000);
    new DataView(huge.buffer).setUint32(20, 50_000);
    expect(previewDataUrl(huge)).toBeNull();
    // JPEG: SOF0 sau APP0.
    const jpeg = Uint8Array.from([0xff, 0xd8, 0xff, 0xe0, 0, 4, 0, 0, 0xff, 0xc0, 0, 11, 8, 0x13, 0x88, 0x00, 0x10, 3, 0, 0, 0, 0]);
    expect(imageSize(jpeg)).toMatchObject({ mime: "image/jpeg", height: 5000, width: 16 });
    expect(previewDataUrl(jpeg)).toBeNull();
    // WebP VP8X 100×200.
    const webp = new Uint8Array(40);
    webp.set(new TextEncoder().encode("RIFF"), 0);
    webp.set(new TextEncoder().encode("WEBPVP8X"), 8);
    webp.set([99, 0, 0, 199, 0, 0], 24);
    expect(imageSize(webp)).toMatchObject({ mime: "image/webp", width: 100, height: 200 });
    expect(previewDataUrl(webp)).toMatch(/^data:image\/webp/);
  });
});

describe("fetchCapped: chuyển hướng vào mạng nội bộ; lỗi nào được dùng bản đệm", () => {
  it("danh mục công cộng chuyển hướng sang 169.254.169.254 bị chặn", async () => {
    const f: FetchFn = async (u) => (u.startsWith("https://mau.example.com") ? new Response(null, { status: 302, headers: { location: "https://169.254.169.254/latest" } }) : new Response("bí mật"));
    expect(await code(fetchCapped("https://mau.example.com/c.json", 1000, f))).toBe("PERMISSION_DENIED:catalogRedirectPrivate");
  });
  it("chỉ lỗi mạng/hết giờ/5xx/429 được coi là tạm thời", () => {
    expect(isTransport(new TakiError("PROCESS_FAILED", "catalogNetwork", { retryable: true }))).toBe(true);
    expect(isTransport(new TakiError("PROCESS_FAILED", "catalogHttp:503", { retryable: true }))).toBe(true);
    expect(isTransport(new TakiError("PROCESS_FAILED", "catalogHttp:404", { retryable: false }))).toBe(false);
    expect(isTransport(new TakiError("PROCESS_FAILED", "catalogRedirects"))).toBe(false);
  });
});

describe("CatalogService (loopback): các lỗi rà soát", () => {
  let srv: Awaited<ReturnType<typeof serve>> | null = null;
  afterEach(async () => {
    await srv?.close();
    srv = null;
  });

  async function setup(policy: PolicyState = NO_POLICY) {
    const key = makeKey();
    const { c, routes } = await catalogRoutes(key);
    srv = await serve(routes);
    const dir = mkdtempSync(path.join(os.tmpdir(), "taki-catr-"));
    const kv = new KvStore(path.join(dir, "kv"));
    let pol = policy;
    const svc = new CatalogService({ dir: path.join(dir, "templates"), kv, policy: () => pol, timeoutMs: 5000 });
    return { key, c, routes, dir, kv, svc, url: `${srv.base}/cat/catalog.json`, hits: srv.hits, setPolicy: (p: PolicyState) => (pol = p) };
  }

  it("lỗi 1: chính sách có trustedKeys không làm danh mục người dùng chưa ghim được tin, và không tự tải nó", async () => {
    const { svc, kv, url, setPolicy, hits } = await setup();
    setPolicy(parsePolicy(JSON.stringify({ templates: { trustedKeys: [makeKey().pub] } })));
    await kv.set(KV_CATALOGS, { v: 1, catalogs: [{ url, name: "Từ đồng bộ" }] });
    expect((await svc.catalogs())[0]).toMatchObject({ source: "user", trusted: false });
    expect(await code(svc.fetchCatalog(url))).toBe("INVALID_FILE:catalogUntrusted");
    expect(await code(svc.preview(url, "cong-van"))).toBe("INVALID_FILE:catalogUntrusted");
    // Chưa tin → Main không gửi yêu cầu nào tới URL do người ghi thư mục đồng bộ chọn.
    expect(hits).toEqual([]);
  });

  it("lỗi 2: dùng mẫu trong lúc cập nhật không bao giờ gặp lỗi mã băm", async () => {
    const { svc, key, url, routes, dir, kv } = await setup();
    await svc.add(url, key.pub);
    await svc.install(url, "cong-van");
    const id = (await svc.listInstalled())[0].id;
    // Hai phiên bản khác nội dung.
    const v: { json: Uint8Array; sig: string; docx: Uint8Array }[] = [];
    for (const n of [1, 2]) {
      const docx = await makeOoxml("docx", { extra: { [`custom/v${n}.xml`]: `<v n="${n}"/>` } });
      const s = await signedCatalog(key, { version: `1.${n}.0`, tweak: (c) => Object.assign((c.templates as Record<string, unknown>[])[0], { sha256: sha(docx), size: docx.byteLength }) });
      v.push({ json: s.json, sig: s.sig, docx });
    }
    const store = new TemplateStore(path.join(dir, "bundled"), svc);
    let errors = 0;
    let reads = 0;
    let stop = false;
    const reader = (async () => {
      while (!stop) {
        try {
          await store.read(id);
          reads++;
        } catch (e) {
          errors++;
          void e;
        }
        await new Promise((r) => setImmediate(r));
      }
    })();
    for (let i = 0; i < 8; i++) {
      const x = v[i % 2];
      routes.set("/cat/catalog.json", { body: x.json });
      routes.set("/cat/catalog.json.sig", { body: x.sig });
      routes.set("/cat/files/cong-van.docx", { body: x.docx });
      await svc.fetchCatalog(url);
      await svc.install(url, "cong-van");
    }
    stop = true;
    await reader;
    expect(reads).toBeGreaterThan(0);
    expect(errors).toBe(0);
    // Không để lại tệp phiên bản cũ.
    const files = (await fsp.readdir(svc.installedDir)).filter((f) => f.endsWith(".docx"));
    expect(files).toHaveLength(1);
    void kv;
  });

  it("lỗi 3: xem trước dùng danh mục đã xác thực trong bộ nhớ, không tải lại danh mục cho mỗi ảnh", async () => {
    const { svc, key, url, hits } = await setup();
    await svc.add(url, key.pub);
    await svc.fetchCatalog(url);
    const before = hits.filter((h) => h.startsWith("/cat/catalog.json")).length;
    expect(await svc.preview(url, "cong-van")).toMatch(/^data:image\/png/);
    expect(await svc.preview(url, "cong-van")).toMatch(/^data:image\/png/);
    expect(hits.filter((h) => h.startsWith("/cat/catalog.json")).length).toBe(before);
  });

  it("lỗi 4: danh mục có query → chữ ký ở catalog.json.sig?query", async () => {
    const { svc, key, routes, hits } = await setup();
    const s = await signedCatalog(key);
    routes.set("/cat/catalog.json?v=1", { body: s.json });
    routes.set("/cat/catalog.json.sig?v=1", { body: s.sig });
    const url = `${srv!.base}/cat/catalog.json?v=1`;
    const p = await svc.probe(url);
    expect(p.name).toBe("Mẫu Công ty Hư Cấu");
    expect(hits).toContain("/cat/catalog.json.sig?v=1");
  });

  it("lỗi 7: HTTP 404 không rơi về bản đệm; 503 thì có", async () => {
    const { svc, key, url, routes } = await setup();
    await svc.add(url, key.pub);
    await svc.fetchCatalog(url);
    const keep = routes.get("/cat/catalog.json") as Route;
    routes.set("/cat/catalog.json", { status: 503 });
    expect((await svc.fetchCatalog(url)).fromCache).toBe(true);
    routes.delete("/cat/catalog.json");
    expect(await code(svc.fetchCatalog(url))).toBe("PROCESS_FAILED:catalogHttp:404");
    routes.set("/cat/catalog.json", keep);
  });

  it("tham chiếu tương đối và chữ ký giải theo vị trí cuối sau chuyển hướng", async () => {
    const { svc, key, routes, c, hits } = await setup();
    routes.set("/moi/catalog.json", { body: c.json });
    routes.set("/moi/catalog.json.sig", { body: c.sig });
    routes.set("/moi/files/cong-van.docx", { body: c.docx });
    routes.set("/cu/catalog.json", { status: 301, headers: { location: "/moi/catalog.json" } });
    const url = `${srv!.base}/cu/catalog.json`;
    await svc.add(url, key.pub);
    await svc.install(url, "cong-van");
    expect(hits).toContain("/moi/catalog.json.sig");
    expect(hits).toContain("/moi/files/cong-van.docx");
  });

  it("thêm lại danh mục khi khóa đã đổi → probe báo khóa cũ để giao diện cảnh báo", async () => {
    const { svc, key, url, routes } = await setup();
    await svc.add(url, key.pub);
    expect((await svc.probe(url)).previousFingerprint).toBeUndefined();
    const k2 = makeKey();
    const s = await signedCatalog(k2);
    routes.set("/cat/catalog.json", { body: s.json });
    routes.set("/cat/catalog.json.sig", { body: s.sig });
    const p = await svc.probe(url);
    expect(p.previousFingerprint).toBeTruthy();
    expect(p.previousFingerprint).not.toBe(p.fingerprint);
    // Khóa đã ghim không còn khớp → không dùng được cho tới khi người dùng xác nhận khóa mới.
    expect(await code(svc.fetchCatalog(url))).toBe("INVALID_FILE:catalogSignature");
    await svc.add(url, k2.pub);
    expect((await svc.fetchCatalog(url)).templates).toHaveLength(2);
  });

  it("bỏ danh mục xóa cả ảnh xem trước đã đệm; ảnh được tải lại khi phiên bản mẫu đổi", async () => {
    const { svc, key, url, routes, hits } = await setup();
    await svc.add(url, key.pub);
    await svc.fetchCatalog(url);
    await svc.preview(url, "cong-van");
    const n1 = hits.filter((h) => h === "/cat/previews/cong-van.png").length;
    await svc.preview(url, "cong-van");
    expect(hits.filter((h) => h === "/cat/previews/cong-van.png").length).toBe(n1);
    const s = await signedCatalog(key, { version: "9.0.0" });
    routes.set("/cat/catalog.json", { body: s.json });
    routes.set("/cat/catalog.json.sig", { body: s.sig });
    await svc.fetchCatalog(url);
    await svc.preview(url, "cong-van");
    expect(hits.filter((h) => h === "/cat/previews/cong-van.png").length).toBe(n1 + 1);
    const pdir = path.join(svc.cacheDir, "previews");
    expect((await fsp.readdir(pdir)).length).toBe(1);
    await svc.remove(url);
    expect(await fsp.readdir(pdir)).toEqual([]);
  });

  it("gỡ mẫu vẫn được khi danh mục đã bị bỏ hoặc tổ chức tắt kho trực tuyến", async () => {
    const { svc, key, url, setPolicy } = await setup();
    await svc.add(url, key.pub);
    const rec = await svc.install(url, "cong-van");
    await svc.remove(url);
    setPolicy(parsePolicy(JSON.stringify({ templates: { allowOnline: false } })));
    await svc.uninstall(rec.id);
    expect(await svc.listInstalled()).toEqual([]);
  });
});
