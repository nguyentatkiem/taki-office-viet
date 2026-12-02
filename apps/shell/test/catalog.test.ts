import { mkdtempSync, promises as fsp } from "node:fs";
import os from "node:os";
import path from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { NO_POLICY, parsePolicy, TakiError, type PolicyState } from "@taki/core";
import {
  checkContentTypes,
  checkFetchUrl,
  compareVersions,
  installedTemplateId,
  keyFingerprint,
  parseCatalog,
  previewDataUrl,
  resolveRef,
  verifyCatalogSignature,
} from "../src/main/catalog-core";
import { CatalogService, fetchCapped, KV_CATALOGS, KV_TRUST, type FetchFn } from "../src/main/catalog";
import { KvStore, TemplateStore } from "../src/main/stores";
import { catalogRoutes, makeKey, makeOoxml, PNG, serve, sha, signedCatalog } from "./catalog-fixture";

const code = async (p: Promise<unknown>) => {
  try {
    await p;
    return "ok";
  } catch (e) {
    return e instanceof TakiError ? `${e.code}:${e.detail}` : String(e);
  }
};

describe("catalog-core", () => {
  it("chữ ký đúng khóa thì nhận, sửa một byte hay sai khóa thì từ chối", async () => {
    const k = makeKey();
    const other = makeKey();
    const { json, sig } = await signedCatalog(k);
    const sigB = new TextEncoder().encode(sig);
    expect(verifyCatalogSignature(json, sigB, [other.pub, k.pub])).toBe(k.pub);
    expect(verifyCatalogSignature(json, sigB, [other.pub])).toBeNull();
    const tampered = json.slice();
    tampered[20] ^= 1;
    expect(verifyCatalogSignature(tampered, sigB, [k.pub])).toBeNull();
    expect(verifyCatalogSignature(json, new TextEncoder().encode("rác!!"), [k.pub])).toBeNull();
    expect(verifyCatalogSignature(json, sigB, ["khong-phai-khoa"])).toBeNull();
    // Chữ ký có xuống dòng (tệp .sig soạn tay) vẫn đọc được.
    expect(verifyCatalogSignature(json, new TextEncoder().encode(sig.slice(0, 40) + "\n" + sig.slice(40) + "\n"), [k.pub])).toBe(k.pub);
  });

  it("lược đồ: id trùng, kind lạ, sha sai dạng, quá dung lượng đều bị từ chối", async () => {
    const k = makeKey();
    const ok = parseCatalog((await signedCatalog(k)).json);
    expect(ok.templates.map((t) => t.id)).toEqual(["cong-van", "bang-luong"]);
    expect(ok.templates[1].category).toBe("Kế toán");
    const bad = async (tweak: (c: Record<string, unknown>) => void) => code(Promise.resolve().then(async () => parseCatalog((await signedCatalog(k, { tweak })).json)));
    const tpl = (c: Record<string, unknown>) => (c.templates as Record<string, unknown>[])[0];
    expect(await bad((c) => (c.templates as unknown[]).push((c.templates as unknown[])[0]))).toContain("catalogDuplicate");
    // Mục sai cấu trúc bị bỏ riêng (kèm lý do), các mục còn lại vẫn dùng được.
    const skip = async (tweak: (c: Record<string, unknown>) => void) => parseCatalog((await signedCatalog(k, { tweak })).json);
    for (const tw of [(c: Record<string, unknown>) => (tpl(c).kind = "docm"), (c: Record<string, unknown>) => (tpl(c).sha256 = "abc"), (c: Record<string, unknown>) => (tpl(c).size = 21 * 1024 * 1024), (c: Record<string, unknown>) => (tpl(c).version = "mới nhất")]) {
      const r = await skip(tw);
      expect(r.templates.map((t) => t.id)).toEqual(["bang-luong"]);
      expect(r.skipped).toHaveLength(1);
      expect(r.skipped[0].id).toBe("cong-van");
    }
    const traversal = await skip((c) => (tpl(c).id = "../x"));
    expect(traversal.templates.map((t) => t.id)).toEqual(["bang-luong"]);
    expect(traversal.skipped[0].reason).toContain("id");
    expect(await bad((c) => (c.schemaVersion = 2))).toContain("catalogSchema");
    expect(await bad((c) => (c.templates = "x"))).toContain("catalogSchema");
    expect(await code(Promise.resolve().then(() => parseCatalog(new TextEncoder().encode("{"))))).toContain("catalogJson");
    expect(await code(Promise.resolve().then(() => parseCatalog(new Uint8Array(1024 * 1024 + 1))))).toContain("catalogTooLarge");
  });

  it("URL: https; http chỉ loopback; cấm thông tin đăng nhập; tham chiếu tương đối cũng bị kiểm", () => {
    expect(checkFetchUrl("https://mau.vd.local/catalog.json").host).toBe("mau.vd.local");
    expect(checkFetchUrl("http://127.0.0.1:8080/c.json").port).toBe("8080");
    expect(checkFetchUrl("http://[::1]/c.json").hostname).toBe("[::1]");
    const deny = (u: string) => {
      try {
        checkFetchUrl(u);
        return "ok";
      } catch (e) {
        return (e as TakiError).detail;
      }
    };
    expect(deny("http://mau.vd.local/c.json")).toBe("catalogInsecureHttp");
    expect(deny("https://u:p@mau.vd.local/c.json")).toBe("catalogUrlUserinfo");
    expect(deny("file:///etc/passwd")).toBe("catalogBadUrl");
    expect(deny("khong phai url")).toBe("catalogBadUrl");
    expect(resolveRef("https://mau.vd.local/a/catalog.json", "files/x.docx").toString()).toBe("https://mau.vd.local/a/files/x.docx");
    expect(() => resolveRef("https://mau.vd.local/a/catalog.json", "http://khac.vd.local/x.docx")).toThrow();
    expect(() => resolveRef("https://mau.vd.local/a/catalog.json", "file:///x.docx")).toThrow();
  });

  it("phiên bản, dấu vân tay, id cài đặt, ảnh xem trước", () => {
    expect(compareVersions("1.10", "1.9")).toBe(1);
    expect(compareVersions("2", "2.0.0")).toBe(0);
    expect(compareVersions("1.0.0", "1.0.1")).toBe(-1);
    const k = makeKey();
    expect(keyFingerprint(k.pub)).toMatch(/^([0-9A-F]{4} ){7}[0-9A-F]{4}$/);
    expect(installedTemplateId("https://a/c.json", "bao-gia")).toMatch(/^bao-gia@[0-9a-f]{12}$/);
    expect(previewDataUrl(PNG)).toMatch(/^data:image\/png;base64,/);
    expect(previewDataUrl(new TextEncoder().encode("<svg onload=alert(1)>"))).toBeNull();
  });

  it("kiểu nội dung: chặn macroEnabled/vbaProject, chặn sai loại phần chính", () => {
    const ct = (t: string, part = "/word/document.xml") => `<Types><Override PartName="${part}" ContentType="${t}"/></Types>`;
    expect(checkContentTypes(ct("application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"), "docx")).toBeNull();
    expect(checkContentTypes(ct("application/vnd.ms-word.document.macroEnabled.main+xml"), "docx")).toBe("templateMacro");
    expect(checkContentTypes(ct("application/vnd.ms-excel.sheet.macroEnabled.main+xml", "/xl/workbook.xml"), "xlsx")).toBe("templateMacro");
    expect(checkContentTypes(ct("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml", "/xl/workbook.xml"), "docx")).toBe("templateWrongKind");
  });
});

describe("fetchCapped", () => {
  let srv: Awaited<ReturnType<typeof serve>> | null = null;
  afterEach(async () => {
    await srv?.close();
    srv = null;
  });

  it("giới hạn byte khi đọc luồng (kể cả không có content-length), chuyển hướng ≤5, không hạ xuống http", async () => {
    const routes = new Map();
    srv = await serve(routes);
    routes.set("/big", { body: new Uint8Array(5000), headers: { "transfer-encoding": "chunked" } });
    routes.set("/ok", { body: "xin chào" });
    for (let i = 0; i < 7; i++) routes.set(`/r${i}`, { status: 302, headers: { location: `/r${i + 1}` } });
    routes.set("/r7", { body: "cuối" });
    routes.set("/to-ok", { status: 301, headers: { location: "/ok" } });
    expect(await code(fetchCapped(`${srv.base}/big`, 1000, fetch as FetchFn))).toBe("INVALID_FILE:catalogTooLarge");
    expect(new TextDecoder().decode((await fetchCapped(`${srv.base}/to-ok`, 1000, fetch as FetchFn)).bytes)).toBe("xin chào");
    expect(await code(fetchCapped(`${srv.base}/r0`, 1000, fetch as FetchFn))).toBe("PROCESS_FAILED:catalogRedirects");
    expect(await code(fetchCapped(`${srv.base}/r2`, 1000, fetch as FetchFn))).toBe("ok");
    expect(await code(fetchCapped(`${srv.base}/khong-co`, 1000, fetch as FetchFn))).toBe("PROCESS_FAILED:catalogHttp:404");
  });

  it("https chuyển hướng sang http (kể cả loopback) bị chặn", async () => {
    const fake: FetchFn = async () => new Response(null, { status: 302, headers: { location: "http://127.0.0.1:1/x" } });
    expect(await code(fetchCapped("https://mau.vd.local/c.json", 100, fake))).toBe("PERMISSION_DENIED:catalogRedirectInsecure");
    const fake2: FetchFn = async () => new Response(null, { status: 302, headers: { location: "https://u:p@mau.vd.local/x" } });
    expect(await code(fetchCapped("https://mau.vd.local/c.json", 100, fake2))).toBe("PERMISSION_DENIED:catalogUrlUserinfo");
  });

  it("hết thời gian chờ", async () => {
    const hang: FetchFn = (_u, init) => new Promise((_, rej) => init.signal.addEventListener("abort", () => rej(new Error("abort"))));
    expect(await code(fetchCapped("https://mau.vd.local/c.json", 100, hang, 50))).toBe("PROCESS_FAILED:catalogTimeout");
  });
});

describe("CatalogService (máy chủ loopback)", () => {
  let srv: Awaited<ReturnType<typeof serve>> | null = null;
  afterEach(async () => {
    await srv?.close();
    srv = null;
  });

  async function setup(policy: PolicyState = NO_POLICY, opts: Parameters<typeof catalogRoutes>[1] = {}) {
    const key = makeKey();
    const { c, routes } = await catalogRoutes(key, opts);
    srv = await serve(routes);
    const dir = mkdtempSync(path.join(os.tmpdir(), "taki-cat-"));
    const kv = new KvStore(path.join(dir, "kv"));
    let pol = policy;
    const svc = new CatalogService({ dir: path.join(dir, "templates"), kv, policy: () => pol, timeoutMs: 5000 });
    const url = `${srv.base}/cat/catalog.json`;
    return { key, c, routes, dir, kv, svc, url, setPolicy: (p: PolicyState) => (pol = p) };
  }

  it("thêm danh mục (TOFU) → xem → cài → mẫu hiện trong TemplateStore → gỡ", async () => {
    const { svc, url, key, kv, dir, routes } = await setup();
    // Chưa thêm thì không tải được.
    expect(await code(svc.fetchCatalog(url))).toBe("NOT_FOUND:catalogUnknown");
    const p = await svc.probe(url);
    expect(p.key).toBe(key.pub);
    expect(p.trustedByPolicy).toBe(false);
    expect(p.templates).toBe(2);
    // Khóa không khớp với khóa vừa đối chiếu → từ chối.
    expect(await code(svc.add(url, makeKey().pub))).toBe("INVALID_FILE:catalogKeyChanged");
    const st = await svc.add(url, key.pub);
    expect(st.catalogs).toEqual([{ url, name: "Mẫu Công ty Hư Cấu", source: "user", trusted: true, fingerprint: p.fingerprint }]);
    // Danh sách (đồng bộ) không chứa khóa; khóa nằm ở kv riêng của máy.
    expect(await kv.get(KV_CATALOGS)).toEqual({ v: 1, catalogs: [{ url, name: "Mẫu Công ty Hư Cấu", addedAt: expect.any(Number) }] });
    expect(((await kv.get(KV_TRUST)) as { keys: { key: string }[] }).keys.map((k) => k.key)).toEqual([key.pub]);

    const view = await svc.fetchCatalog(url);
    expect(view.fromCache).toBe(false);
    expect(view.templates.map((t) => [t.id, t.hasPreview, t.updateAvailable])).toEqual([["cong-van", true, false], ["bang-luong", false, false]]);
    expect(await svc.preview(url, "cong-van")).toMatch(/^data:image\/png/);

    const rec = await svc.install(url, "cong-van");
    expect(rec.id).toBe(installedTemplateId(url, "cong-van"));
    expect(rec.fields?.[0].key).toBe("company.name");
    const bundledDir = path.join(dir, "bundled");
    await fsp.mkdir(bundledDir);
    await fsp.writeFile(path.join(bundledDir, "manifest.json"), JSON.stringify({ templates: [{ id: "bao-gia", version: "1", format: "docx", locale: "vi", category: "K", title: "Báo giá", description: "", file: "bao-gia.docx" }] }));
    const store = new TemplateStore(bundledDir, svc);
    const list = await store.list();
    expect(list.map((t) => [t.id, t.source])).toEqual([["bao-gia", "bundled"], [rec.id, "online"]]);
    expect(list[1].previewImage).toMatch(/^data:image\/png/);
    expect(list[1].catalogName).toBe("Mẫu Công ty Hư Cấu");
    const read = await store.read(rec.id);
    expect(sha(read.bytes)).toBe(rec.sha256);

    // Bản mới trong danh mục → báo cập nhật.
    const v2 = await catalogRoutes(key, { version: "1.1.0" });
    for (const [k, v] of v2.routes) routes.set(k, v);
    expect((await svc.fetchCatalog(url)).templates[0]).toMatchObject({ installedVersion: "1.0.0", updateAvailable: true });
    expect((await svc.install(url, "cong-van")).version).toBe("1.1.0");
    expect((await store.list()).filter((t) => t.source === "online")).toHaveLength(1);

    // Tệp đã cài bị sửa trên đĩa → không dùng.
    await fsp.writeFile(path.join(svc.installedDir, rec.file), "hỏng");
    expect(await code(store.read(rec.id))).toBe("INVALID_FILE:templateHash");

    await svc.uninstall(rec.id);
    expect((await store.list()).map((t) => t.id)).toEqual(["bao-gia"]);
    expect(await code(store.read(rec.id))).toBe("NOT_FOUND:template");
    expect(await fsp.readdir(svc.installedDir)).toEqual(["manifest.json"]);
  });

  it("mất mạng: dùng bản đệm đã xác thực; lỗi chữ ký thì KHÔNG rơi về bản đệm", async () => {
    const { svc, url, key, routes } = await setup();
    await svc.add(url, key.pub);
    const first = await svc.fetchCatalog(url);
    routes.set("/cat/catalog.json", { status: 503 });
    const off = await svc.fetchCatalog(url);
    expect(off.fromCache).toBe(true);
    expect(off.offlineReason).toBe("catalogHttp:503");
    expect(off.fetchedAt).toBe(first.fetchedAt);
    // Danh mục bị sửa trên máy chủ (chữ ký không còn khớp) → lỗi, không lặng lẽ dùng bản cũ.
    const evil = await signedCatalog(makeKey());
    routes.set("/cat/catalog.json", { body: evil.json });
    expect(await code(svc.fetchCatalog(url))).toBe("INVALID_FILE:catalogSignature");
  });

  it("tệp mẫu bị tráo (sha sai), sai kích thước, zip bomb, macro → không cài", async () => {
    const { svc, url, key, routes, c } = await setup();
    await svc.add(url, key.pub);
    const other = await makeOoxml("docx", { extra: { "word/khac.xml": "<khac/>" } });
    routes.set("/cat/files/cong-van.docx", { body: other });
    expect(await code(svc.install(url, "cong-van"))).toMatch(/templateSize|templateHash/);
    const same = c.docx.slice();
    same[same.length - 30] ^= 0xff;
    routes.set("/cat/files/cong-van.docx", { body: same });
    expect(await code(svc.install(url, "cong-van"))).toBe("INVALID_FILE:templateHash");
    routes.set("/cat/files/cong-van.docx", { body: new Uint8Array(c.docx.byteLength + 10) });
    expect(await code(svc.install(url, "cong-van"))).toBe("INVALID_FILE:templateSize");
    expect(await svc.listInstalled()).toEqual([]);
  });

  async function catalogWithFile(bytes: Uint8Array) {
    const key = makeKey();
    const { routes } = await catalogRoutes(key, {
      tweak: (cat) => {
        const t = (cat.templates as Record<string, unknown>[])[0];
        t.sha256 = sha(bytes);
        t.size = bytes.byteLength;
      },
    });
    routes.set("/cat/files/cong-van.docx", { body: bytes });
    srv = await serve(routes);
    const dir = mkdtempSync(path.join(os.tmpdir(), "taki-cat-"));
    const svc = new CatalogService({ dir, kv: new KvStore(path.join(dir, "kv")), policy: () => NO_POLICY });
    const url = `${srv.base}/cat/catalog.json`;
    await svc.add(url, key.pub);
    return { svc, url };
  }

  it("zip bomb (nén tỉ lệ cao) bị chặn dù chữ ký và sha đúng", async () => {
    const bomb = await makeOoxml("docx", { extra: { "word/media/zero.bin": new Uint8Array(12 * 1024 * 1024) } });
    expect(bomb.byteLength).toBeLessThan(200 * 1024);
    const { svc, url } = await catalogWithFile(bomb);
    expect(await code(svc.install(url, "cong-van"))).toBe("INVALID_FILE:templateInvalid");
  });

  it("macro (vbaProject / kiểu macroEnabled) bị chặn dù chữ ký và sha đúng", async () => {
    const vba = await makeOoxml("docx", { extra: { "word/vbaProject.bin": "x" } });
    expect(await code((await catalogWithFile(vba)).svc.install(`${srv!.base}/cat/catalog.json`, "cong-van"))).toBe("INVALID_FILE:templateMacro");
    await srv!.close();
    srv = null;
    const docm = await makeOoxml("docx", { contentType: "application/vnd.ms-word.document.macroEnabled.main+xml" });
    const r = await catalogWithFile(docm);
    expect(await code(r.svc.install(r.url, "cong-van"))).toBe("INVALID_FILE:templateMacro");
  });

  it("chính sách: tắt trực tuyến; danh mục tổ chức + khóa tin cậy; cấm danh mục người dùng", async () => {
    const { svc, url, key, setPolicy } = await setup();
    await svc.add(url, key.pub);
    setPolicy(parsePolicy(JSON.stringify({ templates: { allowOnline: false } })));
    expect(await svc.state()).toMatchObject({ allowed: false, reason: "orgPolicy", catalogs: [] });
    expect(await code(svc.fetchCatalog(url))).toBe("FEATURE_UNAVAILABLE:orgPolicy");
    expect(await code(svc.install(url, "cong-van"))).toBe("FEATURE_UNAVAILABLE:orgPolicy");
    setPolicy(parsePolicy(JSON.stringify({ features: { disabled: ["TPL-01"] } })));
    expect((await svc.state()).allowed).toBe(false);

    // Tổ chức chỉ định danh mục + khóa; cấm thêm danh mục riêng → danh mục người dùng bị ẩn và khóa ghim không còn được tin.
    const orgKey = makeKey();
    setPolicy(parsePolicy(JSON.stringify({ templates: { catalogs: [{ name: "Kho tổ chức", url }], trustedKeys: [orgKey.pub], allowUserCatalogs: false } })));
    const st = await svc.state();
    expect(st).toMatchObject({ allowed: true, allowUserCatalogs: false });
    expect(st.catalogs).toEqual([{ url, name: "Kho tổ chức", source: "org", trusted: true }]);
    expect(await code(svc.fetchCatalog(url))).toBe("INVALID_FILE:catalogSignature");
    expect(await code(svc.probe(url))).toBe("FEATURE_UNAVAILABLE:orgPolicy");

    // Khóa của tổ chức ký danh mục → tin tự động, không cần ghim.
    setPolicy(parsePolicy(JSON.stringify({ templates: { catalogs: [{ name: "Kho tổ chức", url }], trustedKeys: [key.pub], allowUserCatalogs: false } })));
    expect((await svc.fetchCatalog(url)).templates).toHaveLength(2);
    // Chính sách hỏng → đóng.
    setPolicy(parsePolicy("{"));
    expect((await svc.state()).allowed).toBe(false);
  });

  it("danh mục không có publicKey và không có khóa tổ chức → không thêm được", async () => {
    const { svc, url } = await setup(NO_POLICY, { publicKey: false });
    expect(await code(svc.probe(url))).toBe("INVALID_FILE:catalogNoKey");
    const { svc: s2, url: u2, key } = await setup(parsePolicy("{}"));
    // khóa tổ chức trùng nhà phát hành → probe báo trustedByPolicy
    expect((await new CatalogService({ dir: mkdtempSync(path.join(os.tmpdir(), "taki-cat-")), kv: new KvStore(mkdtempSync(path.join(os.tmpdir(), "taki-kv-"))), policy: () => parsePolicy(JSON.stringify({ templates: { trustedKeys: [key.pub] } })) }).probe(u2)).trustedByPolicy).toBe(true);
    expect((await s2.probe(u2)).trustedByPolicy).toBe(false);
  });

  it("danh mục đến từ đồng bộ (kể cả cài sẵn khóa kẻ gian) không được tin cho tới khi xác nhận trên máy này", async () => {
    const { svc, url, key, kv } = await setup();
    // Kẻ ghi được thư mục đồng bộ: thêm URL + cố nhét khóa vào danh sách đồng bộ.
    const evil = makeKey();
    await kv.set(KV_CATALOGS, { v: 1, catalogs: [{ url, name: "Kho lạ", key: evil.pub, addedAt: 1 }] });
    expect(await svc.catalogs()).toEqual([{ url, name: "Kho lạ", source: "user", trusted: false }]);
    expect(await code(svc.fetchCatalog(url))).toBe("INVALID_FILE:catalogUntrusted");
    expect(await code(svc.install(url, "cong-van"))).toBe("INVALID_FILE:catalogUntrusted");
    expect(await code(svc.preview(url, "cong-van"))).toBe("INVALID_FILE:catalogUntrusted");
    // Người dùng xác nhận dấu vân tay → khóa ghim vào kv riêng của máy, danh sách không nhân đôi.
    await svc.add(url, key.pub);
    expect((await svc.catalogs())[0]).toMatchObject({ trusted: true, fingerprint: keyFingerprint(key.pub) });
    expect(((await kv.get(KV_CATALOGS)) as { catalogs: unknown[] }).catalogs).toHaveLength(1);
    expect((await svc.fetchCatalog(url)).templates).toHaveLength(2);
    // Bỏ danh mục → bỏ cả khóa đã tin.
    await svc.remove(url);
    expect(await kv.get(KV_TRUST)).toEqual({ v: 1, keys: [] });
  });

  it("kv đồng bộ có mục hỏng → bỏ từng mục hỏng; giới hạn số lượng; khóa tin cậy của tổ chức vẫn tự động", async () => {
    const { svc, url, key, kv, setPolicy } = await setup();
    await kv.set(KV_CATALOGS, { v: 1, catalogs: [{ url: "http://xa.vd.local/c.json", name: "x" }, { url: "https://u:p@xa.vd.local/c.json", name: "y" }, { url, name: "" }, 42, { url, name: "Đúng" }, { url, name: "Trùng" }] });
    expect((await svc.catalogs()).map((c) => c.name)).toEqual(["Đúng"]);
    await kv.set(KV_CATALOGS, { v: 1, catalogs: Array.from({ length: 500 }, (_, i) => ({ url: `https://k${i}.vd.local/c.json`, name: `K${i}` })) });
    expect(await svc.catalogs()).toHaveLength(50);
    await kv.set(KV_CATALOGS, "rác");
    expect(await svc.catalogs()).toEqual([]);
    await kv.set(KV_CATALOGS, { v: 1, catalogs: [{ url, name: "Đồng bộ" }] });
    setPolicy(parsePolicy(JSON.stringify({ templates: { trustedKeys: [key.pub] } })));
    // Khóa tổ chức chỉ làm danh mục DO TỔ CHỨC chỉ định được tin; danh mục người dùng (có thể đến từ đồng bộ)
    // vẫn phải xác nhận trên máy này — probe báo "khóa của tổ chức" để người dùng xác nhận nhanh.
    expect((await svc.catalogs())[0].trusted).toBe(false);
    expect(await code(svc.fetchCatalog(url))).toBe("INVALID_FILE:catalogUntrusted");
    expect((await svc.probe(url)).trustedByPolicy).toBe(true);
    await svc.add(url, key.pub);
    expect((await svc.catalogs())[0].trusted).toBe(true);
    expect((await svc.fetchCatalog(url)).templates).toHaveLength(2);
  });
});
