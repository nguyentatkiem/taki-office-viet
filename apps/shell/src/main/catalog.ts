import { promises as fsp } from "node:fs";
import path from "node:path";
import { z } from "zod";
import { policyDisables, TakiError, type PolicyState, type TemplateRecord } from "@taki/core";
import { openZipSafely, sniff } from "@taki/zip-gate";
import { atomicWrite, withFileLock } from "./fs-utils";
import {
  CATALOG_LIMITS,
  catalogKey,
  checkContentTypes,
  checkFetchUrl,
  compareVersions,
  installedTemplateId,
  keyFingerprint,
  normalizeCatalogUrl,
  parseCatalog,
  previewDataUrl,
  RawKeySchema,
  resolveRef,
  sha256Hex,
  verifyCatalogSignature,
  type Catalog,
  type CatalogEntry,
  type TemplateKind,
} from "./catalog-core";

/**
 * Danh sách danh mục người dùng thêm (chỉ tên + URL) — đồng bộ qua SYNC-01, nên coi là đầu vào KHÔNG tin cậy:
 * ai ghi được vào thư mục đồng bộ cũng ghi được tệp này.
 */
export const KV_CATALOGS = "template-catalogs";
/** Khóa người dùng đã xác nhận dấu vân tay trên MÁY NÀY (TOFU) — không đồng bộ. Renderer không ghi trực tiếp cả hai. */
export const KV_TRUST = "template-trust";
export const MAX_USER_CATALOGS = 50;

export type FetchFn = (url: string, init: { redirect: "manual"; signal: AbortSignal; headers: Record<string, string> }) => Promise<Response>;

interface KvLike {
  get(ns: string): Promise<unknown>;
  set(ns: string, v: unknown): Promise<void>;
}

const CatalogItemSchema = z.object({ url: z.string().max(2048), name: z.string().min(1).max(200), addedAt: z.number().finite().optional() }).strip();
type UserCatalog = z.infer<typeof CatalogItemSchema>;
const TrustItemSchema = z.object({ url: z.string().max(2048), key: RawKeySchema, addedAt: z.number().finite().optional() }).strip();
type TrustItem = z.infer<typeof TrustItemSchema>;

/** Đọc mảng từ kv theo từng mục: mục hỏng bị bỏ, không làm hỏng cả danh sách; giới hạn số lượng. */
function readItems<T extends { url: string }>(raw: unknown, key: "catalogs" | "keys", schema: z.ZodType<T>): T[] {
  const arr = raw && typeof raw === "object" && Array.isArray((raw as Record<string, unknown>)[key]) ? ((raw as Record<string, unknown>)[key] as unknown[]) : [];
  const out: T[] = [];
  for (const it of arr.slice(0, MAX_USER_CATALOGS * 2)) {
    const r = schema.safeParse(it);
    if (!r.success) continue;
    try {
      if (normalizeCatalogUrl(r.data.url) !== r.data.url) continue;
    } catch {
      continue;
    }
    if (!out.some((o) => o.url === r.data.url)) out.push(r.data);
    if (out.length >= MAX_USER_CATALOGS) break;
  }
  return out;
}

export interface CatalogRef {
  url: string;
  name: string;
  source: "org" | "user";
  /** Có khóa tin cậy cho danh mục này trên máy này (khóa của tổ chức hoặc khóa người dùng đã xác nhận). */
  trusted: boolean;
  /** Dấu vân tay của khóa người dùng đã xác nhận trên máy này. */
  fingerprint?: string;
}

export interface CatalogAccess {
  allowed: boolean;
  /** Mã lý do khi không được phép: "orgPolicy". */
  reason?: string;
  allowUserCatalogs: boolean;
  organization?: string;
}

export interface CatalogState extends CatalogAccess {
  catalogs: CatalogRef[];
}

export interface CatalogTemplateView {
  id: string;
  name: string;
  category: string;
  kind: TemplateKind;
  description: string;
  version: string;
  size: number;
  hasPreview: boolean;
  installedId?: string;
  installedVersion?: string;
  updateAvailable: boolean;
}

export interface CatalogView {
  url: string;
  name: string;
  publisher?: string;
  updated?: string;
  fingerprint: string;
  fetchedAt: number;
  /** true: không tải được bản mới, đang dùng bản đệm đã xác thực chữ ký. */
  fromCache: boolean;
  /** Lý do không tải được bản mới (khi fromCache). */
  offlineReason?: string;
  templates: CatalogTemplateView[];
}

export interface CatalogProbe {
  url: string;
  name: string;
  publisher?: string;
  templates: number;
  key: string;
  fingerprint: string;
  /** Khóa nằm trong danh sách khóa tin cậy của tổ chức. */
  trustedByPolicy: boolean;
}

export interface InstalledRecord extends TemplateRecord {
  source: "online";
  catalogUrl: string;
  catalogName: string;
  entryId: string;
  sha256: string;
  installedAt: number;
  previewFile?: string;
  fields?: CatalogEntry["fields"];
}

const ManifestSchema = z.object({ v: z.literal(1), templates: z.array(z.record(z.unknown())) });

const err = (code: "PERMISSION_DENIED" | "INVALID_FILE" | "PROCESS_FAILED" | "FEATURE_UNAVAILABLE" | "NOT_FOUND", detail: string, retryable?: boolean) =>
  new TakiError(code, detail, retryable === undefined ? {} : { retryable });

/**
 * Tải có giới hạn: tự xử lý chuyển hướng (≤5, đã ở https thì phải ở https), không cookie/thông tin xác thực,
 * hết giờ sau timeoutMs, đếm byte thật khi đọc luồng.
 */
export async function fetchCapped(input: string, cap: number, fetchImpl: FetchFn, timeoutMs: number = CATALOG_LIMITS.timeoutMs, tooLarge = "catalogTooLarge"): Promise<{ bytes: Uint8Array; finalUrl: string }> {
  let url = checkFetchUrl(input);
  const ctrl = new AbortController();
  const timer = setTimeout(() => ctrl.abort(), timeoutMs);
  try {
    for (let hop = 0; ; hop++) {
      let res: Response;
      try {
        res = await fetchImpl(url.toString(), { redirect: "manual", signal: ctrl.signal, headers: { accept: "*/*" } });
      } catch (e) {
        if (ctrl.signal.aborted) throw err("PROCESS_FAILED", "catalogTimeout", true);
        throw err("PROCESS_FAILED", "catalogNetwork", true);
      }
      if (res.status >= 300 && res.status < 400 && res.status !== 304) {
        await res.body?.cancel().catch(() => undefined);
        const loc = res.headers.get("location");
        if (!loc) throw err("PROCESS_FAILED", `catalogHttp:${res.status}`);
        if (hop + 1 > CATALOG_LIMITS.maxRedirects) throw err("PROCESS_FAILED", "catalogRedirects");
        let next: URL;
        try {
          next = new URL(loc, url);
        } catch {
          throw err("PERMISSION_DENIED", "catalogBadUrl");
        }
        if (url.protocol === "https:" && next.protocol !== "https:") throw err("PERMISSION_DENIED", "catalogRedirectInsecure");
        url = checkFetchUrl(next);
        continue;
      }
      if (res.status !== 200) {
        await res.body?.cancel().catch(() => undefined);
        throw err("PROCESS_FAILED", `catalogHttp:${res.status}`, res.status >= 500 || res.status === 429);
      }
      const declared = Number(res.headers.get("content-length"));
      if (Number.isFinite(declared) && declared > cap) {
        await res.body?.cancel().catch(() => undefined);
        throw err("INVALID_FILE", tooLarge);
      }
      const chunks: Uint8Array[] = [];
      let total = 0;
      if (res.body) {
        const reader = res.body.getReader();
        for (;;) {
          let r: ReadableStreamReadResult<Uint8Array>;
          try {
            r = await reader.read();
          } catch {
            if (ctrl.signal.aborted) throw err("PROCESS_FAILED", "catalogTimeout", true);
            throw err("PROCESS_FAILED", "catalogNetwork", true);
          }
          if (r.done) break;
          total += r.value.byteLength;
          if (total > cap) {
            await reader.cancel().catch(() => undefined);
            throw err("INVALID_FILE", tooLarge);
          }
          chunks.push(r.value);
        }
      }
      const out = new Uint8Array(total);
      let o = 0;
      for (const c of chunks) {
        out.set(c, o);
        o += c.byteLength;
      }
      return { bytes: out, finalUrl: url.toString() };
    }
  } finally {
    clearTimeout(timer);
  }
}

/** Lỗi do mạng/máy chủ (được phép dùng bản đệm); lỗi chữ ký/lược đồ thì KHÔNG. */
const isTransport = (e: unknown) => e instanceof TakiError && e.code === "PROCESS_FAILED";

export class CatalogService {
  readonly installedDir: string;
  readonly cacheDir: string;
  private manifestFile: string;
  private fetchImpl: FetchFn;
  private timeoutMs: number;

  constructor(private o: { dir: string; kv: KvLike; policy: () => PolicyState; fetch?: FetchFn; timeoutMs?: number; now?: () => number }) {
    this.installedDir = path.join(o.dir, "installed");
    this.cacheDir = path.join(o.dir, "cache");
    this.manifestFile = path.join(this.installedDir, "manifest.json");
    this.fetchImpl = o.fetch ?? ((u, init) => fetch(u, { ...init, credentials: "omit", cache: "no-store" }));
    this.timeoutMs = o.timeoutMs ?? CATALOG_LIMITS.timeoutMs;
  }

  private now() {
    return this.o.now?.() ?? Date.now();
  }

  access(): CatalogAccess {
    const p = this.o.policy();
    const t = p.policy.templates;
    const allowed = t?.allowOnline !== false && !policyDisables(p, "TPL-01");
    return { allowed, reason: allowed ? undefined : "orgPolicy", allowUserCatalogs: t?.allowUserCatalogs !== false, organization: p.policy.organization?.name };
  }

  private assertAllowed() {
    if (!this.access().allowed) throw err("FEATURE_UNAVAILABLE", "orgPolicy");
  }

  private async userCatalogs(): Promise<UserCatalog[]> {
    return readItems(await this.o.kv.get(KV_CATALOGS), "catalogs", CatalogItemSchema);
  }

  private async trust(): Promise<TrustItem[]> {
    return readItems(await this.o.kv.get(KV_TRUST), "keys", TrustItemSchema);
  }

  async catalogs(): Promise<CatalogRef[]> {
    const acc = this.access();
    const policyKeys = this.o.policy().policy.templates?.trustedKeys ?? [];
    const trust = acc.allowUserCatalogs ? await this.trust() : [];
    const out: CatalogRef[] = [];
    const push = (url: string, name: string, source: CatalogRef["source"]) => {
      if (out.some((x) => x.url === url)) return;
      const pinned = trust.find((t) => t.url === url);
      out.push({ url, name, source, trusted: policyKeys.length > 0 || !!pinned, ...(pinned ? { fingerprint: keyFingerprint(pinned.key) } : {}) });
    };
    for (const c of this.o.policy().policy.templates?.catalogs ?? []) {
      try {
        push(normalizeCatalogUrl(c.url), c.name, "org");
      } catch {
        /* URL tổ chức không hợp lệ (http ngoài loopback…) → bỏ */
      }
    }
    if (acc.allowUserCatalogs) for (const c of await this.userCatalogs()) push(c.url, c.name, "user");
    return out;
  }

  async state(): Promise<CatalogState> {
    return { ...this.access(), catalogs: this.access().allowed ? await this.catalogs() : [] };
  }

  private async keysFor(url: string): Promise<string[]> {
    const keys = [...(this.o.policy().policy.templates?.trustedKeys ?? [])];
    if (this.access().allowUserCatalogs) {
      const pinned = (await this.trust()).find((c) => c.url === url);
      if (pinned) keys.push(pinned.key);
    }
    return keys;
  }

  private async requireKnown(url: string): Promise<CatalogRef> {
    const u = normalizeCatalogUrl(url);
    const ref = (await this.catalogs()).find((c) => c.url === u);
    if (!ref) throw err("NOT_FOUND", "catalogUnknown");
    return ref;
  }

  private cachePaths(url: string) {
    const k = catalogKey(url);
    return { json: path.join(this.cacheDir, `${k}.json`), sig: path.join(this.cacheDir, `${k}.sig`), meta: path.join(this.cacheDir, `${k}.meta.json`) };
  }

  private async download(url: string) {
    const cat = await fetchCapped(url, CATALOG_LIMITS.catalogBytes, this.fetchImpl, this.timeoutMs);
    const sig = await fetchCapped(url + ".sig", CATALOG_LIMITS.sigBytes, this.fetchImpl, this.timeoutMs, "catalogSignature");
    return { cat: cat.bytes, sig: sig.bytes };
  }

  /** Tải + xác thực danh mục (rơi về bản đệm đã xác thực khi lỗi mạng). */
  private async load(url: string): Promise<{ catalog: Catalog; key: string; fetchedAt: number; fromCache: boolean; offlineReason?: string }> {
    const keys = await this.keysFor(url);
    const cp = this.cachePaths(url);
    try {
      const { cat, sig } = await this.download(url);
      const key = verifyCatalogSignature(cat, sig, keys);
      if (!key) throw err("INVALID_FILE", keys.length ? "catalogSignature" : "catalogUntrusted");
      const catalog = parseCatalog(cat);
      const fetchedAt = this.now();
      await fsp.mkdir(this.cacheDir, { recursive: true });
      await atomicWrite(cp.json, cat);
      await atomicWrite(cp.sig, sig);
      await atomicWrite(cp.meta, new TextEncoder().encode(JSON.stringify({ url, fetchedAt })));
      return { catalog, key, fetchedAt, fromCache: false };
    } catch (e) {
      if (!isTransport(e)) throw e;
      const cached = await this.loadCache(url, keys).catch(() => null);
      if (!cached) throw e;
      return { ...cached, fromCache: true, offlineReason: (e as TakiError).detail };
    }
  }

  private async loadCache(url: string, keys: string[]) {
    const cp = this.cachePaths(url);
    const [cat, sig, meta] = await Promise.all([fsp.readFile(cp.json), fsp.readFile(cp.sig), fsp.readFile(cp.meta, "utf8")]);
    const m = JSON.parse(meta) as { url?: string; fetchedAt?: number };
    if (m.url !== url) return null;
    const key = verifyCatalogSignature(new Uint8Array(cat), new Uint8Array(sig), keys);
    if (!key) return null;
    return { catalog: parseCatalog(new Uint8Array(cat)), key, fetchedAt: Number(m.fetchedAt) || 0 };
  }

  async fetchCatalog(url: string): Promise<CatalogView> {
    this.assertAllowed();
    const ref = await this.requireKnown(url);
    const r = await this.load(ref.url);
    const installed = (await this.listInstalled()).filter((t) => t.catalogUrl === ref.url);
    return {
      url: ref.url,
      name: r.catalog.name,
      publisher: r.catalog.publisher,
      updated: r.catalog.updated,
      fingerprint: keyFingerprint(r.key),
      fetchedAt: r.fetchedAt,
      fromCache: r.fromCache,
      offlineReason: r.offlineReason,
      templates: r.catalog.templates.map((t) => {
        const inst = installed.find((i) => i.entryId === t.id);
        return {
          id: t.id,
          name: t.name,
          category: t.category,
          kind: t.kind,
          description: t.description,
          version: t.version,
          size: t.size,
          hasPreview: !!t.preview,
          installedId: inst?.id,
          installedVersion: inst?.version,
          updateAvailable: !!inst && compareVersions(t.version, inst.version) > 0,
        };
      }),
    };
  }

  /** Thêm danh mục mới (bước 1): tải, kiểm chữ ký bằng khóa nhà phát hành công bố, trả dấu vân tay để người dùng đối chiếu. */
  async probe(url: string): Promise<CatalogProbe> {
    this.assertAllowed();
    if (!this.access().allowUserCatalogs) throw err("FEATURE_UNAVAILABLE", "orgPolicy");
    const u = normalizeCatalogUrl(url);
    const { cat, sig } = await this.download(u);
    const catalog = parseCatalog(cat);
    const policyKeys = this.o.policy().policy.templates?.trustedKeys ?? [];
    const byPolicy = verifyCatalogSignature(cat, sig, policyKeys);
    const key = byPolicy ?? (catalog.publicKey ? verifyCatalogSignature(cat, sig, [catalog.publicKey]) : null);
    if (!key) throw err("INVALID_FILE", catalog.publicKey ? "catalogSignature" : "catalogNoKey");
    return { url: u, name: catalog.name, publisher: catalog.publisher, templates: catalog.templates.length, key, fingerprint: keyFingerprint(key), trustedByPolicy: !!byPolicy };
  }

  /**
   * Bước 2: người dùng đã đối chiếu dấu vân tay → ghim khóa cho URL này trên MÁY NÀY (template-trust, không đồng bộ)
   * và thêm URL vào danh sách (template-catalogs, đồng bộ). Cũng dùng để xác nhận danh mục đến từ đồng bộ.
   */
  async add(url: string, key: string): Promise<CatalogState> {
    const p = await this.probe(url);
    if (p.key !== key) throw err("INVALID_FILE", "catalogKeyChanged");
    await withFileLock(`kv#${KV_CATALOGS}`, async () => {
      const list = await this.userCatalogs();
      const isOrg = (await this.catalogs()).some((c) => c.url === p.url && c.source === "org");
      if (!isOrg && !list.some((c) => c.url === p.url)) {
        if (list.length >= MAX_USER_CATALOGS) throw err("PERMISSION_DENIED", "catalogTooMany");
        await this.o.kv.set(KV_CATALOGS, { v: 1, catalogs: [...list, { url: p.url, name: p.name, addedAt: this.now() }] });
      }
      // Khóa do tổ chức tin thì không cần ghim.
      if (!p.trustedByPolicy) {
        const trust = (await this.trust()).filter((t) => t.url !== p.url);
        await this.o.kv.set(KV_TRUST, { v: 1, keys: [...trust, { url: p.url, key: p.key, addedAt: this.now() }].slice(-MAX_USER_CATALOGS) });
      }
    });
    return this.state();
  }

  async remove(url: string): Promise<CatalogState> {
    const u = normalizeCatalogUrl(url);
    await withFileLock(`kv#${KV_CATALOGS}`, async () => {
      await this.o.kv.set(KV_CATALOGS, { v: 1, catalogs: (await this.userCatalogs()).filter((c) => c.url !== u) });
      await this.o.kv.set(KV_TRUST, { v: 1, keys: (await this.trust()).filter((t) => t.url !== u) });
    });
    await Promise.all(Object.values(this.cachePaths(u)).map((f) => fsp.rm(f, { force: true })));
    return this.state();
  }

  /** Ảnh xem trước (data URL) — tải theo yêu cầu, lưu đệm. */
  async preview(url: string, entryId: string): Promise<string | null> {
    this.assertAllowed();
    const ref = await this.requireKnown(url);
    const r = await this.load(ref.url);
    const e = r.catalog.templates.find((t) => t.id === entryId);
    if (!e?.preview) return null;
    const target = resolveRef(ref.url, e.preview);
    const file = path.join(this.cacheDir, "previews", `${catalogKey(target.toString())}.img`);
    try {
      const b = new Uint8Array(await fsp.readFile(file));
      const d = previewDataUrl(b);
      if (d) return d;
    } catch {
      /* chưa đệm */
    }
    const { bytes } = await fetchCapped(target.toString(), CATALOG_LIMITS.previewBytes, this.fetchImpl, this.timeoutMs, "previewTooLarge");
    const d = previewDataUrl(bytes);
    if (!d) return null;
    await fsp.mkdir(path.dirname(file), { recursive: true });
    await atomicWrite(file, bytes);
    return d;
  }

  /** Cài/cập nhật: chữ ký → kích thước + SHA-256 → zip-gate → kiểu nội dung → ghi nguyên tử. */
  async install(url: string, entryId: string): Promise<InstalledRecord> {
    this.assertAllowed();
    const ref = await this.requireKnown(url);
    const r = await this.load(ref.url);
    const e = r.catalog.templates.find((t) => t.id === entryId);
    if (!e) throw err("NOT_FOUND", "templateNotInCatalog");
    const fileUrl = resolveRef(ref.url, e.file);
    const { bytes } = await fetchCapped(fileUrl.toString(), e.size, this.fetchImpl, this.timeoutMs, "templateSize");
    if (bytes.byteLength !== e.size) throw err("INVALID_FILE", "templateSize");
    if (sha256Hex(bytes) !== e.sha256) throw err("INVALID_FILE", "templateHash");
    const s = await sniff(bytes, `mau.${e.kind}`);
    if (s.status !== "editable" || s.format !== e.kind) throw err("INVALID_FILE", "templateInvalid");
    if (s.warnings.includes("macro")) throw err("INVALID_FILE", "templateMacro");
    const zip = await openZipSafely(bytes);
    const ct = await zip.file("[Content_Types].xml")?.async("string");
    const ctErr = ct ? checkContentTypes(ct, e.kind) : "templateWrongKind";
    if (ctErr) throw err("INVALID_FILE", ctErr);

    // Ảnh xem trước: tùy chọn — lỗi không chặn việc cài.
    let previewBytes: Uint8Array | null = null;
    if (e.preview) {
      try {
        const p = await fetchCapped(resolveRef(ref.url, e.preview).toString(), CATALOG_LIMITS.previewBytes, this.fetchImpl, this.timeoutMs, "previewTooLarge");
        if (previewDataUrl(p.bytes)) previewBytes = p.bytes;
      } catch {
        previewBytes = null;
      }
    }

    const id = installedTemplateId(ref.url, e.id);
    const stem = `${e.id}-${catalogKey(ref.url)}`;
    const file = `${stem}.${e.kind}`;
    await fsp.mkdir(this.installedDir, { recursive: true });
    const rec: InstalledRecord = {
      id,
      version: e.version,
      format: e.kind,
      locale: "vi",
      category: e.category,
      title: e.name,
      description: e.description,
      file,
      source: "online",
      catalogUrl: ref.url,
      catalogName: r.catalog.name,
      entryId: e.id,
      sha256: e.sha256,
      installedAt: this.now(),
      ...(e.fields?.length ? { fields: e.fields } : {}),
    };
    await withFileLock(this.manifestFile + "#rmw", async () => {
      await atomicWrite(path.join(this.installedDir, file), bytes);
      const pf = `${stem}.preview`;
      if (previewBytes) {
        await atomicWrite(path.join(this.installedDir, pf), previewBytes);
        rec.previewFile = pf;
      } else await fsp.rm(path.join(this.installedDir, pf), { force: true });
      const all = (await this.readManifest()).filter((t) => t.id !== id);
      await this.writeManifest([...all, rec]);
    });
    return rec;
  }

  async uninstall(id: string): Promise<void> {
    await withFileLock(this.manifestFile + "#rmw", async () => {
      const all = await this.readManifest();
      const rec = all.find((t) => t.id === id);
      if (!rec) throw err("NOT_FOUND", "template");
      await this.writeManifest(all.filter((t) => t.id !== id));
      for (const f of [rec.file, rec.previewFile]) if (f) await fsp.rm(this.inside(f), { force: true });
    });
  }

  private inside(f: string): string {
    const p = path.resolve(this.installedDir, f);
    if (path.dirname(p) !== path.resolve(this.installedDir)) throw new TakiError("PATH_NOT_GRANTED");
    return p;
  }

  private async readManifest(): Promise<InstalledRecord[]> {
    try {
      const m = ManifestSchema.parse(JSON.parse(await fsp.readFile(this.manifestFile, "utf8")));
      return m.templates.filter((t) => typeof t.id === "string" && typeof t.file === "string" && /^[a-z0-9-]+\.(docx|xlsx|pptx)$/.test(String(t.file))) as unknown as InstalledRecord[];
    } catch {
      return [];
    }
  }

  private async writeManifest(templates: InstalledRecord[]) {
    await atomicWrite(this.manifestFile, new TextEncoder().encode(JSON.stringify({ v: 1, templates }, null, 2)));
  }

  /** Mẫu đã cài (kèm ảnh xem trước dạng data URL) — TemplateStore gộp với mẫu có sẵn. */
  async listInstalled(): Promise<InstalledRecord[]> {
    const all = await this.readManifest();
    return Promise.all(
      all.map(async (t) => {
        if (!t.previewFile) return t;
        const b = await fsp.readFile(this.inside(t.previewFile)).catch(() => null);
        const d = b ? previewDataUrl(new Uint8Array(b)) : null;
        return d ? { ...t, previewImage: d } : t;
      }),
    );
  }

  async readInstalled(id: string): Promise<{ record: InstalledRecord; bytes: Uint8Array } | null> {
    const rec = (await this.readManifest()).find((t) => t.id === id);
    if (!rec) return null;
    const bytes = new Uint8Array(await fsp.readFile(this.inside(rec.file)));
    // Tệp trên đĩa bị sửa sau khi cài → không dùng.
    if (sha256Hex(bytes) !== rec.sha256) throw new TakiError("INVALID_FILE", "templateHash");
    return { record: rec, bytes };
  }
}
