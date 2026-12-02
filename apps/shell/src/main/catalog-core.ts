import { createHash, createPublicKey, verify as cryptoVerify } from "node:crypto";
import { z } from "zod";
import { TakiError } from "@taki/core";

/**
 * TPL-01 · Kho mẫu trực tuyến — phần thuần (không mạng, không đĩa).
 * Danh mục = catalog.json + catalog.json.sig (Ed25519 trên đúng byte của catalog.json, base64).
 * Xem docs/P2_DAC_TA.md §2.
 */

export const CATALOG_LIMITS = {
  catalogBytes: 1024 * 1024,
  sigBytes: 4096,
  templateBytes: 20 * 1024 * 1024,
  previewBytes: 2 * 1024 * 1024,
  maxRedirects: 5,
  timeoutMs: 30_000,
  maxTemplates: 500,
} as const;

export const TEMPLATE_KINDS = ["docx", "xlsx", "pptx"] as const;
export type TemplateKind = (typeof TEMPLATE_KINDS)[number];

/** Khóa công khai Ed25519 thô 32 byte, base64 (44 ký tự, kết thúc "="). */
export const RawKeySchema = z.string().regex(/^[A-Za-z0-9+/]{43}=$/, "khóa Ed25519 base64 (32 byte)");

/** Phiên bản dạng số chấm (≤4 thành phần), cho phép hậu tố semver "-beta.1" và "+build". */
export const VERSION_RE = /^\d{1,6}(\.\d{1,6}){0,3}(-[0-9A-Za-z-]{1,20}(\.[0-9A-Za-z-]{1,20}){0,4})?(\+[0-9A-Za-z.-]{1,40})?$/;

const FieldSchema = z
  .object({
    key: z.string().regex(/^[A-Za-z0-9_.-]{1,64}$/),
    label: z.string().min(1).max(200),
    type: z.enum(["text", "date", "number", "image", "taxCode", "email"]),
    required: z.boolean(),
    source: z.enum(["profile", "document"]),
    default: z.string().max(200).optional(),
  })
  .strip();

const EntrySchema = z
  .object({
    id: z.string().regex(/^[a-z0-9][a-z0-9-]{0,63}$/, "id chỉ gồm a-z, 0-9, '-'"),
    version: z.string().regex(VERSION_RE, "phiên bản dạng 1.2.3 (có thể kèm -beta.1)"),
    name: z.string().min(1).max(200),
    category: z.string().min(1).max(100).default("Khác"),
    kind: z.enum(TEMPLATE_KINDS),
    description: z.string().max(2000).default(""),
    file: z.string().min(1).max(2048),
    sha256: z.string().regex(/^[0-9a-fA-F]{64}$/).transform((s) => s.toLowerCase()),
    size: z.number().int().positive().max(CATALOG_LIMITS.templateBytes),
    preview: z.string().min(1).max(2048).optional(),
    fields: z.array(FieldSchema).max(200).optional(),
  })
  .strip();

export const CatalogSchema = z
  .object({
    schemaVersion: z.literal(1),
    name: z.string().min(1).max(200),
    publisher: z.string().max(200).optional(),
    updated: z.string().max(40).optional(),
    /** Khóa công khai của nhà phát hành — chỉ dùng để hiện dấu vân tay khi người dùng thêm danh mục (TOFU). */
    publicKey: RawKeySchema.optional(),
    /** Từng mục được kiểm riêng: mục sai bị bỏ qua (kèm lý do), không làm hỏng cả danh mục. */
    templates: z.array(z.unknown()).max(CATALOG_LIMITS.maxTemplates),
  })
  .strip();

export type CatalogEntry = z.infer<typeof EntrySchema>;
export interface SkippedEntry {
  index: number;
  id?: string;
  reason: string;
}
export type Catalog = Omit<z.infer<typeof CatalogSchema>, "templates"> & { templates: CatalogEntry[]; skipped: SkippedEntry[] };

const fail = (detail: string): never => {
  throw new TakiError("INVALID_FILE", detail);
};

/** Phân tích catalog.json; mục trùng id → lỗi (không đoán bản nào đúng). */
export function parseCatalog(bytes: Uint8Array): Catalog {
  if (bytes.byteLength > CATALOG_LIMITS.catalogBytes) fail("catalogTooLarge");
  let raw: unknown;
  try {
    raw = JSON.parse(new TextDecoder("utf-8", { fatal: true }).decode(bytes).replace(/^﻿/, ""));
  } catch {
    fail("catalogJson");
  }
  const r = CatalogSchema.safeParse(raw);
  if (!r.success) {
    const i = r.error.issues[0];
    throw new TakiError("INVALID_FILE", `catalogSchema:${i.path.join(".")}: ${i.message}`);
  }
  const templates: CatalogEntry[] = [];
  const skipped: SkippedEntry[] = [];
  r.data.templates.forEach((raw, index) => {
    const e = EntrySchema.safeParse(raw);
    if (e.success) {
      templates.push(e.data);
      return;
    }
    const i = e.error.issues[0];
    const id = raw && typeof raw === "object" && typeof (raw as { id?: unknown }).id === "string" ? String((raw as { id: string }).id).slice(0, 64) : undefined;
    skipped.push({ index, ...(id ? { id } : {}), reason: `${i.path.join(".")}: ${i.message}` });
  });
  // Trùng id → lỗi cả danh mục (không đoán bản nào đúng).
  const seen = new Set<string>();
  for (const t of templates) {
    if (seen.has(t.id)) fail(`catalogDuplicate:${t.id}`);
    seen.add(t.id);
  }
  return { ...r.data, templates, skipped };
}

const SPKI_PREFIX = Buffer.from("302a300506032b6570032100", "hex");

/** Khóa thô 32 byte (base64) → KeyObject. Khóa sai dạng → null. */
export function publicKeyFromRaw(b64: string) {
  if (!RawKeySchema.safeParse(b64).success) return null;
  const raw = Buffer.from(b64, "base64");
  if (raw.length !== 32) return null;
  try {
    return createPublicKey({ key: Buffer.concat([SPKI_PREFIX, raw]), format: "der", type: "spki" });
  } catch {
    return null;
  }
}

/** Giải mã nội dung tệp .sig (base64, cho phép khoảng trắng/xuống dòng). */
export function decodeSignature(sigText: Uint8Array): Buffer | null {
  if (sigText.byteLength > CATALOG_LIMITS.sigBytes) return null;
  const s = new TextDecoder().decode(sigText).replace(/\s+/g, "");
  if (!/^[A-Za-z0-9+/]+={0,2}$/.test(s)) return null;
  const b = Buffer.from(s, "base64");
  return b.length === 64 ? b : null;
}

/** Trả về khóa (base64) đầu tiên xác thực được chữ ký; không khóa nào khớp → null. */
export function verifyCatalogSignature(catalog: Uint8Array, sig: Uint8Array, keys: readonly string[]): string | null {
  const s = decodeSignature(sig);
  if (!s) return null;
  for (const k of keys) {
    const key = publicKeyFromRaw(k);
    if (!key) continue;
    try {
      if (cryptoVerify(null, catalog, key, s)) return k;
    } catch {
      /* khóa hỏng → thử khóa khác */
    }
  }
  return null;
}

/** Dấu vân tay để người dùng đối chiếu: 16 byte đầu SHA-256 của khóa thô, nhóm 4 ký tự hex. */
export function keyFingerprint(b64: string): string {
  const hex = createHash("sha256").update(Buffer.from(b64, "base64")).digest("hex").slice(0, 32).toUpperCase();
  return hex.match(/.{4}/g)!.join(" ");
}

export function sha256Hex(b: Uint8Array): string {
  return createHash("sha256").update(b).digest("hex");
}

/**
 * So sánh phiên bản: 1.10 > 1.9; thiếu thành phần = 0; theo semver, bản phát hành > bản thử
 * (1.0.0 > 1.0.0-rc.1), định danh thử so số theo số, chữ theo thứ tự ASCII; "+build" bị bỏ qua.
 */
export function compareVersions(a: string, b: string): number {
  const split = (v: string) => {
    const core = v.split("+")[0];
    const dash = core.indexOf("-");
    return { nums: (dash < 0 ? core : core.slice(0, dash)).split(".").map((x) => parseInt(x, 10) || 0), pre: dash < 0 ? null : core.slice(dash + 1).split(".") };
  };
  const A = split(a);
  const B = split(b);
  for (let i = 0; i < Math.max(A.nums.length, B.nums.length); i++) {
    const d = (A.nums[i] ?? 0) - (B.nums[i] ?? 0);
    if (d) return d < 0 ? -1 : 1;
  }
  if (!A.pre || !B.pre) return A.pre === B.pre ? 0 : A.pre ? -1 : 1;
  for (let i = 0; i < Math.max(A.pre.length, B.pre.length); i++) {
    const x = A.pre[i];
    const y = B.pre[i];
    if (x === undefined) return -1;
    if (y === undefined) return 1;
    const nx = /^\d+$/.test(x);
    const ny = /^\d+$/.test(y);
    if (nx && ny) {
      const d = parseInt(x, 10) - parseInt(y, 10);
      if (d) return d < 0 ? -1 : 1;
    } else if (nx !== ny) return nx ? -1 : 1;
    else if (x !== y) return x < y ? -1 : 1;
  }
  return 0;
}

const LOOPBACK = new Set(["localhost", "127.0.0.1", "[::1]", "::1"]);

export function isLoopbackHost(hostname: string): boolean {
  return LOOPBACK.has(hostname.toLowerCase()) || /^127\.\d{1,3}\.\d{1,3}\.\d{1,3}$/.test(hostname);
}

/**
 * Kiểm URL được phép tải: https; http chỉ tới loopback; không chứa tên/mật khẩu.
 * Ném TakiError PERMISSION_DENIED với detail ổn định để giao diện dịch.
 */
export function checkFetchUrl(input: string | URL): URL {
  let u: URL;
  try {
    u = new URL(String(input));
  } catch {
    throw new TakiError("PERMISSION_DENIED", "catalogBadUrl");
  }
  if (u.username || u.password) throw new TakiError("PERMISSION_DENIED", "catalogUrlUserinfo");
  if (u.protocol === "https:") return u;
  if (u.protocol === "http:" && isLoopbackHost(u.hostname)) return u;
  throw new TakiError("PERMISSION_DENIED", u.protocol === "http:" ? "catalogInsecureHttp" : "catalogBadUrl");
}

/** IPv4 dạng 4 byte có thuộc dải không công cộng không (loopback, riêng, link-local, CGNAT, 0/8, đa hướng/dự trữ). */
function privateV4(a: number, b: number): boolean {
  return a === 0 || a === 10 || a === 127 || (a === 169 && b === 254) || (a === 172 && b >= 16 && b <= 31) || (a === 192 && b === 168) || (a === 100 && b >= 64 && b <= 127) || a >= 224;
}

/** Phân tích IPv6 (kể cả "::" và đuôi IPv4 chấm) thành 16 byte; sai cú pháp → null. */
export function parseIPv6(h: string): Uint8Array | null {
  let s = h.toLowerCase();
  const pct = s.indexOf("%");
  if (pct >= 0) s = s.slice(0, pct);
  let tail: number[] = [];
  const v4 = /(\d{1,3})\.(\d{1,3})\.(\d{1,3})\.(\d{1,3})$/.exec(s);
  if (v4) {
    const parts = v4.slice(1).map(Number);
    if (parts.some((n) => n > 255)) return null;
    tail = [(parts[0] << 8) | parts[1], (parts[2] << 8) | parts[3]];
    s = s.slice(0, v4.index) + "0:0";
    tail = tail.length ? tail : [];
  }
  const dbl = s.split("::");
  if (dbl.length > 2) return null;
  const grp = (x: string) => (x ? x.split(":") : []);
  const head = grp(dbl[0]);
  const rest = dbl.length === 2 ? grp(dbl[1]) : [];
  const need = 8 - head.length - rest.length;
  if ((dbl.length === 1 && need !== 0) || need < 0) return null;
  const all = [...head, ...Array(dbl.length === 2 ? need : 0).fill("0"), ...rest];
  if (all.length !== 8) return null;
  const words = all.map((g) => (/^[0-9a-f]{1,4}$/.test(g) ? parseInt(g, 16) : NaN));
  if (words.some((n) => Number.isNaN(n))) return null;
  if (tail.length) {
    words[6] = tail[0];
    words[7] = tail[1];
  }
  const out = new Uint8Array(16);
  words.forEach((w, i) => {
    out[i * 2] = w >> 8;
    out[i * 2 + 1] = w & 255;
  });
  return out;
}

/** IPv6 không công cộng — kể cả các dạng nhúng IPv4 trỏ vào mạng nội bộ. */
function privateV6(b: Uint8Array): boolean {
  const zero = (from: number, to: number) => b.slice(from, to).every((x) => x === 0);
  const v4At = (i: number) => privateV4(b[i], b[i + 1]);
  // ::, ::1, IPv4-compatible ::/96 (đã bỏ — coi là nội bộ)
  if (zero(0, 12)) return true;
  // ::ffff:a.b.c.d (ánh xạ) và ::ffff:0:a.b.c.d (SIIT)
  if (zero(0, 10) && b[10] === 0xff && b[11] === 0xff) return true;
  if (zero(0, 8) && b[8] === 0xff && b[9] === 0xff && b[10] === 0 && b[11] === 0) return true;
  // NAT64 64:ff9b::/96 → xét IPv4 nhúng; 64:ff9b:1::/48 (dùng cục bộ) → nội bộ
  if (b[0] === 0x00 && b[1] === 0x64 && b[2] === 0xff && b[3] === 0x9b) {
    if (b[4] === 0 && b[5] === 1) return true;
    if (zero(4, 12)) return v4At(12);
  }
  // 6to4 2002::/16 → IPv4 nhúng ở byte 2–5
  if (b[0] === 0x20 && b[1] === 0x02) return v4At(2);
  // Teredo 2001:0::/32 → luôn coi là nội bộ (đường hầm, có thể trỏ vào mạng riêng)
  if (b[0] === 0x20 && b[1] === 0x01 && b[2] === 0 && b[3] === 0) return true;
  // Tài liệu 2001:db8::/32, loại bỏ 100::/64
  if (b[0] === 0x20 && b[1] === 0x01 && b[2] === 0x0d && b[3] === 0xb8) return true;
  if (b[0] === 0x01 && b[1] === 0x00 && zero(2, 8)) return true;
  // ISATAP: định danh giao diện ::0:5efe:a.b.c.d hoặc ::200:5efe:a.b.c.d → xét IPv4 nhúng
  if ((b[8] === 0 || b[8] === 0x02) && b[9] === 0 && b[10] === 0x5e && b[11] === 0xfe && v4At(12)) return true;
  // ULA fc00::/7, link-local fe80::/10, site-local fec0::/10 (đã bỏ), đa hướng ff00::/8
  if ((b[0] & 0xfe) === 0xfc) return true;
  if (b[0] === 0xfe && (b[1] & 0xc0) === 0x80) return true;
  if (b[0] === 0xfe && (b[1] & 0xc0) === 0xc0) return true;
  if (b[0] === 0xff) return true;
  return false;
}

/**
 * Máy "nội bộ": loopback, mạng riêng, link-local, CGNAT, "localhost"/".localhost", ".local", và mọi dạng IPv6
 * không công cộng (ULA, link/site-local, đa hướng, ánh xạ/tương thích IPv4, NAT64/6to4/ISATAP nhúng IPv4 nội bộ, Teredo).
 * Chỉ xét dạng chữ của host (phân giải DNS do lớp tải netfetch.ts làm và gọi lại hàm này cho từng địa chỉ).
 */
export function isPrivateHost(hostname: string): boolean {
  let h = hostname.toLowerCase().replace(/\.$/, "");
  if (h.startsWith("[") && h.endsWith("]")) h = h.slice(1, -1);
  if (h === "localhost" || h.endsWith(".localhost") || h.endsWith(".local") || h === "") return true;
  const v4 = /^(\d{1,3})\.(\d{1,3})\.(\d{1,3})\.(\d{1,3})$/.exec(h);
  if (v4) return privateV4(Number(v4[1]), Number(v4[2]));
  if (h.includes(":")) {
    const b = parseIPv6(h);
    // Không phân tích được → không tin (coi là nội bộ).
    return !b || privateV6(b);
  }
  return false;
}

/**
 * Tham chiếu (tệp, ảnh, chuyển hướng) đi từ `base`: danh mục https thì tham chiếu phải https;
 * danh mục ở máy công cộng thì tham chiếu không được trỏ vào máy nội bộ (tránh dùng ứng dụng dò mạng nội bộ).
 */
export function checkRef(base: URL, target: URL): URL {
  const t = checkFetchUrl(target);
  if (base.protocol === "https:" && t.protocol !== "https:") throw new TakiError("PERMISSION_DENIED", "catalogRefInsecure");
  if (!isPrivateHost(base.hostname) && isPrivateHost(t.hostname)) throw new TakiError("PERMISSION_DENIED", "catalogRefPrivate");
  return t;
}

/** URL tệp/ảnh trong danh mục: tương đối theo vị trí cuối của catalog.json (sau chuyển hướng) hoặc tuyệt đối. */
export function resolveRef(catalogUrl: string, ref: string): URL {
  let base: URL;
  let u: URL;
  try {
    base = new URL(catalogUrl);
    u = new URL(ref, base);
  } catch {
    throw new TakiError("PERMISSION_DENIED", "catalogBadUrl");
  }
  return checkRef(base, u);
}

/** URL chữ ký: thêm ".sig" vào đường dẫn, giữ nguyên query (…/catalog.json?v=1 → …/catalog.json.sig?v=1). */
export function sigUrlOf(catalogUrl: string): string {
  const u = new URL(catalogUrl);
  u.hash = "";
  u.pathname += ".sig";
  return u.toString();
}

/** Chuẩn hóa URL danh mục để so sánh/lưu (bỏ fragment). */
export function normalizeCatalogUrl(input: string): string {
  const u = checkFetchUrl(input);
  u.hash = "";
  return u.toString();
}

/** Khóa ngắn ổn định cho một danh mục (đặt tên tệp đệm, tiền tố id mẫu đã cài). */
export function catalogKey(url: string): string {
  return createHash("sha256").update(url).digest("hex").slice(0, 12);
}

/** Id bản ghi mẫu đã cài — không đụng id mẫu có sẵn (có "@"). */
export function installedTemplateId(catalogUrl: string, entryId: string): string {
  return `${entryId}@${catalogKey(catalogUrl)}`;
}

const MAIN_PART: Record<TemplateKind, { part: string; type: RegExp }> = {
  docx: { part: "/word/document.xml", type: /^application\/vnd\.openxmlformats-officedocument\.wordprocessingml\.(document|template)\.main\+xml$/ },
  xlsx: { part: "/xl/workbook.xml", type: /^application\/vnd\.openxmlformats-officedocument\.spreadsheetml\.(sheet|template)\.main\+xml$/ },
  pptx: { part: "/ppt/presentation.xml", type: /^application\/vnd\.openxmlformats-officedocument\.presentationml\.(presentation|template|slideshow)\.main\+xml$/ },
};

/**
 * Kiểm [Content_Types].xml: phần chính đúng loại, không có kiểu macroEnabled / vbaProject / ActiveX.
 * Trả về mã lỗi (detail) hoặc null nếu ổn.
 */
export function checkContentTypes(xml: string, kind: TemplateKind): string | null {
  if (/macroEnabled|vbaProject|ms-office\.activeX|vnd\.ms-office\.vba/i.test(xml)) return "templateMacro";
  const want = MAIN_PART[kind];
  const re = /<Override\b[^>]*>/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(xml))) {
    const part = /PartName="([^"]+)"/.exec(m[0])?.[1];
    const type = /ContentType="([^"]+)"/.exec(m[0])?.[1];
    if (part?.toLowerCase() === want.part && type) return want.type.test(type) ? null : "templateWrongKind";
  }
  return "templateWrongKind";
}

/** Kích thước tối đa (mỗi chiều) của ảnh xem trước — chặn ảnh "bom giải nén" nhỏ về byte nhưng khổng lồ về điểm ảnh. */
export const MAX_PREVIEW_PIXELS = 4096;

/** Đọc kích thước ảnh PNG/JPEG/WebP từ phần đầu tệp; không đọc được → null. */
export function imageSize(b: Uint8Array): { mime: string; width: number; height: number } | null {
  const be32 = (o: number) => ((b[o] << 24) >>> 0) + (b[o + 1] << 16) + (b[o + 2] << 8) + b[o + 3];
  const le16 = (o: number) => b[o] | (b[o + 1] << 8);
  const le24 = (o: number) => b[o] | (b[o + 1] << 8) | (b[o + 2] << 16);
  if (b.length >= 24 && b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47 && String.fromCharCode(...b.subarray(12, 16)) === "IHDR") return { mime: "image/png", width: be32(16), height: be32(20) };
  if (b.length > 4 && b[0] === 0xff && b[1] === 0xd8 && b[2] === 0xff) {
    let o = 2;
    while (o + 9 < b.length) {
      if (b[o] !== 0xff) return null;
      const marker = b[o + 1];
      if (marker === 0xff) {
        o++;
        continue;
      }
      if (marker === 0xd8 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) {
        o += 2;
        continue;
      }
      const len = (b[o + 2] << 8) | b[o + 3];
      // SOF0..SOF15 trừ DHT(C4), JPG(C8), DAC(CC)
      if (marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc) return { mime: "image/jpeg", height: (b[o + 5] << 8) | b[o + 6], width: (b[o + 7] << 8) | b[o + 8] };
      if (len < 2) return null;
      o += 2 + len;
    }
    return null;
  }
  if (b.length >= 30 && String.fromCharCode(...b.subarray(0, 4)) === "RIFF" && String.fromCharCode(...b.subarray(8, 12)) === "WEBP") {
    const chunk = String.fromCharCode(...b.subarray(12, 16));
    if (chunk === "VP8 ") return { mime: "image/webp", width: le16(26) & 0x3fff, height: le16(28) & 0x3fff };
    if (chunk === "VP8L") {
      const bits = b[21] | (b[22] << 8) | (b[23] << 16) | (b[24] << 24);
      return { mime: "image/webp", width: (bits & 0x3fff) + 1, height: ((bits >>> 14) & 0x3fff) + 1 };
    }
    if (chunk === "VP8X") return { mime: "image/webp", width: le24(24) + 1, height: le24(27) + 1 };
  }
  return null;
}

/** Ảnh xem trước: chỉ PNG/JPEG/WebP theo chữ ký byte, kích thước ≤ 4096×4096 → data URL. */
export function previewDataUrl(bytes: Uint8Array): string | null {
  const s = imageSize(bytes);
  if (!s || s.width < 1 || s.height < 1 || s.width > MAX_PREVIEW_PIXELS || s.height > MAX_PREVIEW_PIXELS) return null;
  return `data:${s.mime};base64,${Buffer.from(bytes).toString("base64")}`;
}
