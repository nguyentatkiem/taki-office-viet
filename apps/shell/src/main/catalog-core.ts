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
    version: z.string().regex(/^\d{1,6}(\.\d{1,6}){0,3}$/, "phiên bản dạng 1.2.3"),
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
    templates: z.array(EntrySchema).max(CATALOG_LIMITS.maxTemplates),
  })
  .strip();

export type Catalog = z.infer<typeof CatalogSchema>;
export type CatalogEntry = z.infer<typeof EntrySchema>;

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
  const seen = new Set<string>();
  for (const t of r.data.templates) {
    if (seen.has(t.id)) fail(`catalogDuplicate:${t.id}`);
    seen.add(t.id);
  }
  return r.data;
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

/** So sánh phiên bản dạng số chấm: 1.10 > 1.9; thiếu thành phần = 0. */
export function compareVersions(a: string, b: string): number {
  const pa = a.split(".").map((x) => parseInt(x, 10) || 0);
  const pb = b.split(".").map((x) => parseInt(x, 10) || 0);
  for (let i = 0; i < Math.max(pa.length, pb.length); i++) {
    const d = (pa[i] ?? 0) - (pb[i] ?? 0);
    if (d) return d < 0 ? -1 : 1;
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

/** URL tệp/ảnh trong danh mục: tương đối theo catalog.json hoặc tuyệt đối; cũng phải qua checkFetchUrl. */
export function resolveRef(catalogUrl: string, ref: string): URL {
  let u: URL;
  try {
    u = new URL(ref, catalogUrl);
  } catch {
    throw new TakiError("PERMISSION_DENIED", "catalogBadUrl");
  }
  return checkFetchUrl(u);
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

/** Ảnh xem trước: chỉ PNG/JPEG/WebP theo chữ ký byte → data URL. */
export function previewDataUrl(bytes: Uint8Array): string | null {
  const b = bytes;
  let mime: string | null = null;
  if (b.length > 8 && b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47) mime = "image/png";
  else if (b.length > 3 && b[0] === 0xff && b[1] === 0xd8 && b[2] === 0xff) mime = "image/jpeg";
  else if (b.length > 12 && String.fromCharCode(...b.subarray(0, 4)) === "RIFF" && String.fromCharCode(...b.subarray(8, 12)) === "WEBP") mime = "image/webp";
  if (!mime) return null;
  return `data:${mime};base64,${Buffer.from(b).toString("base64")}`;
}
