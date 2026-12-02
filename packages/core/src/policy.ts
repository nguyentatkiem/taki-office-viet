import { z } from "zod";
import { CAPABILITIES } from "./capabilities";

/**
 * Chính sách tổ chức (P2 · ORG-01) — tệp JSON do IT đặt ở vị trí chỉ quản trị viên ghi được.
 * Không có máy chủ: quyền tin cậy đến từ quyền ghi của hệ điều hành lên thư mục chính sách.
 *
 * Nguyên tắc "hỏng thì đóng": một mục (ai, templates, sync, collab…) sai kiểu sẽ được thay bằng
 * giá trị hạn chế nhất của mục đó và báo lỗi, thay vì bỏ qua (bỏ qua = nới quyền ngoài ý muốn).
 * Mục cấp ngoài không biết được bỏ qua và báo cảnh báo (bản cũ đọc chính sách của bản mới).
 * Khóa không biết BÊN TRONG một mục (ví dụ `ai.enable` gõ nhầm `enabled`) làm mục đó hỏng → đóng:
 * gõ nhầm tên khóa hạn chế mà chỉ bỏ qua thì chính sách âm thầm mất tác dụng.
 */

export const POLICY_SCHEMA_VERSION = 1;

const AiProvider = z.enum(["ollama", "openai-compatible", "anthropic"]);
const Origin = z.string().regex(/^https?:\/\/[^/?#@\s]+$/i, "origin dạng scheme://host[:port]");

const AiSection = z
  .object({
    /** false: tắt hẳn Trợ lý AI (ẩn nhập khóa, nút AI tắt kèm lý do). */
    enabled: z.boolean().optional(),
    allowedProviders: z.array(AiProvider).max(3).optional(),
    /** Chỉ được gửi tới các origin này (khớp chính xác). Không có khóa: không giới hạn theo origin; danh sách rỗng `[]`: chặn mọi origin. */
    allowedOrigins: z.array(Origin).max(50).optional(),
    /** false: chỉ cho phép máy chủ trên máy này (loopback). */
    allowCloud: z.boolean().optional(),
  })
  .strict();

const Catalog = z.object({ name: z.string().min(1).max(100), url: z.string().url().max(2048) }).strict();
const TemplatesSection = z
  .object({
    /** false: tắt kho mẫu trực tuyến. */
    allowOnline: z.boolean().optional(),
    /** Danh mục do tổ chức chỉ định (thay danh mục mặc định). */
    catalogs: z.array(Catalog).max(20).optional(),
    /** false: người dùng không được tự thêm danh mục. */
    allowUserCatalogs: z.boolean().optional(),
    /** Khóa công khai Ed25519 (base64, 32 byte thô) được tin để ký danh mục. */
    trustedKeys: z.array(z.string().regex(/^[A-Za-z0-9+/]{43}=$/)).max(20).optional(),
  })
  .strict();

const SyncSection = z
  .object({
    enabled: z.boolean().optional(),
    /** Thư mục đồng bộ bắt buộc; cho phép %USERNAME%, %HOME%, ~ ở đầu. */
    folder: z.string().min(1).max(1024).optional(),
    allowUserFolder: z.boolean().optional(),
  })
  .strict();

const CollabSection = z
  .object({
    enabled: z.boolean().optional(),
    /** Khóa sửa coi là bỏ rơi sau số phút không cập nhật (2–120). */
    staleLockMinutes: z.number().int().min(2).max(120).optional(),
    /** Bắt buộc mở chỉ đọc khi người khác đang giữ khóa (không có "Vẫn sửa"). */
    enforceLocks: z.boolean().optional(),
  })
  .strict();

const ProfileSection = z
  .object({
    /** Hồ sơ doanh nghiệp do tổ chức cấp (chỉ đọc trong ứng dụng). Trường là chuỗi. */
    profiles: z.array(z.record(z.string().max(64), z.string().max(2000))).max(20).optional(),
    /** true: người dùng không được tạo/sửa hồ sơ riêng. */
    locked: z.boolean().optional(),
  })
  .strict();

const SettingsSection = z
  .object({
    /** Giá trị ép buộc cho một số cài đặt (người dùng không đổi được). */
    autosaveRecoverySeconds: z.number().int().min(5).max(600).optional(),
    outputFolder: z.string().min(1).max(1024).optional(),
    locale: z.enum(["vi", "en"]).optional(),
  })
  .strict();

/** Mỗi phần tử được kiểm riêng trong parsePolicy (một ID sai không làm mất cả danh sách). */
const FeaturesSection = z.object({ disabled: z.array(z.unknown()).max(200).optional() }).strict();
const IntegrationsSection = z.object({ allowMcpRegister: z.boolean().optional() }).strict();
const OrgSection = z.object({ name: z.string().min(1).max(200), supportContact: z.string().max(300).optional() }).strict();
const CAPABILITY_ID = /^[A-Z]+-\d{2}$/;

export const POLICY_SECTIONS = {
  organization: OrgSection,
  ai: AiSection,
  templates: TemplatesSection,
  sync: SyncSection,
  collab: CollabSection,
  profile: ProfileSection,
  settings: SettingsSection,
  features: FeaturesSection,
  integrations: IntegrationsSection,
} as const;

export interface OrgPolicy {
  schemaVersion: number;
  organization?: z.infer<typeof OrgSection>;
  ai?: z.infer<typeof AiSection>;
  templates?: z.infer<typeof TemplatesSection>;
  sync?: z.infer<typeof SyncSection>;
  collab?: z.infer<typeof CollabSection>;
  profile?: z.infer<typeof ProfileSection>;
  settings?: z.infer<typeof SettingsSection>;
  features?: { disabled?: string[] };
  integrations?: z.infer<typeof IntegrationsSection>;
}

/** Giá trị hạn chế nhất của từng mục — dùng khi mục đó hỏng. */
const RESTRICTIVE: Required<Omit<OrgPolicy, "schemaVersion" | "organization" | "profile" | "settings" | "features">> & Pick<OrgPolicy, "profile"> = {
  ai: { enabled: false },
  templates: { allowOnline: false, allowUserCatalogs: false },
  sync: { enabled: false },
  collab: { enabled: true, enforceLocks: true },
  integrations: { allowMcpRegister: false },
  profile: { locked: true },
};

export interface PolicyState {
  /** Không có tệp chính sách: mọi thứ theo cài đặt người dùng. */
  present: boolean;
  /** Đường dẫn tệp đã đọc (để hiển thị). */
  source: string | null;
  policy: OrgPolicy;
  /** Lỗi làm một mục bị thay bằng giá trị hạn chế. */
  errors: string[];
  /** Cảnh báo không ảnh hưởng (khóa lạ, phiên bản mới hơn). */
  warnings: string[];
}

export const NO_POLICY: PolicyState = { present: false, source: null, policy: { schemaVersion: POLICY_SCHEMA_VERSION }, errors: [], warnings: [] };

/**
 * Giải mã byte tệp chính sách: UTF-8 (có/không BOM), UTF-16LE/BE có BOM (mặc định của
 * PowerShell 5.1 `Out-File`/`>`). Không có BOM mà trông như UTF-16 (byte 0 xen kẽ) cũng nhận.
 */
export function decodePolicyBytes(b: Uint8Array): string {
  if (b.length >= 2 && b[0] === 0xff && b[1] === 0xfe) return new TextDecoder("utf-16le").decode(b.subarray(2));
  if (b.length >= 2 && b[0] === 0xfe && b[1] === 0xff) return new TextDecoder("utf-16be").decode(b.subarray(2));
  if (b.length >= 4 && b[0] !== 0 && b[1] === 0 && b[3] === 0) return new TextDecoder("utf-16le").decode(b);
  if (b.length >= 4 && b[0] === 0 && b[1] !== 0 && b[2] === 0) return new TextDecoder("utf-16be").decode(b);
  return new TextDecoder("utf-8").decode(b);
}

/** Phân tích nội dung tệp chính sách. Không bao giờ ném lỗi. */
export function parsePolicy(text: string, source: string | null = null): PolicyState {
  const errors: string[] = [];
  const warnings: string[] = [];
  let raw: unknown;
  try {
    raw = JSON.parse(text.replace(/^﻿/, ""));
  } catch (e) {
    raw = undefined;
    errors.push(`JSON không hợp lệ: ${(e as Error).message}`);
  }
  if (!raw || typeof raw !== "object" || Array.isArray(raw)) {
    if (!errors.length) errors.push("Tệp chính sách phải là một đối tượng JSON");
    // Toàn bộ tệp hỏng: áp giá trị hạn chế cho mọi mục có thể nới quyền.
    return { present: true, source, policy: { schemaVersion: POLICY_SCHEMA_VERSION, ...structuredClone(RESTRICTIVE) }, errors, warnings };
  }
  const obj = raw as Record<string, unknown>;
  const policy: OrgPolicy = { schemaVersion: POLICY_SCHEMA_VERSION };
  const ver = obj.schemaVersion;
  if (ver !== undefined && (typeof ver !== "number" || !Number.isInteger(ver))) errors.push("schemaVersion phải là số nguyên");
  else if (typeof ver === "number" && ver > POLICY_SCHEMA_VERSION) warnings.push(`Chính sách phiên bản ${ver} mới hơn bản ứng dụng (${POLICY_SCHEMA_VERSION}); chỉ áp dụng các mục đã biết`);
  for (const key of Object.keys(obj)) {
    if (key === "schemaVersion" || key === "$schema" || key === "$comment") continue;
    if (!(key in POLICY_SECTIONS)) {
      warnings.push(`Bỏ qua mục không biết: ${key}`);
      continue;
    }
    const k = key as keyof typeof POLICY_SECTIONS;
    const r = POLICY_SECTIONS[k].safeParse(obj[key]);
    if (r.success) {
      if (k === "features") {
        const f = parseFeatures(r.data as { disabled?: unknown[] }, errors, warnings);
        if (f) policy.features = f;
        continue;
      }
      (policy as unknown as Record<string, unknown>)[k] = r.data;
      continue;
    }
    const detail = r.error.issues.map((i) => describeIssue(key, i)).join("; ");
    errors.push(detail);
    if (k in RESTRICTIVE) (policy as unknown as Record<string, unknown>)[k] = structuredClone((RESTRICTIVE as Record<string, unknown>)[k]);
    else if (k === "features") {
      // Cấu trúc mục hỏng (khóa lạ, không phải mảng…): vẫn cứu các ID hợp lệ nếu có `disabled` là mảng.
      const d = (obj[key] as { disabled?: unknown } | null)?.disabled;
      const f = Array.isArray(d) ? parseFeatures({ disabled: d.slice(0, 200) }, errors, warnings) : undefined;
      if (f) policy.features = f;
      else errors.push("features hỏng: không tắt được năng lực nào — hãy sửa tệp chính sách");
    } else if (k === "settings") errors.push("settings hỏng: không ép giá trị cài đặt nào — hãy sửa tệp chính sách");
  }
  return { present: true, source, policy, errors, warnings };
}

function describeIssue(section: string, i: z.ZodIssue): string {
  const at = [section, ...i.path].join(".");
  if (i.code === "unrecognized_keys") return `${at}: khóa không biết ${i.keys.map((x) => `"${x}"`).join(", ")} (gõ nhầm tên khóa?) — mục "${section}" bị áp giá trị hạn chế`;
  return `${at}: ${i.message}`;
}

/** Kiểm từng ID: chuẩn hóa chữ hoa, bỏ phần tử sai (báo lỗi), ID không có trong bản này (báo cảnh báo). */
function parseFeatures(f: { disabled?: unknown[] }, errors: string[], warnings: string[]): { disabled?: string[] } | undefined {
  if (!f.disabled) return {};
  const known = new Set(CAPABILITIES.map((c) => c.id));
  const out: string[] = [];
  f.disabled.forEach((v, idx) => {
    const id = typeof v === "string" ? v.trim().toUpperCase() : null;
    if (!id || !CAPABILITY_ID.test(id)) {
      errors.push(`features.disabled.${idx}: ${JSON.stringify(v)} không phải ID năng lực (dạng ABC-01) — bỏ qua phần tử này`);
      return;
    }
    if (!known.has(id)) warnings.push(`features.disabled.${idx}: "${id}" không có trong bản này`);
    if (!out.includes(id)) out.push(id);
  });
  return { disabled: out };
}

/** Năng lực bị tổ chức tắt (ID registry). */
export function policyDisables(state: PolicyState, capabilityId: string): boolean {
  return !!state.policy.features?.disabled?.includes(capabilityId);
}
