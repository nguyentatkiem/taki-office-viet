import { z } from "zod";

/**
 * Chính sách tổ chức (P2 · ORG-01) — tệp JSON do IT đặt ở vị trí chỉ quản trị viên ghi được.
 * Không có máy chủ: quyền tin cậy đến từ quyền ghi của hệ điều hành lên thư mục chính sách.
 *
 * Nguyên tắc "hỏng thì đóng": một mục (ai, templates, sync, collab…) sai kiểu sẽ được thay bằng
 * giá trị hạn chế nhất của mục đó và báo lỗi, thay vì bỏ qua (bỏ qua = nới quyền ngoài ý muốn).
 * Khóa không biết được bỏ qua và báo cảnh báo (bản cũ đọc chính sách của bản mới).
 */

export const POLICY_SCHEMA_VERSION = 1;

const AiProvider = z.enum(["ollama", "openai-compatible", "anthropic"]);
const Origin = z.string().regex(/^https?:\/\/[^/?#@\s]+$/i, "origin dạng scheme://host[:port]");

const AiSection = z
  .object({
    /** false: tắt hẳn Trợ lý AI (ẩn nhập khóa, nút AI tắt kèm lý do). */
    enabled: z.boolean().optional(),
    allowedProviders: z.array(AiProvider).max(3).optional(),
    /** Chỉ được gửi tới các origin này (khớp chính xác). Bỏ trống: không giới hạn theo origin. */
    allowedOrigins: z.array(Origin).max(50).optional(),
    /** false: chỉ cho phép máy chủ trên máy này (loopback). */
    allowCloud: z.boolean().optional(),
  })
  .strip();

const Catalog = z.object({ name: z.string().min(1).max(100), url: z.string().url().max(2048) }).strip();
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
  .strip();

const SyncSection = z
  .object({
    enabled: z.boolean().optional(),
    /** Thư mục đồng bộ bắt buộc; cho phép %USERNAME%, %HOME%, ~ ở đầu. */
    folder: z.string().min(1).max(1024).optional(),
    allowUserFolder: z.boolean().optional(),
  })
  .strip();

const CollabSection = z
  .object({
    enabled: z.boolean().optional(),
    /** Khóa sửa coi là bỏ rơi sau số phút không cập nhật (2–120). */
    staleLockMinutes: z.number().int().min(2).max(120).optional(),
    /** Bắt buộc mở chỉ đọc khi người khác đang giữ khóa (không có "Vẫn sửa"). */
    enforceLocks: z.boolean().optional(),
  })
  .strip();

const ProfileSection = z
  .object({
    /** Hồ sơ doanh nghiệp do tổ chức cấp (chỉ đọc trong ứng dụng). Trường là chuỗi. */
    profiles: z.array(z.record(z.string().max(64), z.string().max(2000))).max(20).optional(),
    /** true: người dùng không được tạo/sửa hồ sơ riêng. */
    locked: z.boolean().optional(),
  })
  .strip();

const SettingsSection = z
  .object({
    /** Giá trị ép buộc cho một số cài đặt (người dùng không đổi được). */
    autosaveRecoverySeconds: z.number().int().min(5).max(600).optional(),
    outputFolder: z.string().min(1).max(1024).optional(),
    locale: z.enum(["vi", "en"]).optional(),
  })
  .strip();

const FeaturesSection = z.object({ disabled: z.array(z.string().regex(/^[A-Z]+-\d{2}$/)).max(200).optional() }).strip();
const IntegrationsSection = z.object({ allowMcpRegister: z.boolean().optional() }).strip();
const OrgSection = z.object({ name: z.string().min(1).max(200), supportContact: z.string().max(300).optional() }).strip();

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
  features?: z.infer<typeof FeaturesSection>;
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
      (policy as unknown as Record<string, unknown>)[k] = r.data;
      continue;
    }
    const detail = r.error.issues.map((i) => `${[key, ...i.path].join(".")}: ${i.message}`).join("; ");
    errors.push(detail);
    if (k in RESTRICTIVE) (policy as unknown as Record<string, unknown>)[k] = structuredClone((RESTRICTIVE as Record<string, unknown>)[k]);
    else if (k === "features") errors.push("features hỏng: không tắt được năng lực nào — hãy sửa tệp chính sách");
  }
  return { present: true, source, policy, errors, warnings };
}

/** Năng lực bị tổ chức tắt (ID registry). */
export function policyDisables(state: PolicyState, capabilityId: string): boolean {
  return !!state.policy.features?.disabled?.includes(capabilityId);
}
