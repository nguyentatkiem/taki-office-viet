import type { DocFormat, EditorKind, SupportStatus } from "./formats";

export interface FileFingerprint {
  /** dev:ino trên POSIX; trên Windows ino vẫn có giá trị từ Node. */
  identity: string;
  size: number;
  mtimeMs: number;
  /** SHA-256 hex, tính khi cần so sánh chính xác. */
  hash?: string;
}

export interface DocumentRef {
  id: string;
  format: DocFormat;
  displayName: string;
  /** Đường dẫn hiển thị (chỉ trong UI local, không gửi ra ngoài). */
  path: string | null;
  fileGrantId: string | null;
  access: "read" | "readwrite";
  fingerprint: FileFingerprint | null;
  openedAt: number;
}

export type SessionState = "opening" | "clean" | "dirty" | "saving" | "readOnly" | "failed" | "conflict";

export interface SniffResult {
  format: DocFormat | null;
  status: SupportStatus;
  /** Khóa i18n giải thích trạng thái. */
  reasonKey?: string;
  warnings: string[];
}

export interface RecentEntry {
  path: string;
  name: string;
  format: DocFormat;
  openedAt: number;
  pinned: boolean;
  missing?: boolean;
  size?: number;
  mtimeMs?: number;
}

export interface UserSettings {
  schemaVersion: number;
  locale: "vi" | "en";
  theme: "system" | "light" | "dark";
  restoreSession: boolean;
  outputFolder: string | null;
  nativeMenu: boolean;
  autosaveRecoverySeconds: number;
  aiConfig: AiConfig;
  /** COLLAB-01: tên hiển thị cho người khác thấy khi mở cùng tệp; rỗng/thiếu = tên người dùng hệ điều hành. */
  displayName?: string;
}

export type AiProviderId = "ollama" | "openai-compatible" | "anthropic";

/** Cấu hình Trợ lý AI (AG-04). Khóa API KHÔNG nằm ở đây — lưu riêng bằng safeStorage. */
export interface AiConfig {
  enabled: boolean;
  provider: AiProviderId;
  baseUrl?: string;
  model?: string;
  /** Người dùng đã đồng ý gửi phần nội dung được chọn tới nhà cung cấp đám mây. */
  cloudConsent: boolean;
  /** Origin (scheme://host:port) mà người dùng đã đồng ý gửi tới — chỉ tiến trình Main đặt giá trị này. */
  consentOrigin?: string;
  /** Thời gian chờ phản hồi (giây, 30–600). Mặc định: 180 trên máy, 90 đám mây. */
  timeoutSec?: number;
}

export const DEFAULT_AI_CONFIG: AiConfig = { enabled: false, provider: "ollama", baseUrl: "http://127.0.0.1:11434", model: "", cloudConsent: false };

export const DEFAULT_SETTINGS: UserSettings = {
  schemaVersion: 1,
  locale: "vi",
  theme: "system",
  restoreSession: true,
  outputFolder: null,
  nativeMenu: true,
  autosaveRecoverySeconds: 15,
  aiConfig: { enabled: false, provider: "ollama", baseUrl: "http://127.0.0.1:11434", model: "", cloudConsent: false },
};

export interface RecoverySnapshotMeta {
  docId: string;
  revision: number;
  time: number;
  checksum: string;
  format: DocFormat;
  displayName: string;
  sourcePath: string | null;
  sourceFingerprint: FileFingerprint | null;
  size: number;
}

export interface TemplateRecord {
  id: string;
  version: string;
  format: DocFormat;
  locale: "vi";
  category: string;
  title: string;
  description: string;
  file: string;
  /** HTML xem trước tĩnh (không script) cho thẻ trong Kho mẫu. */
  previewHtml?: string;
  /** TPL-01: "online" = cài từ kho mẫu trực tuyến; không có = mẫu có sẵn trong bản cài. */
  source?: "bundled" | "online";
  /** TPL-01: tên danh mục nguồn (mẫu cài trực tuyến). */
  catalogName?: string;
  /** TPL-01: ảnh xem trước dạng data: URL (PNG/JPEG/WebP đã kiểm chữ ký byte). */
  previewImage?: string;
}

export type JobState = "queued" | "running" | "succeeded" | "failed" | "canceled";

export interface EditorInfo {
  kind: EditorKind;
}
