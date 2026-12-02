import type { DocFormat, ExportFormat } from "@taki/core";
import type { ComponentType } from "react";
import type { ToastKind } from "./editor";

/** Dịch vụ shell cung cấp cho một công cụ (tab công cụ: Công cụ tiếng Việt, Hồ sơ & điền mẫu, Đối soát…). */
export interface ToolHost {
  /** Mở bytes thành tab tài liệu mới chưa đặt tên (người dùng tự Lưu). */
  openDocument(format: DocFormat, bytes: Uint8Array, displayName: string): Promise<void>;
  /** Lưu bytes qua hộp thoại của Main (luôn tạo tệp mới, không ghi đè ngầm). Trả về false nếu hủy/lỗi. */
  saveOutput(format: DocFormat | ExportFormat, bytes: Uint8Array, suggestedName: string): Promise<boolean>;
  notify(message: string, kind?: ToastKind): void;
  confirm(message: string, opts?: { title?: string; okLabel?: string; danger?: boolean }): Promise<boolean>;
  /** Kho JSON cục bộ theo không gian tên (hồ sơ doanh nghiệp, cấu hình…). Lưu trong thư mục dữ liệu ứng dụng. */
  kv: {
    get<T = unknown>(ns: string): Promise<T | null>;
    set(ns: string, value: unknown): Promise<void>;
  };
  /** Dữ liệu kv vừa được thay từ bên ngoài (đồng bộ SYNC-01) — công cụ nạp lại để không ghi đè bằng bản cũ. Trả về hàm hủy. */
  onKvChanged?(cb: (namespaces: string[]) => void): () => void;
  /** Văn bản thanh trạng thái khi tab công cụ đang mở. */
  setStatus(text: string): void;
}

export interface ToolProps {
  host: ToolHost;
  active: boolean;
  /** Tham số mở công cụ (ví dụ templateId khi mở từ Kho mẫu). `nonce` đổi mỗi lần gọi để công cụ phản ứng lại. */
  args?: Record<string, string> & { nonce?: string };
}

export interface ToolModule {
  id: string;
  title: string;
  /** Tên icon trong @taki/ui Icon. */
  icon: string;
  description: string;
  /** Mã chức năng trong registry năng lực (VN-05…). */
  capabilityIds: string[];
  Component: ComponentType<ToolProps>;
}
