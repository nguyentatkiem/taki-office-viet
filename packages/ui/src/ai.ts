/**
 * Hợp đồng Trợ lý AI (AG-04/05/06). Shell cung cấp AiService qua EditorHost.ai; editor chỉ gửi đúng phạm vi người dùng chọn,
 * hiển thị đề xuất dạng diff, và chỉ áp dụng khi người dùng bấm "Áp dụng thay đổi" (một bước hoàn tác).
 */
export type AiTask = "rewrite" | "shorten" | "expand" | "formal" | "fix" | "summarize" | "translate-en" | "translate-vi" | "explain" | "formula" | "outline" | "custom";

export interface AiRequest {
  task: AiTask;
  /** Lệnh tự do của người dùng (task "custom") hoặc ghi chú thêm. */
  instruction?: string;
  /** Mô tả phạm vi gửi đi, hiển thị trước khi gửi: "Đoạn 3 · 2 câu", "Vùng B2:D10"… */
  scopeLabel: string;
  /** Nội dung được gửi (chỉ phần người dùng chọn). */
  content: string;
  /** Ngữ cảnh tối thiểu tùy chọn (ví dụ tiêu đề mục) — cũng hiển thị trước khi gửi. */
  context?: string;
  /** Loại nội dung để chọn prompt phù hợp. */
  kind: "prose" | "markdown" | "html" | "formula" | "table";
  /** AG-07: yêu cầu thuộc một lượt hàng loạt — Main đếm số mục/ký tự theo `id` và áp chính sách AG-07. */
  batch?: { id: string; index: number; total: number; token?: string };
}

export interface AiResult {
  text: string;
  /** Lý do/giải thích ngắn (UI-21 "Lý do đề xuất"), nếu model trả về. */
  rationale?: string;
  provider: string;
  model: string;
}

export interface AiStatus {
  enabled: boolean;
  provider?: string;
  model?: string;
  /** true nếu chạy trên máy (Ollama…): không gửi dữ liệu ra ngoài. */
  local: boolean;
  /** Lý do khi chưa dùng được (chưa cấu hình, không kết nối được…). */
  reason?: string;
  /** Máy chủ nhận dữ liệu (host:port) — hiển thị khi xin đồng ý gửi hàng loạt. */
  host?: string;
  /** AG-07: tổ chức tắt chạy hàng loạt (vẫn dùng được AI từng đoạn). */
  batchDisabled?: string;
}

export interface AiService {
  status(): Promise<AiStatus>;
  /** Gửi yêu cầu; hủy bằng AbortSignal ("Dừng" không sửa tài liệu). */
  run(req: AiRequest, signal?: AbortSignal): Promise<AiResult>;
  /**
   * AG-07: mở một lượt hàng loạt ở Main (khai số mục, số ký tự, máy chủ đã xem trước và đồng ý). Main trả mã lượt;
   * mọi yêu cầu của lượt phải mang mã này. Không có (bản thử) → chạy không mã.
   */
  beginBatch?(b: { id: string; total: number; chars: number; host: string }): Promise<{ token: string }>;
}
