import type { EditorKind } from "./formats";

/**
 * Registry năng lực dùng chung cho thanh công cụ, phím tắt, menu, CLI/MCP (listCapabilities §4).
 * Mỗi lệnh có trạng thái thực của bản build. Không bật nút chỉ vì tìm thấy tên trong repo.
 */
export type CapabilityState = "tested" | "needsTesting" | "planned" | "unavailable";

export interface Capability {
  id: string;
  editor: EditorKind | "shell" | "agent";
  priority: "P0" | "P1" | "P2";
  state: CapabilityState;
  /** Khóa i18n mô tả lý do khi chưa khả dụng. */
  reasonKey?: string;
  label: string;
}

const P0 = (id: string, editor: Capability["editor"], label: string, state: CapabilityState = "needsTesting"): Capability => ({
  id,
  editor,
  priority: "P0",
  state,
  label,
});

export const CAPABILITIES: Capability[] = [
  P0("CORE-01", "shell", "Mở tệp, kéo thả, Open With, CLI"),
  P0("CORE-02", "shell", "Tạo mới sáu định dạng"),
  P0("CORE-03", "shell", "Gần đây, ghim, tìm có/không dấu"),
  P0("CORE-04", "shell", "Tab và phiên"),
  P0("CORE-05", "shell", "Lưu, Lưu thành, Lưu bản sao"),
  P0("CORE-06", "shell", "Tự phục hồi"),
  P0("CORE-07", "shell", "Phát hiện sửa ngoài"),
  P0("CORE-08", "shell", "Hoàn tác/Làm lại và clipboard"),
  P0("CORE-09", "shell", "Tìm, thay, zoom"),
  P0("CORE-10", "shell", "In, xuất"),
  P0("CORE-11", "shell", "Cài đặt và trợ năng"),
  { id: "CORE-12", editor: "shell", priority: "P1", state: "needsTesting", label: "Lịch sử phiên bản và bảng lệnh" },
  // §2: DOC/DOT/XLS/PPT, ODF → bản sao OOXML (tệp gốc giữ nguyên). ODT/ODS/ODP, XLS: giữ cấu trúc; DOC/PPT: chỉ chữ; DOCM/XLSM/PPTM: gỡ macro; RTF/Excel 95: cần LibreOffice.
  P0("CORE-13", "shell", "Nhập DOC/XLS/PPT (cả tệp có mật khẩu RC4), ODF, tệp có macro → bản sao DOCX/XLSX/PPTX"),
  P0("DOC-01", "docs", "Trang A4, lề, chiều giấy"),
  P0("DOC-02", "docs", "Soạn rich text"),
  P0("DOC-03", "docs", "Style và dàn ý"),
  P0("DOC-04", "docs", "Danh sách, bảng, ảnh"),
  P0("DOC-05", "docs", "Header, footer, số trang"),
  P0("DOC-06", "docs", "Tìm, đếm từ, xuất PDF"),
  { id: "DOC-07", editor: "docs", priority: "P1", state: "needsTesting", label: "Nhận xét, Track Changes, Compare" },
  { id: "DOC-08", editor: "docs", priority: "P1", state: "needsTesting", label: "Mục lục, trộn thư" },
  P0("XLS-01", "sheets", "Lưới và thanh công thức"),
  P0("XLS-02", "sheets", "Kiểu ô và định dạng"),
  P0("XLS-03", "sheets", "Công thức và lỗi"),
  P0("XLS-04", "sheets", "Sheet và vùng"),
  P0("XLS-05", "sheets", "Lọc, sắp xếp"),
  P0("XLS-06", "sheets", "Nhập/xuất CSV và in"),
  { id: "XLS-07", editor: "sheets", priority: "P1", state: "needsTesting", label: "Bảng, biểu đồ, xác thực dữ liệu, định dạng có điều kiện (thanh dữ liệu, bộ biểu tượng, thang màu)" },
  { id: "XLS-08", editor: "sheets", priority: "P1", state: "needsTesting", label: "Named range, liên kết ngoài, truy vết" },
  { id: "XLS-09", editor: "sheets", priority: "P1", state: "needsTesting", label: "Công cụ dữ liệu" },
  { id: "XLS-10", editor: "sheets", priority: "P1", state: "needsTesting", label: "PivotTable (lưu thành PivotTable Excel thật; trường tính toán, hiển thị giá trị dạng %/chênh lệch/lũy kế)" },
  P0("PPT-01", "slides", "Slide và thumbnail"),
  P0("PPT-02", "slides", "Canvas và đối tượng"),
  P0("PPT-03", "slides", "Bố cục và chữ"),
  P0("PPT-04", "slides", "Trình chiếu và xuất PDF"),
  { id: "PPT-05", editor: "slides", priority: "P1", state: "needsTesting", label: "Theme, nền, ghi chú, người thuyết trình" },
  { id: "PPT-06", editor: "slides", priority: "P1", state: "needsTesting", label: "Chuyển tiếp, hoạt ảnh (vào/nhấn mạnh/thoát, theo đoạn/từ/chữ cái, khi bấm vào hình, xem trước, phát đường chuyển động/âm thanh), biểu đồ, bảng (sửa ô, gộp/tách, hàng/cột, kiểu bảng, dán sang tệp/cửa sổ khác qua Ctrl+V hoặc nút Dán), media" },
  P0("PDF-01", "pdf", "Đọc, tìm, điều hướng"),
  P0("PDF-02", "pdf", "Chú thích"),
  P0("PDF-03", "pdf", "Quản lý trang"),
  { ...P0("PDF-04", "pdf", "Sửa đối tượng PDF (chữ, ảnh có sẵn; thêm chữ/ảnh mới; không lớp phủ)") },
  { id: "PDF-05", editor: "pdf", priority: "P1", state: "needsTesting", label: "OCR (tự nhận hướng trang, chỉnh nghiêng), ảnh/TIFF → PDF, PDF tìm kiếm được và chuyển đổi" },
  { id: "PDF-06", editor: "pdf", priority: "P1", state: "needsTesting", label: "Form, ký ảnh, che dữ liệu" },
  { id: "PDF-07", editor: "pdf", priority: "P1", state: "needsTesting", label: "Mật khẩu và quyền" },
  P0("HTML-01", "html", "Mã nguồn và preview"),
  P0("HTML-02", "html", "Asset và link"),
  P0("HTML-03", "html", "In/xuất"),
  { id: "HTML-04", editor: "html", priority: "P1", state: "needsTesting", label: "Tài nguyên, liên kết, đóng gói" },
  P0("MD-01", "markdown", "GFM và chia đôi"),
  P0("MD-02", "markdown", "Dàn ý và lưu"),
  P0("MD-03", "markdown", "Xuất HTML/DOCX/PDF"),
  { id: "MD-04", editor: "markdown", priority: "P1", state: "needsTesting", label: "Math/Mermaid" },
  P0("VN-01", "shell", "Gõ tiếng Việt và phông"),
  P0("VN-02", "shell", "Ngày, tiền, số vi-VN"),
  P0("VN-03", "shell", "Kho mẫu Việt (P0: Báo giá, Thu chi, Báo cáo tuần)"),
  { id: "VN-04", editor: "shell", priority: "P1", state: "needsTesting", label: "Hồ sơ doanh nghiệp" },
  { id: "VN-05", editor: "shell", priority: "P1", state: "needsTesting", label: "Chuyển TCVN3/VNI sang Unicode" },
  { id: "VN-06", editor: "sheets", priority: "P1", state: "needsTesting", label: "Đối soát TikTok Shop/Shopee" },
  { id: "VN-07", editor: "sheets", priority: "P1", state: "needsTesting", label: "Báo cáo Excel sang slide" },
  { id: "VN-08", editor: "docs", priority: "P1", state: "needsTesting", label: "Chính tả tiếng Việt" },
  P0("AG-01", "agent", "Cài source và app"),
  P0("AG-02", "agent", "CLI"),
  P0("AG-03", "agent", "MCP stdio Claude Code/Codex"),
  { id: "AG-04", editor: "agent", priority: "P1", state: "needsTesting", label: "Provider AI (Ollama, OpenAI-compatible, Anthropic)" },
  { id: "AG-05", editor: "agent", priority: "P1", state: "needsTesting", label: "AI theo vùng chọn" },
  { id: "AG-06", editor: "agent", priority: "P1", state: "needsTesting", label: "Duyệt và hoàn tác đề xuất AI" },
  { id: "AG-07", editor: "agent", priority: "P1", state: "needsTesting", label: "AI hàng loạt (Word/Markdown/HTML theo đoạn, Excel theo dòng) có duyệt từng mục" },
  // P2 · Bản mở rộng, không cần máy chủ (docs/P2_DAC_TA.md). Nhánh nào chạy xong thì đổi state.
  { id: "ORG-01", editor: "shell", priority: "P2", state: "needsTesting", label: "Chính sách tổ chức (tệp do IT cài)" },
  { id: "TPL-01", editor: "shell", priority: "P2", state: "needsTesting", label: "Kho mẫu trực tuyến (danh mục có chữ ký)" },
  { id: "SYNC-01", editor: "shell", priority: "P2", state: "needsTesting", label: "Đồng bộ qua thư mục đám mây/NAS" },
  { id: "COLLAB-01", editor: "shell", priority: "P2", state: "needsTesting", label: "Cộng tác trên thư mục dùng chung (khóa sửa, người đang mở)" },
];

/** Năng lực bị chính sách tổ chức tắt (ORG-01) — tiến trình nạp chính sách đặt một lần lúc khởi động. */
const orgDisabled = new Set<string>();
export function setOrgDisabledCapabilities(ids: readonly string[]): void {
  orgDisabled.clear();
  for (const id of ids) orgDisabled.add(id);
}
const withOrg = (c: Capability): Capability => (orgDisabled.has(c.id) ? { ...c, state: "unavailable", reasonKey: "capability.org" } : c);

export function listCapabilities(filter?: { editor?: Capability["editor"] }): Capability[] {
  return CAPABILITIES.filter((c) => !filter?.editor || c.editor === filter.editor).map(withOrg);
}

export function getCapability(id: string): Capability | undefined {
  const c = CAPABILITIES.find((x) => x.id === id);
  return c && withOrg(c);
}

export function isAvailable(id: string): boolean {
  const c = getCapability(id);
  return !!c && c.state !== "unavailable" && c.state !== "planned";
}
