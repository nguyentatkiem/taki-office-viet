/** Thông điệp cảnh báo năng lực DOCX (tiếng Việt). */
export const WARNING_TEXT: Record<string, string> = {
  formattingSimplified:
    "Tệp DOCX được mở ở chế độ tương thích: cấu trúc (đề mục, danh sách, bảng, ảnh, đậm/nghiêng) được giữ, nhưng phông, cỡ chữ, màu và khoảng cách gốc có thể không được giữ khi lưu lại.",
  headerFooter: "Tệp có header/footer nhưng cấu trúc tệp không mở được ở chế độ giữ nguyên định dạng; header/footer sẽ không được giữ khi lưu.",
  trackChanges:
    "Tệp có thay đổi theo dõi ở dấu đoạn (tách/nối đoạn). Chèn/xóa chữ vẫn được giữ, nhưng việc tách/nối đoạn được coi như đã chấp nhận và sẽ không còn là thay đổi khi lưu.",
  formatChanges:
    "Tệp có lịch sử thay đổi định dạng (Track Changes cho định dạng). Định dạng hiện tại được giữ, nhưng lịch sử thay đổi định dạng được coi như đã chấp nhận và sẽ không còn khi lưu.",
  comments: "Tệp có nhận xét. Nhận xét chưa hiển thị và sẽ không được giữ khi lưu (DOC-07 · P1).",
  sections: "Tệp có nhiều section. Thiết lập trang riêng từng section sẽ được gộp thành một khi lưu.",
  unsupportedObjects: "Tệp có đối tượng chưa hỗ trợ (biểu đồ, SmartArt, hộp văn bản, công thức…). Các đối tượng này có thể bị mất khi lưu.",
  footnotes: "Tệp có chú thích cuối trang; chúng được đưa về cuối văn bản và có thể không giữ dạng chú thích khi lưu.",
  fields: "Tệp có trường tự động (số trang, mục lục…). Kết quả hiện tại được giữ như văn bản thường.",
  macro: "Tệp có macro VBA. Macro không bao giờ được chạy và sẽ không được giữ khi lưu.",
  fieldsKept: "Tệp có trường tự động (ngày, tham chiếu, trộn thư…). Trường hiện thành ô chỉ đọc và được giữ nguyên khi lưu, kể cả khi bạn sửa chữ quanh nó; trường liên kết (HYPERLINK), trường có hình hoặc có nhận xét bên trong, và trường trải qua nhiều đoạn (như mục lục) chỉ giữ nguyên nếu bạn không sửa đoạn chứa chúng.",
  objectsKept:
    "Tệp có đối tượng chưa sửa được trong TAKI (biểu đồ, SmartArt, hộp văn bản, công thức…). Đối tượng hiện chỉ đọc và được giữ nguyên khi lưu, kể cả khi bạn sửa chữ quanh nó.",
};

export const SAVE_HINT = "Để giữ nguyên tệp gốc, hãy dùng “Lưu bản sao”.";

export const STYLES = [
  { id: "normal", label: "Văn bản thường" },
  { id: "title", label: "Tiêu đề" },
  { id: "subtitle", label: "Tiêu đề phụ" },
  { id: "h1", label: "Đề mục 1" },
  { id: "h2", label: "Đề mục 2" },
  { id: "h3", label: "Đề mục 3" },
  { id: "h4", label: "Đề mục 4" },
  { id: "quote", label: "Trích dẫn" },
  { id: "code", label: "Mã nguồn" },
] as const;
export type StyleId = (typeof STYLES)[number]["id"];

export const FONTS = ["Times New Roman", "Arial", "Calibri", "Cambria", "Roboto", "Inter", "Noto Serif", "Noto Sans", "Segoe UI", "Tahoma", "Verdana", "Courier New"];
export const SIZES = [8, 9, 10, 11, 12, 13, 14, 16, 18, 20, 22, 24, 28, 32, 36, 48, 72];
export const DEFAULT_FONT = "Times New Roman";
export const DEFAULT_SIZE_PT = 13;

export const TEXT_COLORS = ["#000000", "#434343", "#7f7f7f", "#c00000", "#e36c09", "#b8860b", "#2e7d32", "#1f4e9c", "#2b5fb8", "#7030a0"];
export const HIGHLIGHTS = ["#fff59d", "#c5e1a5", "#b3e5fc", "#f8bbd0", "#ffe0b2", "#e1bee7", "#d7ccc8", "#eeeeee"];

export const MARGIN_PRESETS = [
  { id: "vn", label: "Văn bản hành chính (T/D 2 cm · Trái 3 cm · Phải 2 cm)", margins: { top: 1134, bottom: 1134, left: 1701, right: 1134 } },
  { id: "normal", label: "Thông thường (2,54 cm)", margins: { top: 1440, bottom: 1440, left: 1440, right: 1440 } },
  { id: "narrow", label: "Hẹp (1,27 cm)", margins: { top: 720, bottom: 720, left: 720, right: 720 } },
  { id: "wide", label: "Rộng (T/D 2,54 · T/P 5,08 cm)", margins: { top: 1440, bottom: 1440, left: 2880, right: 2880 } },
];
