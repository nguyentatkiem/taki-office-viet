import type { DocFormat, EditorKind, ExportFormat } from "@taki/core";
import type { ForwardRefExoticComponent, RefAttributes } from "react";

/** Tài liệu giao cho một trình biên tập. */
export interface EditorDoc {
  docId: string;
  format: DocFormat;
  displayName: string;
  /** null = tài liệu trắng mới. */
  bytes: Uint8Array | null;
  readOnly: boolean;
  /** Cảnh báo từ bước phân loại (macro, signature, form…). */
  warnings: string[];
}

export type ToastKind = "info" | "success" | "error" | "warning";

/** Dịch vụ shell cung cấp cho trình biên tập. */
export interface EditorHost {
  /** Gọi sau mỗi mutation thật. Cuộn/zoom/chọn KHÔNG gọi (không làm dirty). */
  changed(): void;
  notify(message: string, kind?: ToastKind): void;
  /** Văn bản trạng thái phụ ở thanh dưới (đếm từ, tổng vùng chọn…). */
  setStatus(text: string): void;
  /** Hộp thoại xác nhận của shell. */
  confirm(message: string, opts?: { title?: string; okLabel?: string; danger?: boolean }): Promise<boolean>;
  /** Gửi lệnh shell (lưu, xuất…) từ thanh công cụ của editor. */
  command(cmd: "save" | "save-as" | "save-copy" | "export-pdf" | "print" | `export-${ExportFormat}`): void;
  /** Lưu PDF/bytes đã xuất qua dialog của Main (dùng cho thao tác như trích trang PDF). */
  saveOutput(format: ExportFormat | DocFormat, bytes: Uint8Array, suggestedName: string): Promise<boolean>;
  /** Trợ lý AI (tùy chọn). Không có hoặc status().enabled=false → editor ẩn/tắt nút AI kèm lý do. */
  ai?: import("./ai").AiService;
  /** Thêm trình chiếu toàn màn hình… */
  setFullscreen?(on: boolean): void;
}

export interface ExportPayload {
  bytes?: Uint8Array;
  /** HTML tự chứa để Main dựng PDF (không chạy script, không tải mạng). */
  printHtml?: string;
  pdfOptions?: {
    landscape?: boolean;
    pageSize?: "A4" | "A3" | "Letter" | { width: number; height: number };
    /** Mẫu HTML đầu/chân trang (DOC-05) theo loại trang; span.pageNumber / span.totalPages là số trang. */
    headerFooter?: { default: { header: string; footer: string }; first?: { header: string; footer: string }; even?: { header: string; footer: string } };
    /** DOC-05: PDF theo từng section — Main dựng từng section với khổ trang riêng rồi phủ đầu/chân trang từng trang. */
    sections?: PdfSectionPayload[];
    evenAndOdd?: boolean;
  };
}

/** Một section của PDF Word (đơn vị pt). Mẫu đầu/chân trang dùng `<span class="pageNumber"></span>` / `<span class="totalPages"></span>`. */
export interface PdfSectionPayload {
  html: string;
  widthPt: number;
  heightPt: number;
  marginLeftPt: number;
  marginRightPt: number;
  /** Lề trên/dưới thật của thân (pt) — Main dành chỗ chú thích cuối trang phía trên lề dưới. */
  marginTopPt?: number;
  marginBottomPt?: number;
  headerPt: number;
  footerPt: number;
  titlePg: boolean;
  numStart?: number;
  numFmt?: "decimal" | "lowerRoman" | "upperRoman" | "lowerLetter" | "upperLetter";
  start?: "nextPage" | "evenPage" | "oddPage";
  header: { default?: string; first?: string; even?: string };
  footer: { default?: string; first?: string; even?: string };
  /** Chú thích cuối trang: tham chiếu trong `html` là liên kết `https://taki.invalid/fn/<id>`. */
  /** Chú thích cuối trang: `html` là nội dung đầy đủ (nhãn `sup.tk-fnlabel`), `custom` = dấu tùy chỉnh. */
  footnotes?: { id: string; label: string; paras: string[]; html?: string; custom?: boolean }[];
  /** numRestart eachPage: số chú thích bắt đầu lại từ 1 trên mỗi trang (định dạng footnoteFmt). */
  footnoteRestartPage?: boolean;
  footnoteFmt?: string;
}

/** Handle mà shell dùng để điều khiển trình biên tập. */
export interface EditorHandle {
  /** Tuần tự hóa sang định dạng lưu gốc (NATIVE_SAVE của editor). */
  serialize(): Promise<Uint8Array>;
  /** Xuất sang định dạng phụ. */
  exportAs(format: ExportFormat): Promise<ExportPayload>;
  /** Cảnh báo trước khi lưu (ví dụ phần không giữ được khi ghi). */
  saveWarnings?(): string[];
  undo(): void;
  redo(): void;
  find?(replace?: boolean): void;
  zoom?(dir: 1 | -1 | 0): void;
  focus?(): void;
}

export interface EditorProps {
  doc: EditorDoc;
  host: EditorHost;
  active: boolean;
}

export interface EditorModule {
  kind: EditorKind;
  Component: ForwardRefExoticComponent<EditorProps & RefAttributes<EditorHandle>>;
}
