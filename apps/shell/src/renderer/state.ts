import { EDITOR_FOR_FORMAT, type DocFormat, type DocumentRef, type EditorKind, type SessionState } from "@taki/core";
import type { EditorDoc } from "@taki/ui";

export interface Tab {
  id: string; // = docId
  ref: DocumentRef;
  editor: EditorKind;
  doc: EditorDoc;
  /** Tăng mỗi khi editor báo thay đổi thật. */
  revision: number;
  savedRevision: number;
  /** Revision đã ghi snapshot phục hồi gần nhất. */
  snapshotRevision: number;
  lastChangeAt: number;
  state: SessionState;
  /** Khóa để buộc editor nạp lại (tải lại/khôi phục). */
  mountKey: number;
  status: string;
  external?: { deleted: boolean; /** COLLAB-01: người vừa lưu tệp (từ khóa TAKI của họ). */ by?: string };
  /** COLLAB-01: người khác đang giữ khóa sửa tệp này. */
  collab?: import("../shared/api").ForeignLock | null;
  /** COLLAB-01: mở chỉ đọc vì tệp đang được người khác sửa (khác với thiếu quyền ghi). */
  lockReadOnly?: boolean;
  /** Snapshot cũ đã được khôi phục vào tab này — xóa khi lưu/bỏ. */
  recoveredFrom?: string;
  /** Tệp nguồn đã đổi so với lúc lưu nháp: lần Lưu đầu tiên phải qua hộp thoại xung đột. */
  staleSource?: boolean;
  warningsAcked?: boolean;
  /** Bản sao chuyển từ định dạng cũ/ODF/có macro — dải thông báo (null khi người dùng đã đóng). */
  converted?: import("../shared/api").ConversionInfo | null;
  /** Đang chuyển lại bằng LibreOffice. */
  reconverting?: boolean;
}

export function makeTab(ref: DocumentRef, bytes: Uint8Array | null, warnings: string[], opts: Partial<Tab> = {}): Tab {
  const editor = EDITOR_FOR_FORMAT[ref.format];
  const readOnly = ref.access === "read";
  return {
    id: ref.id,
    ref,
    editor,
    doc: { docId: ref.id, format: ref.format, displayName: ref.displayName, bytes, readOnly, warnings },
    revision: 0,
    savedRevision: 0,
    snapshotRevision: 0,
    lastChangeAt: 0,
    state: readOnly ? "readOnly" : "clean",
    mountKey: 0,
    status: "",
    ...opts,
  };
}

export const isDirty = (t: Tab) => t.revision > t.savedRevision;

export const FORMAT_ICON: Record<EditorKind, string> = {
  docs: "doc",
  sheets: "sheet",
  slides: "slide",
  pdf: "pdf",
  html: "html",
  markdown: "md",
};

export const NEW_FORMATS: { format: DocFormat; kind: EditorKind; label: string; hint: string }[] = [
  { format: "docx", kind: "docs", label: "Văn bản", hint: "DOCX · A4" },
  { format: "xlsx", kind: "sheets", label: "Bảng tính", hint: "XLSX · vi-VN" },
  { format: "pptx", kind: "slides", label: "Trình chiếu", hint: "PPTX · 16:9" },
  { format: "pdf", kind: "pdf", label: "PDF", hint: "Mở và chú thích" },
  { format: "html", kind: "html", label: "Trang HTML", hint: "Mã + xem trước" },
  { format: "md", kind: "markdown", label: "Markdown", hint: "GFM · chia đôi" },
];
