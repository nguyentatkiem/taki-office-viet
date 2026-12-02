/** Định dạng tài liệu mà ứng dụng nhận diện. */
export type DocFormat = "docx" | "xlsx" | "pptx" | "pdf" | "html" | "md" | "csv" | "tsv";
/** Loại trình biên tập (6 trình biên tập trong một cửa sổ). */
export type EditorKind = "docs" | "sheets" | "slides" | "pdf" | "html" | "markdown";
/** Trạng thái hỗ trợ hiển thị cho người dùng (§2). */
export type SupportStatus = "editable" | "readOnly" | "needsConversion" | "unsupported";

export const EDITOR_FOR_FORMAT: Record<DocFormat, EditorKind> = {
  docx: "docs",
  xlsx: "sheets",
  csv: "sheets",
  tsv: "sheets",
  pptx: "slides",
  pdf: "pdf",
  html: "html",
  md: "markdown",
};

export const EXTENSIONS: Record<DocFormat, string[]> = {
  docx: [".docx"],
  xlsx: [".xlsx"],
  pptx: [".pptx"],
  pdf: [".pdf"],
  html: [".html", ".htm"],
  md: [".md", ".markdown"],
  csv: [".csv"],
  tsv: [".tsv"],
};

/** Định dạng lưu gốc của trình biên tập khi người dùng chọn "Lưu". */
export const NATIVE_SAVE: Record<EditorKind, DocFormat> = {
  docs: "docx",
  sheets: "xlsx",
  slides: "pptx",
  pdf: "pdf",
  html: "html",
  markdown: "md",
};

/** Đường xuất theo trình biên tập (P0). */
export type ExportFormat = "pdf" | "html" | "md" | "docx" | "csv" | "xlsx" | "png" | "txt";
export const EXPORTS: Record<EditorKind, ExportFormat[]> = {
  docs: ["pdf", "html", "md"],
  sheets: ["csv", "pdf"],
  slides: ["pdf"],
  pdf: [],
  html: ["pdf", "docx"],
  markdown: ["html", "docx", "pdf"],
};

export const MIME: Record<DocFormat | ExportFormat, string> = {
  docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  pptx: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
  pdf: "application/pdf",
  html: "text/html",
  md: "text/markdown",
  csv: "text/csv",
  tsv: "text/tab-separated-values",
  png: "image/png",
  txt: "text/plain",
};

export function formatFromName(name: string): DocFormat | null {
  const lower = name.toLowerCase();
  for (const [fmt, exts] of Object.entries(EXTENSIONS) as [DocFormat, string[]][]) {
    if (exts.some((e) => lower.endsWith(e))) return fmt;
  }
  return null;
}

/**
 * Đuôi tệp cũ/ODF/có macro: "Cần chuyển đổi" — mở thành bản sao DOCX/XLSX/PPTX (@taki/legacy-import), tệp gốc giữ nguyên.
 * Giữ đồng bộ với LEGACY_IMPORT_EXTENSIONS trong packages/legacy-import.
 */
export const LEGACY_EXTENSIONS = [".doc", ".dot", ".xls", ".xlt", ".ppt", ".pot", ".pps", ".odt", ".ott", ".ods", ".ots", ".odp", ".otp", ".docm", ".dotm", ".xlsm", ".xltm", ".pptm", ".potm", ".rtf"];

/**
 * Ảnh mở được như tài liệu PDF (PDF-05): ghép thành PDF mới chưa đặt tên, một ảnh một trang, để OCR/chú thích.
 * TIFF được nhận ra để báo rõ là chưa hỗ trợ (Chromium không giải mã TIFF).
 */
export const IMAGE_EXTENSIONS = [".png", ".jpg", ".jpeg", ".jpe", ".jfif", ".webp", ".gif", ".bmp", ".tif", ".tiff"];

export function isImageName(name: string): boolean {
  const lower = name.toLowerCase();
  return IMAGE_EXTENSIONS.some((e) => lower.endsWith(e));
}

export function baseName(p: string): string {
  const parts = p.split(/[\\/]/);
  return parts[parts.length - 1] || p;
}

export function stripExt(name: string): string {
  const i = name.lastIndexOf(".");
  return i > 0 ? name.slice(0, i) : name;
}

export function replaceExt(name: string, ext: string): string {
  return stripExt(name) + (ext.startsWith(".") ? ext : "." + ext);
}
