import { listDocxPlaceholders } from "./docx";
import { listPptxPlaceholders } from "./pptx";
import { listXlsxPlaceholders } from "./xlsx";

export * from "./fields";
export { fillDocx } from "./docx";
export { fillPptx } from "./pptx";
export { fillXlsx } from "./xlsx";
export { previewHtml, type PreviewImage } from "./preview";
export { imageSize, sniffImageMime, fitBox, bytesToBase64, dataUriToImage } from "./image";

/** Danh sách khóa placeholder có trong tệp mẫu. */
export function listPlaceholders(bytes: Uint8Array, format: "docx" | "xlsx" | "pptx"): Promise<string[]> {
  if (format === "docx") return listDocxPlaceholders(bytes);
  if (format === "xlsx") return listXlsxPlaceholders(bytes);
  return listPptxPlaceholders(bytes);
}
