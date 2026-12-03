export * from "./model";
export { loadPptx, readColor, groupTransform, type LoadResult, type PptxHandle, type Theme } from "./load";
export { savePptx } from "./save";
export { newDeck } from "./new";
export { pptxToText, pptxSummary, type PptxSummary } from "./text";
export { parseXml, serializeXml } from "./xml";
export { parseChartXml, buildChartXml, buildChartWorkbook, sampleChart } from "./charts";
export { THEME_PRESETS, THEME_COLOR_KEYS, themed, themedShape, themedSlide, schemeKey } from "./theme";
export { parseTransition, buildTransition } from "./transitions";
export * from "./table";
export * from "./tablestyles";
export * from "./animations";

import type { PptxHandle } from "./load";

/** Đọc bytes một part trong gói (media cho trình chiếu). */
export async function readPart(handle: PptxHandle, partPath: string, maxBytes?: number): Promise<Uint8Array | null> {
  const f = handle.zip.file(partPath);
  if (!f) return null;
  // Kiểm kích thước giải nén (ghi trong thư mục ZIP) TRƯỚC khi đọc cả part.
  const size = (f as unknown as { _data?: { uncompressedSize?: number } })._data?.uncompressedSize;
  if (maxBytes !== undefined && typeof size === "number" && size > maxBytes) return null;
  const data = await f.async("uint8array");
  return maxBytes !== undefined && data.byteLength > maxBytes ? null : data;
}
