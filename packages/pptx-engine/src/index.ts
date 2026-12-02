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
export async function readPart(handle: PptxHandle, partPath: string): Promise<Uint8Array | null> {
  const f = handle.zip.file(partPath);
  return f ? f.async("uint8array") : null;
}
