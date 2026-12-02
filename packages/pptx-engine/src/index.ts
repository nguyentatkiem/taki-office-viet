export * from "./model";
export { loadPptx, readColor, type LoadResult, type PptxHandle, type Theme } from "./load";
export { savePptx } from "./save";
export { newDeck } from "./new";
export { pptxToText, pptxSummary, type PptxSummary } from "./text";
export { parseXml, serializeXml } from "./xml";
