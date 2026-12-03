export { importDocx, inspectDocx, docxToText, STYLE_MAP, type ImportResult, type ImportWarning, type ImportOptions } from "./import";
export {
  applyHeaderFooter,
  effectivePart,
  emptyHeaderFooter,
  FIELD_TOKENS,
  hasChanges as headerFooterChanged,
  partForPage,
  partHtml,
  partHeightPt,
  paragraphMetrics,
  partToText,
  paragraphFromText,
  paragraphText,
  readHeaderFooter,
  textToParagraphs,
  type HeaderFooterModel,
  type HFAlign,
  type HFKind,
  type HFParagraph,
  type HFPart,
  type HFSection,
  type HFType,
} from "./headerfooter";
export { formatPageNumber, sectionEndBlocks, sectionPage, splitSections, type PageNumberFormat, type SectionChunk, type SectionPage, type SectionStart } from "./sections";
export { addContentTypeDefault, snapshotBlocks, mergeIntoSource, annotateHtml, markDocumentXml, modelSource, mergeRPr, type DocxSource, type BlockSnapshot } from "./fidelity";
export { exportDocx, tocXml, stripXmlInvalid, cssColorToHex, cssSizeToHalfPoints, PAGE_SIZES, DEFAULT_MARGINS, DEFAULT_FONT, DEFAULT_FONT_PT, type ExportOptions, type PageSetup, type PageMargins } from "./html-to-docx";
export { htmlToMarkdown } from "./markdown";
export { base64ToBytes, bytesToBase64, imageSize } from "./bytes";
export { applyReviewMarkers, initialsOf, parseComments, preprocessReviewXml, resolveRevisions, stripMarkers, type CommentInfo, type RevisionMeta } from "./review";
export { compareDocx, compareHtml, type CompareResult } from "./compare";
export { applyPrintNumbering, endnotesBlock, FOOTNOTE_LINK, footnotesBlock, formatNumber, linkFootnotes, NOTES_CSS, readPrintInfo, type ListLevel, type PageFootnote, type PrintInfo } from "./printinfo";
export { acceptAllChanges, fileNameFor, fillMergeFields, uniqueName, mergeDocx, mergeFieldsIn, recordsFromTable, type MergeRecord } from "./merge";

import { importDocx } from "./import";
import { htmlToMarkdown } from "./markdown";
import { resolveRevisions } from "./review";

/** DOCX → Markdown cho CLI/MCP (bản cuối: thay đổi được theo dõi coi như đã chấp nhận). */
export async function docxToMarkdown(bytes: Uint8Array): Promise<string> {
  const { html } = await importDocx(bytes);
  return htmlToMarkdown(resolveRevisions(html, "accept"));
}

/** DOCX → HTML độc lập (một tệp). */
export async function docxToHtmlDocument(bytes: Uint8Array, title = "Tài liệu"): Promise<string> {
  const { html } = await importDocx(bytes);
  return `<!doctype html>\n<html lang="vi"><head><meta charset="utf-8"><title>${title.replace(/[<&>]/g, "")}</title></head><body>\n${html}\n</body></html>\n`;
}
export { complexFieldXml, fieldNameProblem, INSERT_FIELD_TYPES, insertFieldCode, newObjectOmml, type InsertFieldType } from "./edits";
export { applyFootnoteEdits, applyOpaqueEdit, computeFieldResult, EDITABLE_FIELDS, fieldEditProblem, isNestedField, editFootnotesXml, fieldInstr, formatWordDate, inlineObjectInfo, latexToOmml, LatexError, ommlToLatex, rewriteField, type FieldContext, type FieldEdit, type InlineObjInfo, type OpaqueEdits } from "./edits";
export {
  applyVectorResults,
  convertVectorJobs,
  DEFAULT_VECTOR_BUDGET,
  dibToBmp,
  handleVectorRequest,
  isSvgDataUri,
  VectorSession,
  emfToSvg,
  vectorKey,
  vectorPlaceholderUri,
  vectorSizePx,
  vectorToSvgUri,
  wmfToSvg,
  type VectorBudget,
  type VectorJob,
  type VectorKind,
  type VectorReply,
  type VectorRequest,
  type VectorResult,
  type VectorRunOptions,
  type VectorWorkerLike,
} from "./emf";
export { VECTOR_PENDING_NOTE } from "./hfrender";
export type { FootnoteEdits, NotePara, NoteRun } from "./edits";
