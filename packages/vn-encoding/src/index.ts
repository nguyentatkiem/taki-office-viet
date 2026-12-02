export { BASES, byteOf, charOfByte, splitTone, toned, TCVN3_DECODE, VNI_DECODE } from "./tables";
export { convertLegacy, convertLegacySegments, toTcvn3, toVni, toViqr, type ConvertOptions, type LegacyEncoding } from "./convert";
export { isValidVietnameseSyllable, suspiciousWords, tokenize, hasVietnameseDiacritics, type SuspiciousWord } from "./syllable";
export { detectEncoding, type Detection, type DetectedEncoding } from "./detect";
export { classifyFont, encodingOfFont, missingFonts, type FontInfo, type FontKind } from "./fonts";
export {
  convertDocxText,
  convertXlsxText,
  convertPlain,
  decodePlain,
  fontsUsed,
  previewDocx,
  previewPlain,
  previewXlsx,
  replaceDocxFonts,
  type OoxmlConvertOptions,
  type PlainEncoding,
  type PreviewRow,
} from "./ooxml";
