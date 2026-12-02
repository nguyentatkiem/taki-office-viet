import fontkit from "@pdf-lib/fontkit";
import {
  PDFArray,
  PDFDict,
  PDFDocument,
  PDFName,
  PDFNull,
  PDFNumber,
  PDFRef,
  TextRenderingMode,
  beginText,
  degrees,
  endText,
  popGraphicsState,
  pushGraphicsState,
  setCharacterSqueeze,
  setFontAndSize,
  setTextMatrix,
  setTextRenderingMode,
  showText,
  type PDFFont,
  type PDFOperator,
} from "pdf-lib";
import { TakiError } from "@taki/core";
import type { PdfOpResult, PdfWarning } from "./index";
import type { OcrPage } from "./ocr-result";

/**
 * PDF tìm kiếm được sau OCR (PDF-05): thêm lớp chữ VÔ HÌNH (Tr 3) đặt theo từng từ lên trang gốc —
 * hình ảnh trang giữ nguyên, chữ chọn/tìm/sao chép được trong mọi trình đọc PDF.
 *
 * Phông nhúng (subset) do bên gọi cung cấp, phải có đủ glyph tiếng Việt dựng sẵn để bảng ToUnicode
 * trả đúng chữ khi sao chép. Hàm thuần (Node + trình duyệt), luôn trả bản PDF mới.
 */

/** Ma trận afin [a b c d e f]: x' = a·x + c·y + e, y' = b·x + d·y + f (quy ước PDF/pdf.js). */
export type Affine = [number, number, number, number, number, number];

export interface OcrLayerWord {
  text: string;
  /** Hộp bao theo pixel của ảnh đã đưa vào OCR (gốc trên-trái). */
  bbox: { x0: number; y0: number; x1: number; y1: number };
}

export interface OcrLayerPage {
  /** Chỉ số trang 0-based. */
  page: number;
  words: OcrLayerWord[];
  /**
   * Ma trận ảnh → không gian người dùng PDF. Thường là nghịch đảo `viewport.transform` của pdf.js
   * (đã tính CropBox, góc xoay /Rotate và tỉ lệ dựng ảnh) — xem `invertAffine`, `viewportTransform`.
   */
  imageToPdf: Affine;
  /** “Tự xoay trang theo chữ”: cộng thêm góc này (chiều kim đồng hồ) vào /Rotate của trang trên bản sao. */
  rotateBy?: 0 | 90 | 180 | 270;
}

export interface OcrLayerResult extends PdfOpResult {
  pagesWritten: number;
  wordsWritten: number;
  /** Ký tự không có trong phông (đã bỏ khỏi lớp chữ). */
  droppedChars: string[];
  /** Trang (0-based) có quá nhiều từ — chỉ `MAX_WORDS_PER_PAGE` từ đầu được ghi. Không bao giờ cắt im lặng. */
  truncatedPages: number[];
  /** Trang bỏ qua vì đã có lớp OCR của TAKI. */
  alreadyLayered: number[];
  /** Trang được đặt lại /Rotate theo `rotateBy` ("Tự xoay trang theo chữ"). */
  rotatedPages: number[];
}

export function invertAffine([a, b, c, d, e, f]: Affine): Affine {
  const det = a * d - b * c;
  if (!Number.isFinite(det) || Math.abs(det) < 1e-12) throw new TakiError("INVALID_FILE", "transform");
  return [d / det, -b / det, -c / det, a / det, (c * f - d * e) / det, (b * e - a * f) / det];
}

export function applyAffine(m: Affine, x: number, y: number): [number, number] {
  return [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]];
}

/**
 * Ma trận PDF → ảnh giống `PageViewport.transform` của pdf.js (gốc trên-trái của ảnh, trục y hướng xuống)
 * cho trang có hộp hiển thị `view` = [x0, y0, x1, y1] (CropBox), góc xoay /Rotate và tỉ lệ pixel/point.
 */
export function viewportTransform(view: [number, number, number, number], rotation: number, scale: number): Affine {
  // Cùng công thức với PageViewport của pdf.js.
  const cx = (view[2] + view[0]) / 2;
  const cy = (view[3] + view[1]) / 2;
  const r = (((rotation % 360) + 360) % 360) as 0 | 90 | 180 | 270;
  const [ra, rb, rc, rd] = r === 90 ? [0, 1, 1, 0] : r === 180 ? [-1, 0, 0, 1] : r === 270 ? [0, -1, -1, 0] : [1, 0, 0, -1];
  let ox: number, oy: number;
  if (ra === 0) {
    ox = Math.abs(cy - view[1]) * scale;
    oy = Math.abs(cx - view[0]) * scale;
  } else {
    ox = Math.abs(cx - view[0]) * scale;
    oy = Math.abs(cy - view[1]) * scale;
  }
  return [ra * scale, rb * scale, rc * scale, rd * scale, ox - ra * scale * cx - rc * scale * cy, oy - rb * scale * cx - rd * scale * cy];
}

/** Giới hạn từ mỗi trang (trang A4 dày đặc ~1.000–3.000 từ). Vượt quá thì cắt và báo `truncatedPages`. */
export const MAX_WORDS_PER_PAGE = 20000;

/** Trang đã có ký hiệu lớp chữ OCR của TAKI (tránh thêm hai lần khi chạy lại). */
const MARKER_KEY = "TakiOcrLayer";

function load(bytes: Uint8Array) {
  return PDFDocument.load(bytes.slice(), { ignoreEncryption: true, updateMetadata: false }).catch((e) => {
    throw new TakiError("INVALID_FILE", "pdf", { cause: e });
  });
}

/**
 * Tài liệu có chữ ký số (hoặc chữ ký quyền DocMDP/UR3) không. Duyệt cây trường có chống vòng lặp
 * (/Kids tự tham chiếu) và giới hạn độ sâu. Trường /Sig chưa ký (không có /V) không tính.
 */
export function hasSignature(doc: PDFDocument): boolean {
  const perms = doc.catalog.lookupMaybe(PDFName.of("Perms"), PDFDict);
  if (perms && (perms.has(PDFName.of("DocMDP")) || perms.has(PDFName.of("UR3")) || perms.has(PDFName.of("UR")))) return true;
  const acro = doc.catalog.lookupMaybe(PDFName.of("AcroForm"), PDFDict);
  if (!acro) return false;
  const flags = acro.lookupMaybe(PDFName.of("SigFlags"), PDFNumber)?.asNumber() ?? 0;
  if (flags & 1) return true; // SignaturesExist
  const fields = acro.lookupMaybe(PDFName.of("Fields"), PDFArray);
  if (!fields) return false;
  const visited = new Set<unknown>();
  let found = false;
  const walk = (arr: PDFArray, inheritedFt: string | undefined, depth: number) => {
    if (depth > 64) return;
    for (let i = 0; i < arr.size() && !found; i++) {
      const raw = arr.get(i);
      const key = raw instanceof PDFRef ? raw.toString() : raw;
      if (visited.has(key)) continue;
      visited.add(key);
      const f = arr.lookup(i);
      if (!(f instanceof PDFDict)) continue;
      const ft = f.lookupMaybe(PDFName.of("FT"), PDFName)?.asString() ?? inheritedFt;
      if (ft === "/Sig" && f.has(PDFName.of("V")) && f.get(PDFName.of("V")) !== PDFNull) found = true;
      const kids = f.lookupMaybe(PDFName.of("Kids"), PDFArray);
      if (kids) walk(kids, ft, depth + 1);
    }
  };
  walk(fields, undefined, 0);
  return found;
}

/** Kiểm tra nhanh trước khi lưu: tệp có mã hóa / chữ ký số không (để hỏi người dùng trước). */
export async function ocrLayerPreflight(bytes: Uint8Array): Promise<{ encrypted: boolean; signed: boolean }> {
  const doc = await load(bytes);
  return { encrypted: doc.isEncrypted, signed: !doc.isEncrypted && hasSignature(doc) };
}

const len = (x: number, y: number) => Math.hypot(x, y);

function fmt(n: number): number {
  return Math.round(n * 1000) / 1000;
}

/** Bỏ ký tự điều khiển; ký tự phông không có thì thử tách NFKC (ví dụ "ﬁ" → "fi") rồi mới bỏ. */
function encodable(ok: Set<number>, text: string, dropped: Set<string>): string {
  let out = "";
  for (const ch of text.normalize("NFC")) {
    const cp = ch.codePointAt(0)!;
    if (cp < 0x20 || (cp >= 0x7f && cp < 0xa0)) continue;
    if (ok.has(cp)) {
      out += ch;
      continue;
    }
    const alt = ch.normalize("NFKC");
    if (alt !== ch && [...alt].every((c) => ok.has(c.codePointAt(0)!))) out += alt;
    else dropped.add(ch);
  }
  return out;
}

/** Tên subset chuẩn PDF: 6 chữ in hoa + "+" (ISO 32000 §9.6.4), suy ra từ nội dung để ổn định. */
function subsetTag(seed: string): string {
  let h = 2166136261;
  for (let i = 0; i < seed.length; i++) h = Math.imul(h ^ seed.charCodeAt(i), 16777619) >>> 0;
  let tag = "";
  for (let i = 0; i < 6; i++) {
    tag += String.fromCharCode(65 + (h % 26));
    h = Math.floor(h / 26) ^ Math.imul(h, 31);
    h >>>= 0;
  }
  return tag;
}

/**
 * Thêm lớp chữ OCR vô hình vào các trang. `fontBytes`: TTF/OTF có glyph tiếng Việt.
 * Trang đã có lớp OCR của TAKI bị bỏ qua (không nhân đôi); các chú thích, biểu mẫu, liên kết giữ nguyên.
 */
export async function addOcrTextLayer(bytes: Uint8Array, pages: OcrLayerPage[], fontBytes: Uint8Array): Promise<OcrLayerResult> {
  try {
    return await addOcrTextLayerInner(bytes, pages, fontBytes);
  } catch (e) {
    // Lỗi cấu trúc PDF từ pdf-lib (Resources là số, /Rotate lạ…) → TakiError để giao diện báo lỗi rõ ràng.
    if (e instanceof TakiError) throw e;
    throw new TakiError("INVALID_FILE", "pdf.ocrLayer", { cause: e });
  }
}

async function addOcrTextLayerInner(bytes: Uint8Array, pages: OcrLayerPage[], fontBytes: Uint8Array): Promise<OcrLayerResult> {
  const doc = await load(bytes);
  if (doc.isEncrypted) throw new TakiError("PASSWORD_REQUIRED");
  const warnings: PdfWarning[] = hasSignature(doc) ? ["signatureInvalidated"] : [];
  doc.registerFontkit(fontkit);
  let font: PDFFont;
  const seed = pages.map((p) => p.words.map((w) => w.text).join(" ")).join("\n");
  try {
    // Tắt phối chữ (calt/liga/dlig): JetBrains Mono gộp "://", "...", "==" thành glyph khác → sao chép ra sai chữ.
    const fk = fontkit.create(fontBytes);
    font = await doc.embedFont(fontBytes, {
      subset: true,
      features: { calt: false, liga: false, dlig: false, clig: false },
      customName: `${subsetTag(seed)}+${(fk as { postscriptName?: string }).postscriptName || "TakiOcrFont"}`,
    });
  } catch (e) {
    throw new TakiError("OCR_UNAVAILABLE", "font", { cause: e });
  }
  // Tỉ lệ đường cao chữ trong hộp bao: (ascender − descender) theo đơn vị em, và độ sâu đường cơ sở.
  const embedder = (font as unknown as { embedder: { font: { ascent: number; descent: number; unitsPerEm: number } } }).embedder;
  const upm = embedder.font.unitsPerEm || 1000;
  const ascent = embedder.font.ascent / upm;
  const descent = Math.abs(embedder.font.descent) / upm;
  const emBox = ascent + descent || 1;

  const charset = new Set(font.getCharacterSet());
  const all = doc.getPages();
  const dropped = new Set<string>();
  const truncatedPages: number[] = [];
  const alreadyLayered: number[] = [];
  const rotatedPages: number[] = [];
  let pagesWritten = 0;
  let wordsWritten = 0;
  const seen = new Set<number>();
  for (const p of pages) {
    const page = all[p.page];
    if (!page) throw new TakiError("INVALID_FILE", `pageIndex:${p.page}`);
    if (seen.has(p.page)) continue;
    seen.add(p.page);
    if (page.node.get(PDFName.of(MARKER_KEY))) {
      alreadyLayered.push(p.page);
      continue;
    }
    const m = p.imageToPdf;
    if (p.words.length > MAX_WORDS_PER_PAGE) truncatedPages.push(p.page);
    const ops: PDFOperator[] = [pushGraphicsState(), beginText(), setTextRenderingMode(TextRenderingMode.Invisible)];
    const head = ops.length;
    const n = Math.min(p.words.length, MAX_WORDS_PER_PAGE);
    for (let wi = 0; wi < n; wi++) {
      const w = p.words[wi];
      const { x0, y0, x1, y1 } = w.bbox;
      if (!(x1 > x0 && y1 > y0)) continue;
      const text = encodable(charset, w.text.trim(), dropped);
      if (!text) continue;
      // Hướng chữ (trục x của ảnh) và hướng "lên" (ngược trục y của ảnh) trong không gian PDF.
      const ux = m[0], uy = m[1];
      const vx = -m[2], vy = -m[3];
      const sx = len(ux, uy); // point / pixel theo chiều ngang của ảnh
      const sy = len(vx, vy);
      const widthPt = (x1 - x0) * sx;
      const heightPt = (y1 - y0) * sy;
      const size = heightPt / emBox;
      if (!(size > 0.5) || !(widthPt > 0.1)) continue;
      // Gốc dòng chữ: mép trái, đường cơ sở cách đáy hộp một khoảng bằng phần chân chữ.
      const [ox, oy] = applyAffine(m, x0, y1 - (descent * size) / sy);
      const natural = font.widthOfTextAtSize(text, size);
      const squeeze = natural > 0 ? (widthPt / natural) * 100 : 100;
      ops.push(
        setTextMatrix(fmt(ux / sx), fmt(uy / sx), fmt(vx / sy), fmt(vy / sy), fmt(ox), fmt(oy)),
        setFontAndSize(fontKey(page, font), fmt(size)),
        setCharacterSqueeze(fmt(Math.max(1, Math.min(1000, squeeze)))),
        showText(font.encodeText(text)),
      );
      wordsWritten++;
    }
    if (ops.length === head) continue;
    ops.push(endText(), popGraphicsState());
    // Bọc nội dung cũ trong q…Q để trạng thái đồ họa còn sót (cm, Tr…) không ảnh hưởng lớp chữ.
    page.node.normalize();
    const start = doc.context.register(doc.context.contentStream([pushGraphicsState()]));
    const end = doc.context.register(doc.context.contentStream([popGraphicsState()]));
    page.node.wrapContentStreams(start, end);
    // Luồng nội dung riêng dựng từ mảng — không trải (spread) hàng chục nghìn toán tử làm tràn ngăn xếp.
    page.node.addContentStream(doc.context.register(doc.context.contentStream(ops)));
    page.node.set(PDFName.of(MARKER_KEY), doc.context.obj(true));
    if (p.rotateBy) {
      page.setRotation(degrees((((page.getRotation().angle + p.rotateBy) % 360) + 360) % 360));
      rotatedPages.push(p.page);
    }
    pagesWritten++;
  }
  const out = await doc.save({ useObjectStreams: false });
  return { bytes: out, warnings, pagesWritten, wordsWritten, droppedChars: [...dropped], truncatedPages, alreadyLayered, rotatedPages };
}

const fontKeys = new WeakMap<object, Map<string, PDFName>>();
function fontKey(page: ReturnType<PDFDocument["getPages"]>[number], font: PDFFont): PDFName {
  let m = fontKeys.get(page.node);
  if (!m) fontKeys.set(page.node, (m = new Map()));
  let k = m.get(font.name);
  if (!k) {
    k = page.node.newFontDictionary(font.name, font.ref);
    m.set(font.name, k);
  }
  return k;
}

export interface OcrLayerWordsResult {
  words: OcrLayerWord[];
  /** Có phần sửa không ghép được 1:1 với từ nhận dạng (phần đó giữ chữ nhận dạng). */
  editIgnored: boolean;
  /** Số từ đã thay bằng chữ người dùng sửa. */
  replaced: number;
  /** Số từ nhận dạng được giữ lại vì phần sửa không ghép được. */
  kept: number;
}

const LCS_MAX_CELLS = 16_000_000;

/**
 * Từ cho lớp chữ: từ OCR kèm hộp bao, áp phần người dùng đã sửa.
 * Ghép từ đã sửa với từ nhận dạng bằng LCS theo từ: các từ trùng là mốc; giữa hai mốc, nếu số từ hai bên
 * bằng nhau thì thay 1:1 (sửa chữ sai), khác nhau thì giữ chữ nhận dạng cho đoạn đó (không dời chữ sang hộp khác).
 */
export function ocrLayerWords(r: OcrPage, edited: string | undefined): OcrLayerWordsResult {
  const words = r.words.filter((w) => w.bbox && w.text.trim()).map((w) => ({ text: w.text, bbox: w.bbox! }));
  if (edited === undefined || edited === r.text) return { words, editIgnored: false, replaced: 0, kept: 0 };
  const a = words.map((w) => w.text.normalize("NFC"));
  const b = edited.normalize("NFC").split(/\s+/).filter(Boolean);
  const n = a.length, m = b.length;
  if ((n + 1) * (m + 1) > LCS_MAX_CELLS) return { words, editIgnored: true, replaced: 0, kept: n };
  // Bảng LCS (hậu tố) bằng mảng phẳng.
  const W = m + 1;
  const L = new Uint32Array((n + 1) * W);
  for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) L[i * W + j] = a[i] === b[j] ? L[(i + 1) * W + j + 1] + 1 : Math.max(L[(i + 1) * W + j], L[i * W + j + 1]);
  const anchors: [number, number][] = [];
  for (let i = 0, j = 0; i < n && j < m; ) {
    if (a[i] === b[j]) {
      anchors.push([i, j]);
      i++;
      j++;
    } else if (L[(i + 1) * W + j] >= L[i * W + j + 1]) i++;
    else j++;
  }
  anchors.push([n, m]);
  const out = words.map((w) => ({ ...w }));
  let replaced = 0, kept = 0, unapplied = 0, pi = 0, pj = 0;
  for (const [ai, aj] of anchors) {
    const gi = ai - pi, gj = aj - pj;
    if (gi === gj) {
      for (let k = 0; k < gi; k++) {
        if (out[pi + k].text !== b[pj + k]) replaced++;
        out[pi + k].text = b[pj + k];
      }
    } else {
      // Thêm/bớt từ trong đoạn này: không biết từ mới thuộc hộp nào → giữ chữ nhận dạng.
      kept += gi;
      unapplied++;
    }
    pi = ai + 1;
    pj = aj + 1;
  }
  return { words: out, editIgnored: unapplied > 0, replaced, kept };
}
