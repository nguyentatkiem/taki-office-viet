import JSZip from "jszip";
import { sectionList } from "./headerfooter";
import mammoth from "mammoth";
import { base64ToBytes } from "./bytes";
import { VectorSession, vectorPlaceholderUri, type VectorJob } from "./emf";
import type { PageSetup } from "./html-to-docx";
import { applyReviewMarkers, parseComments, preprocessReviewXml, type CommentInfo } from "./review";
import { annotateHtml, directAlignments, markDocumentXml, newPrefix, type DocxSource } from "./fidelity";
import { placeholderInlineObjects } from "./inlineobj";
import { readHeaderFooter, type HeaderFooterModel } from "./headerfooter";
import { readPrintInfo, type PrintInfo } from "./printinfo";

/** Ánh xạ style Word → HTML. Title/Subtitle mang class để editor nhận diện. */
export const STYLE_MAP = [
  "p[style-name='Title'] => p.title:fresh",
  "p[style-name='Subtitle'] => p.subtitle:fresh",
  "p[style-name='Tiêu đề'] => p.title:fresh",
  "p[style-name='Heading 1'] => h1:fresh",
  "p[style-name='Heading 2'] => h2:fresh",
  "p[style-name='Heading 3'] => h3:fresh",
  "p[style-name='Heading 4'] => h4:fresh",
  "p[style-name='Heading 5'] => h5:fresh",
  "p[style-name='Heading 6'] => h6:fresh",
  "p[style-name='Code'] => pre:separator('\\n')",
  "p[style-name='Quote'] => blockquote > p:fresh",
  "r[style-name='Strong'] => strong",
  "u => u",
  "strike => s",
];

/** Khóa cảnh báo (i18n ở editor): phần tệp không được giữ khi lưu lại. */
export type ImportWarning = "headerFooter" | "trackChanges" | "formatChanges" | "comments" | "sections" | "unsupportedObjects" | "footnotes" | "fields" | "macro" | "fieldsKept" | "objectsKept";

export interface ImportResult {
  html: string;
  warnings: ImportWarning[];
  /** Nhận xét (DOC-07); vị trí nằm trong HTML dạng <span data-comment-ids>. */
  comments: CommentInfo[];
  page?: PageSetup & { pageSize?: "A4" | "Letter" };
  /** Gói gốc để lưu đè giữ định dạng (chỉ khi `fidelity`). */
  source?: DocxSource;
  /** Đầu trang/chân trang của các section (chỉ khi `fidelity`). */
  headerFooter?: HeaderFooterModel;
  /** Đánh số danh sách và chú thích cho bản PDF / In (chỉ khi `fidelity`). */
  print?: PrintInfo;
  /**
   * Chỉ khi `deferVectors`: ảnh EMF/WMF của đầu/chân trang và chú thích (HTML mang `data-tk-vkey`) cần chuyển
   * trong worker. Ảnh EMF/WMF trong thân giữ nguyên data URI gốc (`data:image/x-emf;base64,…`).
   */
  vectorJobs?: VectorJob[];
}

export interface ImportOptions {
  /**
   * Gắn mã khối vào HTML (`data-tk-id`) và trả `source` để `exportDocx` ghép vào gói gốc khi lưu.
   * Tham chiếu chú thích cuối trang thành phần tử giữ chỗ; danh sách chú thích không còn nối cuối HTML.
   */
  fidelity?: boolean;
  /**
   * Không chuyển EMF/WMF → SVG khi mở (trình soạn chuyển trong Web Worker, hủy cứng được). Ảnh trong thân giữ dữ
   * liệu siêu tệp gốc (để lưu lại được); ảnh trong đầu/chân trang/chú thích thành ô chờ, liệt kê ở `vectorJobs`.
   */
  deferVectors?: boolean;
}

function toArrayBuffer(bytes: Uint8Array): ArrayBuffer {
  return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
}

/** Kiểm tra cấu trúc gói để báo phần chưa hỗ trợ. */
export async function inspectDocx(bytes: Uint8Array): Promise<{ warnings: ImportWarning[]; page?: ImportResult["page"] }> {
  const zip = await JSZip.loadAsync(bytes);
  const names = Object.keys(zip.files);
  const warnings = new Set<ImportWarning>();
  const docXml = (await zip.file("word/document.xml")?.async("string")) ?? "";
  if (names.some((n) => /^word\/(header|footer)\d*\.xml$/.test(n)) || /<w:(headerReference|footerReference)\b/.test(docXml)) warnings.add("headerFooter");
  // Chèn/xóa chữ và nhận xét được hỗ trợ (DOC-07). Phần CHƯA giữ được thì cảnh báo:
  // - thay đổi định dạng (rPrChange/pPrChange/…): lịch sử định dạng được coi như đã chấp nhận;
  // - dấu đoạn bị chèn/xóa (tách/nối đoạn): việc tách/nối được coi như đã chấp nhận.
  if (/<w:(rPrChange|pPrChange|sectPrChange|tblPrChange|tcPrChange|trPrChange|tblGridChange|numberingChange)\b/.test(docXml)) warnings.add("formatChanges");
  if (/<w:pPr\b(?:(?!<\/w:pPr>)[\s\S])*?<w:rPr\b(?:(?!<\/w:rPr>)[\s\S])*?<w:(ins|del)\b[^>]*\/>/.test(docXml)) warnings.add("trackChanges");
  const sectCount = (docXml.match(/<w:sectPr\b/g) ?? []).length;
  if (sectCount > 1) warnings.add("sections");
  if (/<c:chart\b|<dgm:|<w:object\b|<wps:txbx\b|<v:textbox\b|<m:oMath\b|<w14:|<w:sdt\b/.test(docXml)) warnings.add("unsupportedObjects");
  const fn = (await zip.file("word/footnotes.xml")?.async("string")) ?? "";
  if ((fn.match(/<w:footnote\b/g) ?? []).length > 2) warnings.add("footnotes");
  // Trường khác Mục lục (TOC) chưa được giữ khi lưu.
  const instrs = [...docXml.matchAll(/<w:instrText\b[^>]*>([^<]*)<\/w:instrText>/g)].map((m) => m[1].trim());
  const simple = [...docXml.matchAll(/<w:fldSimple\b[^>]*w:instr="([^"]*)"/g)].map((m) => m[1].trim());
  if ([...instrs, ...simple].some((x) => x && !/^TOC\b/i.test(x))) warnings.add("fields");
  if (names.some((n) => /vbaProject\.bin$/i.test(n))) warnings.add("macro");

  // Thiết lập trang của section cuối.
  let page: ImportResult["page"];
  // Section cuối = sectPr cấp thân cuối cùng (không lấy sectPr lồng trong w:sectPrChange, không bắt từ sectPr đầu).
  const sect = sectionList(docXml).at(-1)?.xml;
  if (sect) {
    const pg = /<w:pgSz\b([^>]*)\/?>/.exec(sect)?.[1] ?? "";
    const mar = /<w:pgMar\b([^>]*)\/?>/.exec(sect)?.[1] ?? "";
    const attr = (s: string, k: string) => {
      const m = new RegExp(`w:${k}="(-?\\d+)"`).exec(s);
      return m ? Number(m[1]) : undefined;
    };
    const w = attr(pg, "w");
    const h = attr(pg, "h");
    const landscape = /w:orient="landscape"/.test(pg) || (!!w && !!h && w > h);
    const short = Math.min(w ?? 11906, h ?? 16838);
    page = {
      pageSize: Math.abs(short - 12240) < 120 ? "Letter" : "A4",
      landscape,
      margins: {
        top: attr(mar, "top") ?? 1134,
        right: attr(mar, "right") ?? 1134,
        bottom: attr(mar, "bottom") ?? 1134,
        left: attr(mar, "left") ?? 1701,
      },
    };
  }
  return { warnings: [...warnings], page };
}

/**
 * Ảnh EMF/WMF (Chromium không vẽ được) → SVG; không chuyển được → ô thay thế có ghi chú. Một phiên cho cả tài liệu:
 * hạn chót chung, ảnh trùng nội dung chỉ chuyển một lần, tổng dung lượng ảnh vector có trần.
 */
function convertVectorImages(html: string): string {
  const session = new VectorSession();
  let budgetLeft = 60 * 1024 * 1024;
  const seen = new Map<string, string | null>();
  return html.replace(/(<img\b[^>]*?)\ssrc="data:image\/(x-emf|emf|x-wmf|wmf|x-msmetafile);base64,([^"]*)"/gi, (_m, head: string, kind: string, data: string) => {
    let uri: string | null | undefined = seen.get(data);
    if (uri === undefined) {
      uri = null;
      try {
        const bytes = base64ToBytes(data);
        budgetLeft -= bytes.length;
        if (budgetLeft >= 0) uri = session.uri(bytes, /wmf|msmetafile/i.test(kind) ? "wmf" : "emf");
      } catch {
        uri = null;
      }
      seen.set(data, uri);
    }
    return `${head} data-tk-vector="${uri ? "1" : "0"}" src="${uri ?? vectorPlaceholderUri()}"`;
  });
}

/** DOCX → HTML (ảnh nội tuyến dạng data URI) kèm cảnh báo năng lực. */
export async function importDocx(bytes: Uint8Array, opts: ImportOptions = {}): Promise<ImportResult> {
  const info = await inspectDocx(bytes);
  const zip = await JSZip.loadAsync(bytes);
  const original = (await zip.file("word/document.xml")?.async("string")) ?? "";
  const prefix = opts.fidelity ? newPrefix() : "";
  // Trường/công thức nằm trong đoạn → chỗ giữ chỉ đọc (giữ XML gốc khi lưu, kể cả khi sửa chữ quanh nó).
  const markedRaw = prefix ? markDocumentXml(original, prefix) : null;
  const marked = markedRaw ? placeholderInlineObjects(markedRaw) : null;
  let docXml = marked ?? original;
  const hasReview = /<w:(ins|del|moveFrom|moveTo)\b[^/>]*>|<w:commentRangeStart\b/.test(docXml);
  let revisions: ReturnType<typeof preprocessReviewXml>["revisions"] = [];
  if (hasReview) {
    const pre = preprocessReviewXml(docXml);
    revisions = pre.revisions;
    docXml = pre.xml;
  }
  let input = bytes;
  if (docXml !== original) {
    zip.file("word/document.xml", docXml);
    input = await zip.generateAsync({ type: "uint8array" });
  }
  const res = await mammoth.convertToHtml(mammothInput(input), { styleMap: STYLE_MAP, includeDefaultStyleMap: true, ignoreEmptyParagraphs: false });
  const raw = hasReview ? applyReviewMarkers(res.value, revisions) : res.value;
  let html = opts.deferVectors ? raw : convertVectorImages(raw);
  const commentsXml = await zip.file("word/comments.xml")?.async("string");
  const extXml = await zip.file("word/commentsExtended.xml")?.async("string");
  const comments = commentsXml ? parseComments(commentsXml, extXml) : [];
  if (!marked) return { html, warnings: info.warnings, page: info.page, comments };
  html = annotateHtml(html, prefix, directAlignments(original));
  // Lưu đè vào gói gốc giữ header/footer, nhiều section, chú thích cuối trang; trường/đối tượng lạ giữ nếu đoạn chứa nó không bị sửa.
  const warnings = info.warnings
    .filter((w) => w !== "headerFooter" && w !== "sections" && w !== "footnotes")
    .map((w): ImportWarning => (w === "fields" ? "fieldsKept" : w === "unsupportedObjects" ? "objectsKept" : w));
  const vectors = opts.deferVectors ? new Map<string, VectorJob>() : undefined;
  const headerFooter = await readHeaderFooter(bytes, { vectors });
  const print = await readPrintInfo(bytes, { vectors });
  return { html, warnings, page: info.page, comments, source: { bytes, prefix, page: info.page }, headerFooter, print, ...(vectors ? { vectorJobs: [...vectors.values()] } : {}) };
}

export async function docxToText(bytes: Uint8Array): Promise<string> {
  const res = await mammoth.extractRawText(mammothInput(bytes));
  return res.value;
}

/** Node đọc `buffer`, bản browser đọc `arrayBuffer` — truyền cả hai. */
function mammothInput(bytes: Uint8Array): never {
  const ab = toArrayBuffer(bytes);
  return { arrayBuffer: ab, buffer: ab } as never;
}
