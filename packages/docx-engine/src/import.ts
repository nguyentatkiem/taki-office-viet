import JSZip from "jszip";
import mammoth from "mammoth";
import type { PageSetup } from "./html-to-docx";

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
export type ImportWarning = "headerFooter" | "trackChanges" | "comments" | "sections" | "unsupportedObjects" | "footnotes" | "fields" | "macro";

export interface ImportResult {
  html: string;
  warnings: ImportWarning[];
  page?: PageSetup & { pageSize?: "A4" | "Letter" };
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
  if (/<w:(ins|del|moveFrom|moveTo)\b/.test(docXml)) warnings.add("trackChanges");
  const commentsXml = (await zip.file("word/comments.xml")?.async("string")) ?? "";
  if (/<w:comment\b/.test(commentsXml) || /<w:commentRangeStart\b/.test(docXml)) warnings.add("comments");
  const sectCount = (docXml.match(/<w:sectPr\b/g) ?? []).length;
  if (sectCount > 1) warnings.add("sections");
  if (/<c:chart\b|<dgm:|<w:object\b|<wps:txbx\b|<v:textbox\b|<m:oMath\b|<w14:|<w:sdt\b/.test(docXml)) warnings.add("unsupportedObjects");
  const fn = (await zip.file("word/footnotes.xml")?.async("string")) ?? "";
  if ((fn.match(/<w:footnote\b/g) ?? []).length > 2) warnings.add("footnotes");
  if (/<w:fldSimple\b|<w:fldChar\b/.test(docXml)) warnings.add("fields");
  if (names.some((n) => /vbaProject\.bin$/i.test(n))) warnings.add("macro");

  // Thiết lập trang của section cuối.
  let page: ImportResult["page"];
  const sect = /<w:sectPr\b[\s\S]*?<\/w:sectPr>(?![\s\S]*<w:sectPr\b)/.exec(docXml)?.[0];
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

/** DOCX → HTML (ảnh nội tuyến dạng data URI) kèm cảnh báo năng lực. */
export async function importDocx(bytes: Uint8Array): Promise<ImportResult> {
  const info = await inspectDocx(bytes);
  const res = await mammoth.convertToHtml(mammothInput(bytes), { styleMap: STYLE_MAP, includeDefaultStyleMap: true, ignoreEmptyParagraphs: false });
  return { html: res.value, warnings: info.warnings, page: info.page };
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
