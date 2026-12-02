/**
 * Đối tượng nội tuyến trình soạn không biểu diễn được nhưng phải giữ khi sửa đoạn chứa nó:
 * - trường (DATE, REF, PAGEREF, HYPERLINK, MERGEFIELD, SEQ…): `w:fldSimple` hoặc chuỗi run `w:fldChar` begin…end
 *   nằm trọn trong một đoạn;
 * - công thức: `m:oMath` / `m:oMathPara` là con trực tiếp của đoạn.
 *
 * Khi mở (chế độ giữ định dạng), mỗi đối tượng được thay bằng một liên kết neo `#tkop-<n>` để mammoth sinh `<a>`,
 * rồi `annotateHtml` đổi thành phần tử giữ chỗ `data-tk-opaque="op:<n>"` (ô chỉ đọc trong trình soạn). Khi lưu, chỗ giữ
 * được thay lại bằng XML gốc của đối tượng — cùng thứ tự quét trên document.xml gốc nên mã `<n>` khớp nhau.
 */
import { attr, children, kids, unescapeXml } from "./xmlscan";

export interface InlineObj {
  /** Vị trí tuyệt đối trong document.xml. */
  start: number;
  end: number;
  xml: string;
  /** Chữ hiển thị (kết quả trường / chữ của công thức). */
  label: string;
  kind: "field" | "equation";
}

const textOf = (xml: string, tag: "w:t" | "m:t"): string => {
  let s = "";
  for (const m of xml.matchAll(new RegExp(`<${tag}(?:\\s[^>]*)?>([^<]*)</${tag}>`, "g"))) s += unescapeXml(m[1]);
  return s;
};

/** Chuỗi lệnh của trường ngoài cùng (bỏ lệnh của trường lồng). */
function outerInstr(xml: string): string {
  if (xml.startsWith("<w:fldSimple")) return unescapeXml(attr(xml, "w:instr") ?? "");
  let depth = 0;
  let s = "";
  for (const m of xml.matchAll(/<w:fldChar\b[^>]*w:fldCharType="(begin|separate|end)"|<w:instrText(?:\s[^>]*)?>([^<]*)<\/w:instrText>/g)) {
    if (m[1] === "begin") depth++;
    else if (m[1] === "end") depth--;
    else if (m[1] === undefined && depth === 1) s += unescapeXml(m[2]);
  }
  return s;
}

/** Phần kết quả của trường ngoài cùng (sau separate ở mức 1 tới end ngoài cùng). */
function outerResult(xml: string): string {
  if (xml.startsWith("<w:fldSimple")) return xml;
  let depth = 0;
  for (const m of xml.matchAll(/<w:fldChar\b[^>]*w:fldCharType="(begin|separate|end)"/g)) {
    if (m[1] === "begin") depth++;
    else if (m[1] === "end") depth--;
    else if (depth === 1) return xml.slice(m.index!);
  }
  return "";
}

/** Nhãn của trường: kết quả hiển thị của trường ngoài cùng, nếu trống thì mã trường. */
function fieldLabel(xml: string): string {
  const result = textOf(outerResult(xml), "w:t");
  if (result.trim()) return result;
  const code = outerInstr(xml).trim().split(/\s+/)[0] ?? "";
  return code ? `{${code.toUpperCase()}}` : "{TRƯỜNG}";
}

/**
 * Trường có thể thành ô chỉ đọc. Không gộp (để trình soạn hiển thị kết quả như cũ) khi:
 * - kết quả chứa hình/đối tượng (INCLUDEPICTURE…) — ô chữ sẽ làm mất hình;
 * - trường HYPERLINK — giữ liên kết bấm được;
 * - bên trong có nhận xét / chú thích cuối trang / chú thích cuối tài liệu — các phần đó do trình soạn quản lý riêng.
 */
export function chippableField(xml: string): boolean {
  if (/<w:drawing\b|<w:pict\b|<w:object\b|<mc:AlternateContent\b|<v:shape\b|<w:commentRangeStart\b|<w:commentRangeEnd\b|<w:commentReference\b|<w:footnoteReference\b|<w:endnoteReference\b/.test(xml)) return false;
  return !/^\s*HYPERLINK\b/i.test(outerInstr(xml));
}

/** Đối tượng là con trực tiếp của một đoạn (`pXml` là toàn bộ phần tử w:p, `base` là vị trí của nó). */
export function scanParagraph(pXml: string, base: number, out: InlineObj[]): void {
  const open = /^<w:p\b[^>]*>/.exec(pXml);
  if (!open) return;
  let depth = 0;
  let fStart = -1;
  for (const k of children(pXml, open[0].length)) {
    if (k.name === "m:oMath" || k.name === "m:oMathPara") {
      if (depth > 0) continue;
      out.push({ start: base + k.start, end: base + k.end, xml: k.xml, label: textOf(k.xml, "m:t") || "[Công thức]", kind: "equation" });
      continue;
    }
    if (k.name === "w:fldSimple" && depth === 0) {
      if (chippableField(k.xml)) out.push({ start: base + k.start, end: base + k.end, xml: k.xml, label: fieldLabel(k.xml), kind: "field" });
      continue;
    }
    if (k.name !== "w:r") continue;
    for (const x of kids(k.xml)) {
      if (x.name !== "w:fldChar") continue;
      const t = attr(x.xml, "w:fldCharType");
      if (t === "begin") {
        if (depth === 0) fStart = k.start;
        depth++;
      } else if (t === "end" && depth > 0) {
        depth--;
        if (depth === 0 && fStart >= 0) {
          const xml = pXml.slice(fStart, k.end);
          if (chippableField(xml)) out.push({ start: base + fStart, end: base + k.end, xml, label: fieldLabel(xml), kind: "field" });
          fStart = -1;
        }
      }
    }
  }
  // Trường chưa đóng trong đoạn (trường nhiều đoạn như TOC): không đụng tới.
}

/** Mọi đối tượng nội tuyến trong thân tài liệu, theo thứ tự xuất hiện. */
export function findInlineObjects(docXml: string): InlineObj[] {
  const open = /<w:body\b[^>]*>/.exec(docXml);
  if (!open) return [];
  const out: InlineObj[] = [];
  const visit = (xml: string, from: number, base: number) => {
    for (const el of children(xml, from)) {
      if (el.name === "w:p") scanParagraph(el.xml, base + el.start, out);
      else if (el.name === "w:sectPr" || el.name === "w:r") continue;
      else {
        // Vùng chứa (bảng, hàng, ô, sdt, customXml…): tìm đoạn bên trong.
        const so = /^<[^>]*>/.exec(el.xml);
        if (so && !so[0].endsWith("/>")) visit(el.xml, so[0].length, base + el.start);
      }
    }
  };
  visit(docXml, open.index + open[0].length, 0);
  return out;
}

/**
 * Khóa giữ chỗ của đối tượng thứ n (dùng chung cho mở và lưu). Mang tiền tố riêng của tài liệu: ô dán từ tài liệu
 * khác không trùng khóa với trường của tài liệu này (khi lưu thành chữ thường).
 */
export const opaqueKey = (prefix: string, n: number) => `op:${prefix}:${n}`;
export const OPAQUE_ANCHOR = "tkop-";

const escXml = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

/** document.xml → bản để mammoth đọc: mỗi đối tượng thành một liên kết neo mang nhãn. */
export function placeholderInlineObjects(docXml: string): string {
  const objs = findInlineObjects(docXml);
  let out = docXml;
  for (let i = objs.length - 1; i >= 0; i--) {
    const o = objs[i];
    const label = escXml(o.label.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, "") || " ");
    const ph = `<w:hyperlink w:anchor="${OPAQUE_ANCHOR}${i}"><w:r><w:t xml:space="preserve">${label}</w:t></w:r></w:hyperlink>`;
    out = out.slice(0, o.start) + ph + out.slice(o.end);
  }
  return out;
}

/** Khóa → XML gốc (cho bước ghép khi lưu). */
export function inlineObjectMap(docXml: string, prefix: string): Map<string, string> {
  return new Map(findInlineObjects(docXml).map((o, i) => [opaqueKey(prefix, i), o.xml]));
}
