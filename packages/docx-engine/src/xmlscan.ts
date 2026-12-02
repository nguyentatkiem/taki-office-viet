/**
 * Quét XML OOXML dạng chuỗi (không dựng DOM): tìm phần tử con cân bằng, đọc/ghi phần tử con theo
 * thứ tự lược đồ. Đủ cho document.xml do Word/LibreOffice/docx tạo (không có CDATA trong thân).
 */

export interface XmlEl {
  /** Tên đầy đủ có tiền tố, ví dụ "w:p". */
  name: string;
  /** Vị trí bắt đầu/kết thúc (không gồm) trong chuỗi gốc. */
  start: number;
  end: number;
  /** Toàn bộ phần tử. */
  xml: string;
}

const TAG_SRC = /<(\/?)([A-Za-z_][\w.:-]*)((?:\s+[^\s=/>]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<!\[CDATA\[[\s\S]*?\]\]>/.source;

/** Các phần tử con cấp một của đoạn XML (bỏ qua chữ, chú thích, chỉ thị). */
export function children(xml: string, from = 0, to = xml.length): XmlEl[] {
  const out: XmlEl[] = [];
  const TAG = new RegExp(TAG_SRC, "g");
  TAG.lastIndex = from;
  let depth = 0;
  let cur: { name: string; start: number } | null = null;
  for (let m = TAG.exec(xml); m && m.index < to; m = TAG.exec(xml)) {
    if (!m[2]) continue; // chú thích / chỉ thị
    const closing = m[1] === "/";
    const selfClose = m[4] === "/";
    const name = m[2];
    if (!closing) {
      if (depth === 0) cur = { name, start: m.index };
      if (selfClose) {
        if (depth === 0 && cur) {
          const end = m.index + m[0].length;
          out.push({ name, start: cur.start, end, xml: xml.slice(cur.start, end) });
          cur = null;
        }
      } else depth++;
    } else {
      depth--;
      if (depth === 0 && cur) {
        const end = m.index + m[0].length;
        out.push({ name: cur.name, start: cur.start, end, xml: xml.slice(cur.start, end) });
        cur = null;
      }
      if (depth < 0) break; // thẻ đóng của phần tử cha
    }
  }
  return out;
}

/** Thẻ mở của phần tử (gồm thuộc tính). */
export function startTag(el: string): string {
  const re = new RegExp(TAG_SRC, "g");
  for (let m = re.exec(el); m; m = re.exec(el)) if (m[2]) return m[0];
  return "";
}

/** Nội dung bên trong phần tử ("" nếu tự đóng). */
export function innerOf(el: string): string {
  const st = startTag(el);
  if (st.endsWith("/>")) return "";
  const close = el.lastIndexOf("</");
  return el.slice(st.length, close < st.length ? st.length : close);
}

export function elementName(el: string): string {
  return /^<([\w.:-]+)/.exec(el)?.[1] ?? "";
}

/** Phần tử con đầu tiên tên `name`. */
export function child(xml: string, name: string): XmlEl | undefined {
  return children(xml).find((c) => c.name === name);
}

/** Thân của phần tử cha: các phần tử con của innerOf(el). */
export function kids(el: string): XmlEl[] {
  return children(innerOf(el));
}

export function attr(tagOrEl: string, name: string): string | undefined {
  const st = startTag(tagOrEl) || tagOrEl;
  const m = new RegExp(`\\s${name.replace(/[.:]/g, "\\$&")}\\s*=\\s*"([^"]*)"`).exec(st);
  return m ? m[1] : undefined;
}

export function unescapeXml(s: string): string {
  return s
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-f]+);/gi, (_, h: string) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (_, d: string) => String.fromCodePoint(Number(d)))
    .replace(/&amp;/g, "&");
}

/**
 * Đặt (hoặc xóa, khi `value` = null) phần tử con `name` trong phần tử thuộc tính (w:pPr/w:rPr…),
 * giữ thứ tự lược đồ theo `order`. Phần tử con không có trong `order` giữ vị trí cuối tương đối.
 */
export function setChild(prEl: string, name: string, value: string | null, order: readonly string[], wrapper: string): string {
  const list = prEl ? kids(prEl).map((k) => ({ name: k.name, xml: k.xml })) : [];
  const filtered = list.filter((k) => k.name !== name);
  if (value) filtered.push({ name, xml: value });
  return rebuild(prEl, filtered, order, wrapper);
}

/** Dựng lại phần tử thuộc tính từ danh sách con, sắp theo lược đồ. */
export function rebuild(prEl: string, list: { name: string; xml: string }[], order: readonly string[], wrapper: string): string {
  const rank = (n: string) => {
    const i = order.indexOf(n);
    return i < 0 ? order.length : i;
  };
  const sorted = list.map((k, i) => ({ ...k, i })).sort((a, b) => rank(a.name) - rank(b.name) || a.i - b.i);
  if (!sorted.length) return "";
  const open = prEl ? startTag(prEl).replace(/\/>$/, ">") : `<${wrapper}>`;
  return `${open}${sorted.map((k) => k.xml).join("")}</${wrapper}>`;
}

/** Thứ tự phần tử con của w:pPr (CT_PPr). */
export const PPR_ORDER = [
  "w:pStyle", "w:keepNext", "w:keepLines", "w:pageBreakBefore", "w:framePr", "w:widowControl", "w:numPr", "w:suppressLineNumbers", "w:pBdr", "w:shd", "w:tabs",
  "w:suppressAutoHyphens", "w:kinsoku", "w:wordWrap", "w:overflowPunct", "w:topLinePunct", "w:autoSpaceDE", "w:autoSpaceDN", "w:bidi", "w:adjustRightInd", "w:snapToGrid",
  "w:spacing", "w:ind", "w:contextualSpacing", "w:mirrorIndents", "w:suppressOverlap", "w:jc", "w:textDirection", "w:textAlignment", "w:textboxTightWrap", "w:outlineLvl",
  "w:divId", "w:cnfStyle", "w:rPr", "w:sectPr", "w:pPrChange",
] as const;

/** Thứ tự phần tử con của w:rPr (CT_RPr). */
export const RPR_ORDER = [
  "w:rStyle", "w:rFonts", "w:b", "w:bCs", "w:i", "w:iCs", "w:caps", "w:smallCaps", "w:strike", "w:dstrike", "w:outline", "w:shadow", "w:emboss", "w:imprint", "w:noProof",
  "w:snapToGrid", "w:vanish", "w:webHidden", "w:color", "w:spacing", "w:w", "w:kern", "w:position", "w:sz", "w:szCs", "w:highlight", "w:u", "w:effect", "w:bdr", "w:shd",
  "w:fitText", "w:vertAlign", "w:rtl", "w:cs", "w:em", "w:lang", "w:eastAsianLayout", "w:specVanish", "w:oMath", "w:rPrChange",
] as const;

/** Thứ tự con của w:sectPr (CT_SectPr). */
export const SECTPR_ORDER = [
  "w:headerReference", "w:footerReference", "w:footnotePr", "w:endnotePr", "w:type", "w:pgSz", "w:pgMar", "w:paperSrc", "w:pgBorders", "w:lnNumType", "w:pgNumType",
  "w:cols", "w:formProt", "w:vAlign", "w:noEndnote", "w:titlePg", "w:textDirection", "w:bidi", "w:rtlGutter", "w:docGrid", "w:printerSettings", "w:sectPrChange",
] as const;
