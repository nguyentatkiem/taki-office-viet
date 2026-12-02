/**
 * OpenDocument (ODT/ODS/ODP, OASIS 1.2/1.3): đọc content.xml + styles.xml → mô hình trung gian.
 * ZIP mở qua zip-gate (chống zip bomb/path traversal); XML có DOCTYPE/ENTITY bị từ chối.
 */
import { XMLParser } from "fast-xml-parser";
import type JSZip from "jszip";
import { openZipSafely, verifyZipInflation } from "@taki/zip-gate";
import { cellKey, LIMITS, type Deck, type Para, type Run, type Sheet, type SheetCell, type SlideBox, type Table, type TextDoc, type Workbook } from "./model";
import { FUNCTION_NAMES, quoteSheet } from "./xls";

export class OdfError extends Error {}

export type OdfKind = "odt" | "ods" | "odp";

const MIME: Record<string, OdfKind> = {
  "application/vnd.oasis.opendocument.text": "odt",
  "application/vnd.oasis.opendocument.text-template": "odt",
  "application/vnd.oasis.opendocument.spreadsheet": "ods",
  "application/vnd.oasis.opendocument.spreadsheet-template": "ods",
  "application/vnd.oasis.opendocument.presentation": "odp",
  "application/vnd.oasis.opendocument.presentation-template": "odp",
};

/** Giới hạn giải nén cho ODF (nhỏ hơn OOXML: tài liệu văn phòng thông thường). */
const ODF_MAX_UNCOMPRESSED = 256 * 1024 * 1024;
/** Tổng byte ảnh đưa vào tệp đầu ra (mỗi lần dùng tính một lần) — chống một ảnh được tham chiếu hàng nghìn lần. */
const IMAGE_OUTPUT_BUDGET = 100 * 1024 * 1024;
const MAX_XML = 200 * 1024 * 1024;
const MAX_IMAGE = 30 * 1024 * 1024;

export interface OdfPackage {
  kind: OdfKind;
  zip: JSZip;
  encrypted: boolean;
  macros: boolean;
  /** Ảnh đã giải nén theo href (giải nén một lần). */
  images?: Map<string, { data: Uint8Array; ext: "png" | "jpg" | "gif" | "bmp" | "svg" } | null>;
  imageBytesUsed?: number;
}

type ImageExt = "png" | "jpg" | "gif" | "bmp" | "svg";

/** Đọc ảnh trong gói theo href: chỉ đường dẫn nội bộ an toàn, giải nén một lần, kiểm kích thước khai báo trước khi giải nén, có ngân sách tổng. */
async function loadImage(pkg: OdfPackage, href: string): Promise<{ data: Uint8Array; ext: ImageExt } | null> {
  pkg.images ??= new Map();
  pkg.imageBytesUsed ??= 0;
  let img = pkg.images.get(href);
  if (img === undefined) {
    img = null;
    const f = /^[A-Za-z0-9_./ -]+$/.test(href) && !href.includes("..") ? pkg.zip.file(href) : null;
    const declared = (f as unknown as { _data?: { uncompressedSize?: number } } | null)?._data?.uncompressedSize ?? 0;
    if (f && declared <= MAX_IMAGE) {
      const data = new Uint8Array(await f.async("uint8array"));
      const ext = imageExt(href, data);
      if (ext && data.length <= MAX_IMAGE) img = { data, ext };
    }
    pkg.images.set(href, img);
  }
  if (!img) return null;
  if (pkg.imageBytesUsed + img.data.length > IMAGE_OUTPUT_BUDGET) return null;
  pkg.imageBytesUsed += img.data.length;
  return img;
}

/** Thuộc tính số nguyên dương (lặp/gộp), kẹp trong [1, max]. */
function posInt(v: string | undefined, max: number): number {
  const n = parseInt(v ?? "1", 10);
  return Number.isFinite(n) && n >= 1 ? Math.min(n, max) : 1;
}

type XNode = Record<string, unknown>;

const parser = new XMLParser({
  preserveOrder: true,
  ignoreAttributes: false,
  attributeNamePrefix: "",
  trimValues: false,
  parseTagValue: false,
  parseAttributeValue: false,
  processEntities: true,
  htmlEntities: false,
});

function parseXml(xml: string): XNode[] {
  if (xml.length > MAX_XML) throw new OdfError("xmlTooLarge");
  if (/<!DOCTYPE|<!ENTITY/i.test(xml.slice(0, 4096)) || /<!ENTITY/i.test(xml)) throw new OdfError("doctype");
  return parser.parse(xml) as XNode[];
}

const tagOf = (n: XNode): string => Object.keys(n).find((k) => k !== ":@") ?? "";
const attrs = (n: XNode): Record<string, string> => (n[":@"] as Record<string, string>) ?? {};
const kids = (n: XNode): XNode[] => {
  const t = tagOf(n);
  const v = n[t];
  return Array.isArray(v) ? (v as XNode[]) : [];
};
const isText = (n: XNode) => "#text" in n;
function find(nodes: XNode[], tag: string): XNode | undefined {
  for (const n of nodes) if (tagOf(n) === tag) return n;
  return undefined;
}
function findDeep(nodes: XNode[], tag: string, depth = 0): XNode | undefined {
  if (depth > 12) return undefined;
  for (const n of nodes) {
    if (tagOf(n) === tag) return n;
    const r = findDeep(kids(n), tag, depth + 1);
    if (r) return r;
  }
  return undefined;
}

/** Độ dài ODF ("2.5cm", "1in", "12pt", "20mm", "100px") → inch. */
export function toInch(v: string | undefined): number {
  if (!v) return 0;
  const m = /^(-?[\d.]+)\s*(cm|mm|in|pt|pc|px)?$/.exec(v.trim());
  if (!m) return 0;
  const n = parseFloat(m[1]);
  if (!Number.isFinite(n)) return 0;
  switch (m[2]) {
    case "cm":
      return n / 2.54;
    case "mm":
      return n / 25.4;
    case "pt":
      return n / 72;
    case "pc":
      return n / 6;
    case "px":
      return n / 96;
    default:
      return n;
  }
}

/** `light`: chỉ đọc mimetype + manifest (phân loại nhanh, không giải nén toàn bộ gói). */
export async function openOdf(bytes: Uint8Array, opts: { light?: boolean } = {}): Promise<OdfPackage> {
  const zip = await openZipSafely(bytes);
  if (!opts.light) await verifyZipInflation(zip, ODF_MAX_UNCOMPRESSED);
  const small = async (name: string) => {
    const f = zip.file(name);
    const size = (f as unknown as { _data?: { uncompressedSize?: number } } | null)?._data?.uncompressedSize ?? 0;
    return f && size <= 2 * 1024 * 1024 ? await f.async("string") : "";
  };
  const mt = (await small("mimetype")).trim();
  let kind = MIME[mt];
  const manifestXml = await small("META-INF/manifest.xml");
  if (!kind) {
    const m = /manifest:full-path="\/"[^>]*manifest:media-type="([^"]+)"|manifest:media-type="([^"]+)"[^>]*manifest:full-path="\/"/.exec(manifestXml);
    kind = MIME[(m?.[1] ?? m?.[2] ?? "").trim()];
  }
  if (!kind) throw new OdfError("notOdf");
  // Không phụ thuộc tiền tố namespace (tệp có thể khai báo prefix khác "manifest:").
  const encrypted = /<(?:[A-Za-z_][\w.-]*:)?encryption-data[\s/>]/.test(manifestXml);
  const macros = Object.keys(zip.files).some((n) => /^(Basic|Scripts)\//.test(n));
  return { kind, zip, encrypted, macros };
}

async function readXmlPart(zip: JSZip, name: string): Promise<XNode[]> {
  const f = zip.file(name);
  if (!f) return [];
  return parseXml(await f.async("string"));
}

// ---------- Kiểu chữ/đoạn ----------

interface StyleInfo {
  family: string;
  parent?: string;
  text: Partial<Run>;
  align?: Para["align"];
  /** ODS: định dạng số của ô. */
  dataStyle?: string;
  bold?: boolean;
  italic?: boolean;
  columnWidthIn?: number;
  displayHidden?: boolean;
  outlineLevel?: number;
}

function readStyles(roots: XNode[][], fontFaces: Map<string, string>): Map<string, StyleInfo> {
  const map = new Map<string, StyleInfo>();
  const visit = (nodes: XNode[]) => {
    for (const n of nodes) {
      const t = tagOf(n);
      if (t === "style:style" || t === "style:default-style") {
        const a = attrs(n);
        const info: StyleInfo = { family: a["style:family"] ?? "", parent: a["style:parent-style-name"], text: {}, dataStyle: a["style:data-style-name"] };
        if (a["style:default-outline-level"]) info.outlineLevel = parseInt(a["style:default-outline-level"], 10);
        for (const c of kids(n)) {
          const ca = attrs(c);
          const ct = tagOf(c);
          if (ct === "style:text-properties") {
            if (ca["fo:font-weight"] === "bold" || Number(ca["fo:font-weight"]) >= 600) info.text.bold = true;
            else if (ca["fo:font-weight"]) info.text.bold = false;
            if (ca["fo:font-style"] === "italic" || ca["fo:font-style"] === "oblique") info.text.italic = true;
            else if (ca["fo:font-style"]) info.text.italic = false;
            const ul = ca["style:text-underline-style"];
            if (ul) info.text.underline = ul !== "none";
            const lt = ca["style:text-line-through-style"];
            if (lt) info.text.strike = lt !== "none";
            if (/^#[0-9a-f]{6}$/i.test(ca["fo:color"] ?? "")) info.text.color = ca["fo:color"].slice(1).toUpperCase();
            const fs = ca["fo:font-size"];
            if (fs && /pt$/.test(fs)) info.text.sizePt = parseFloat(fs);
            const fn = ca["style:font-name"];
            if (fn) info.text.font = fontFaces.get(fn) ?? fn;
            else if (ca["fo:font-family"]) info.text.font = ca["fo:font-family"].replace(/^'|'$/g, "");
          } else if (ct === "style:paragraph-properties") {
            const al = ca["fo:text-align"];
            if (al) info.align = al === "center" ? "center" : al === "end" || al === "right" ? "right" : al === "justify" ? "justify" : "left";
          } else if (ct === "style:table-column-properties") {
            info.columnWidthIn = toInch(ca["style:column-width"]);
          } else if (ct === "style:table-properties") {
            if (ca["table:display"] === "false") info.displayHidden = true;
          }
        }
        if (a["style:name"]) map.set(a["style:name"], info);
      } else if (t === "office:styles" || t === "office:automatic-styles") visit(kids(n));
    }
  };
  for (const r of roots) for (const n of r) if (tagOf(n) === "office:document-styles" || tagOf(n) === "office:document-content") visit(kids(n));
  return map;
}

function resolveText(styles: Map<string, StyleInfo>, name: string | undefined): Partial<Run> {
  const chain: Partial<Run>[] = [];
  let cur = name;
  const seen = new Set<string>();
  while (cur && !seen.has(cur) && seen.size < 32) {
    seen.add(cur);
    const s = styles.get(cur);
    if (!s) break;
    chain.unshift(s.text);
    cur = s.parent;
  }
  return Object.assign({}, ...chain);
}
function resolveAlign(styles: Map<string, StyleInfo>, name: string | undefined): Para["align"] {
  let cur = name;
  const seen = new Set<string>();
  while (cur && !seen.has(cur) && seen.size < 32) {
    seen.add(cur);
    const s = styles.get(cur);
    if (!s) break;
    if (s.align) return s.align;
    cur = s.parent;
  }
  return undefined;
}
function resolveHeading(styles: Map<string, StyleInfo>, name: string | undefined): number | undefined {
  let cur = name;
  const seen = new Set<string>();
  while (cur && !seen.has(cur) && seen.size < 32) {
    seen.add(cur);
    const s = styles.get(cur);
    if (!s) break;
    if (s.outlineLevel) return s.outlineLevel;
    cur = s.parent;
  }
  return undefined;
}

function readFontFaces(roots: XNode[][]): Map<string, string> {
  const m = new Map<string, string>();
  for (const r of roots)
    for (const top of r) {
      const decls = find(kids(top), "office:font-face-decls");
      for (const f of decls ? kids(decls) : []) {
        if (tagOf(f) !== "style:font-face") continue;
        const a = attrs(f);
        if (a["style:name"]) m.set(a["style:name"], (a["svg:font-family"] ?? a["style:name"]).replace(/^'|'$/g, ""));
      }
    }
  return m;
}

/** Chữ thuần của một nút (text:s, text:tab, text:line-break). */
function plainText(nodes: XNode[], depth = 0): string {
  if (depth > 40) return "";
  let s = "";
  for (const n of nodes) {
    if (isText(n)) {
      s += String(n["#text"]);
      continue;
    }
    const t = tagOf(n);
    if (t === "text:s") s += " ".repeat(Math.min(1000, parseInt(attrs(n)["text:c"] ?? "1", 10) || 1));
    else if (t === "text:tab") s += "\t";
    else if (t === "text:line-break") s += "\n";
    else if (t === "text:note" || t === "office:annotation" || t === "text:bookmark-ref" || t === "draw:frame") continue;
    else s += plainText(kids(n), depth + 1);
  }
  return s;
}

function imageExt(name: string, data: Uint8Array): "png" | "jpg" | "gif" | "bmp" | "svg" | null {
  if (data[0] === 0x89 && data[1] === 0x50) return "png";
  if (data[0] === 0xff && data[1] === 0xd8) return "jpg";
  if (data[0] === 0x47 && data[1] === 0x49) return "gif";
  if (data[0] === 0x42 && data[1] === 0x4d) return "bmp";
  if (/\.svg$/i.test(name)) return "svg";
  return null;
}

// ---------- ODT ----------

export interface OdtResult {
  doc: TextDoc;
  fonts: string[];
  notes: string[];
}

export async function readOdt(pkg: OdfPackage): Promise<OdtResult> {
  const content = await readXmlPart(pkg.zip, "content.xml");
  const stylesXml = await readXmlPart(pkg.zip, "styles.xml");
  const fontFaces = readFontFaces([content, stylesXml]);
  const styles = readStyles([stylesXml, content], fontFaces);
  const body = findDeep(content, "office:text");
  if (!body) throw new OdfError("noBody");
  const counters = { images: 0, skippedImages: 0, notes: 0, objects: 0, blocks: 0 };
  const blocks: (Para | Table)[] = [];

  const imageRun = async (frame: XNode): Promise<Para["runs"][number] | null> => {
    const img = find(kids(frame), "draw:image");
    if (!img) {
      counters.objects++;
      return null;
    }
    const href = attrs(img)["xlink:href"] ?? "";
    const loaded = await loadImage(pkg, href);
    if (!loaded || loaded.ext === "svg") {
      counters.skippedImages++;
      return null;
    }
    const { data, ext } = loaded;
    counters.images++;
    const a = attrs(frame);
    const w = Math.max(8, Math.round(toInch(a["svg:width"]) * 96)) || 200;
    const h = Math.max(8, Math.round(toInch(a["svg:height"]) * 96)) || 150;
    return { image: data, ext, widthPx: Math.min(w, 1600), heightPx: Math.min(h, 2400) };
  };

  const runsOf = async (nodes: XNode[], inherited: Partial<Run>, out: Para["runs"], depth = 0, link?: string): Promise<void> => {
    if (depth > 40) return;
    for (const n of nodes) {
      if (isText(n)) {
        out.push({ ...inherited, ...(link ? { link } : {}), text: String(n["#text"]) });
        continue;
      }
      const t = tagOf(n);
      const a = attrs(n);
      if (t === "text:span") await runsOf(kids(n), { ...inherited, ...resolveText(styles, a["text:style-name"]) }, out, depth + 1, link);
      else if (t === "text:a") await runsOf(kids(n), inherited, out, depth + 1, /^(https?:|mailto:)/i.test(a["xlink:href"] ?? "") ? a["xlink:href"] : undefined);
      else if (t === "text:s") out.push({ ...inherited, text: " ".repeat(Math.min(1000, parseInt(a["text:c"] ?? "1", 10) || 1)) });
      else if (t === "text:tab") out.push({ ...inherited, text: "\t" });
      else if (t === "text:line-break") out.push({ ...inherited, text: "\n" });
      else if (t === "draw:frame") {
        const r = await imageRun(n);
        if (r) out.push(r);
      } else if (t === "draw:a") await runsOf(kids(n), inherited, out, depth + 1);
      else if (t === "text:note") counters.notes++;
      else if (t === "office:annotation" || t.startsWith("text:bookmark") || t === "text:soft-page-break" || t.startsWith("text:reference-mark") || t === "text:sequence-ref") continue;
      else await runsOf(kids(n), inherited, out, depth + 1, link); // text:sequence, text:date, text:page-number…
    }
  };

  const paraOf = async (n: XNode, list?: Para["list"]): Promise<Para> => {
    const a = attrs(n);
    const style = a["text:style-name"];
    const runs: Para["runs"] = [];
    await runsOf(kids(n), resolveText(styles, style), runs);
    const p: Para = { type: "p", runs };
    const al = resolveAlign(styles, style);
    if (al) p.align = al;
    if (tagOf(n) === "text:h") {
      const lvl = parseInt(a["text:outline-level"] ?? "", 10) || resolveHeading(styles, style) || 1;
      p.heading = Math.min(6, Math.max(1, lvl)) as Para["heading"];
    }
    if (list) p.list = list;
    return p;
  };

  // Chỉ mục kiểu danh sách: tên → (cấp → có đánh số). Dựng một lần.
  const listIndex = new Map<string, Map<number, boolean>>();
  for (const root of [content, stylesXml]) {
    const visit = (nodes: XNode[], d = 0) => {
      if (d > 6) return;
      for (const x of nodes) {
        if (tagOf(x) === "text:list-style") {
          const name = attrs(x)["style:name"];
          if (name && !listIndex.has(name)) {
            const lv = new Map<number, boolean>();
            for (const l of kids(x)) lv.set(parseInt(attrs(l)["text:level"] ?? "1", 10), tagOf(l) === "text:list-level-style-number");
            listIndex.set(name, lv);
          }
        } else visit(kids(x), d + 1);
      }
    };
    visit(root);
  }
  const listOrdered = (styleName: string | undefined, level: number): boolean => (styleName ? listIndex.get(styleName)?.get(level + 1) ?? false : false);

  const walk = async (nodes: XNode[], into: (Para | Table)[], list?: { style?: string; level: number }, depth = 0): Promise<void> => {
    if (depth > 30) return;
    for (const n of nodes) {
      if (++counters.blocks > LIMITS.maxBlocks) throw new OdfError("tooManyBlocks");
      const t = tagOf(n);
      if (t === "text:p" || t === "text:h") into.push(await paraOf(n, list ? { level: list.level, ordered: listOrdered(list.style, list.level) } : undefined));
      else if (t === "text:list") {
        const style = attrs(n)["text:style-name"] ?? list?.style;
        const level = list ? list.level + 1 : 0;
        for (const item of kids(n)) if (tagOf(item) === "text:list-item" || tagOf(item) === "text:list-header") await walk(kids(item), into, { style, level: Math.min(level, 8) }, depth + 1);
      } else if (t === "table:table") into.push(await tableOf(n, depth));
      else if (t === "text:section" || t === "text:table-of-content" || t === "text:index-body" || t === "text:alphabetical-index" || t === "text:illustration-index") await walk(kids(n), into, list, depth + 1);
      else if (t === "draw:frame") {
        const r = await imageRun(n);
        if (r) into.push({ type: "p", runs: [r] });
      }
    }
  };

  const tableOf = async (n: XNode, depth: number): Promise<Table> => {
    const rows: Table["rows"] = [];
    const collectRows = async (nodes: XNode[]) => {
      for (const r of nodes) {
        const t = tagOf(r);
        if (t === "table:table-header-rows" || t === "table:table-rows" || t === "table:table-row-group") await collectRows(kids(r));
        else if (t === "table:table-row") {
          const cells: Table["rows"][number]["cells"] = [];
          for (const c of kids(r)) {
            if (tagOf(c) !== "table:table-cell") continue; // ô bị che bởi ô gộp: bỏ (docx dùng colSpan/rowSpan)
            const a = attrs(c);
            const inner: (Para | Table)[] = [];
            await walk(kids(c), inner, undefined, depth + 1);
            const paras = inner.flatMap((b) => (b.type === "p" ? [b] : b.rows.flatMap((rr) => rr.cells.flatMap((cc) => cc.blocks))));
            cells.push({ blocks: paras.length ? paras : [{ type: "p", runs: [] }], colSpan: posInt(a["table:number-columns-spanned"], 63), rowSpan: posInt(a["table:number-rows-spanned"], 10_000) });
          }
          if (cells.length) rows.push({ cells });
        }
      }
    };
    await collectRows(kids(n));
    let cols = 0;
    const countCols = (nodes: XNode[]) => {
      for (const c of nodes) {
        const t = tagOf(c);
        if (t === "table:table-column") cols += posInt(attrs(c)["table:number-columns-repeated"], 63);
        else if (t === "table:table-columns" || t === "table:table-header-columns" || t === "table:table-column-group") countCols(kids(c));
        if (cols >= 63) return;
      }
    };
    countCols(kids(n));
    return { type: "table", rows, ...(cols ? { cols: Math.min(cols, 63) } : {}) };
  };

  await walk(kids(body), blocks);
  const notes: string[] = [];
  if (counters.notes) notes.push(`${counters.notes} chú thích cuối trang/cuối bài không được chuyển.`);
  if (counters.skippedImages) notes.push(`${counters.skippedImages} ảnh không chuyển được (định dạng SVG/không rõ hoặc quá lớn).`);
  if (counters.objects) notes.push(`${counters.objects} đối tượng nhúng (biểu đồ, công thức, hình vẽ) không được chuyển.`);
  if (findDeep(stylesXml, "style:header") || findDeep(stylesXml, "style:footer")) notes.push("Đầu trang/chân trang không được chuyển.");
  return { doc: { blocks }, fonts: [...new Set(fontFaces.values())], notes };
}

// ---------- ODS ----------

/** Công thức OpenFormula ("of:=SUM([.A1:.B2])") → Excel A1. null nếu không dịch được an toàn. */
export function convertOfFormula(f: string): string | null {
  let s = f.replace(/^(of|oooc|msoxl):/i, "");
  if (!s.startsWith("=")) return null;
  s = s.slice(1);
  let out = "";
  let i = 0;
  const refPart = (x: string): string | null => {
    // ".A1" | "$Sheet1.A1" | "Sheet1.A1" | "'Tên sheet'.A1" | "$'Tên'.$A$1"
    const m = /^\$?(?:'((?:[^']|'')+)'|([^.'[\]]*))\.(\$?[A-Z]{1,3}\$?\d+|\$?[A-Z]{1,3}|\$?\d+)$/i.exec(x);
    if (!m) return null;
    const sheet = m[1] !== undefined ? m[1].replace(/''/g, "'") : m[2];
    return (sheet ? quoteSheet(sheet) + "!" : "") + m[3];
  };
  while (i < s.length) {
    const ch = s[i];
    if (ch === '"') {
      const j = s.indexOf('"', i + 1);
      let end = j;
      while (end !== -1 && s[end + 1] === '"') end = s.indexOf('"', end + 2);
      if (end === -1) return null;
      out += s.slice(i, end + 1);
      i = end + 1;
      continue;
    }
    if (ch === "[") {
      const j = s.indexOf("]", i);
      if (j === -1) return null;
      const inner = s.slice(i + 1, j);
      if (inner.includes("#")) return null; // tham chiếu tệp ngoài
      const parts = inner.split(":");
      if (parts.length > 2) return null;
      const a = refPart(parts[0]);
      if (!a) return null;
      if (parts.length === 2) {
        const b = refPart(parts[1]);
        if (!b) return null;
        if (b.includes("!")) {
          if (!a.includes("!") || a.split("!")[0] !== b.split("!")[0]) return null;
          out += `${a}:${b.split("!")[1]}`;
        } else out += `${a}:${b}`;
      } else out += a;
      i = j + 1;
      continue;
    }
    if (ch === ";") out += ",";
    else if (ch === "~") out += ",";
    else if (ch === "!") out += " ";
    else out += ch;
    i++;
  }
  return out;
}

/** Hàm được phép trong công thức chuyển từ ODS (tính toán thuần) — không có DDE, WEBSERVICE, HYPERLINK, INFO, CELL… */
const EXTRA_FUNCS = [
  "IFERROR", "IFNA", "SUMIFS", "COUNTIFS", "AVERAGEIF", "AVERAGEIFS", "MAXIFS", "MINIFS", "EOMONTH", "EDATE", "NETWORKDAYS", "WORKDAY", "WEEKNUM", "ISOWEEKNUM",
  "DATEDIF", "DAYS", "STDEVP", "VARP", "LARGE", "SMALL", "PERCENTILE", "QUARTILE", "MODE", "ISEVEN", "ISODD", "MROUND", "QUOTIENT", "GCD", "LCM", "RANDBETWEEN",
  "SUMSQ", "TEXTJOIN", "CONCAT", "SWITCH", "IFS", "XOR", "UNICHAR", "UNICODE", "NUMBERVALUE", "ROMAN", "ARABIC", "CORREL", "FORECAST", "SLOPE", "INTERCEPT",
  "RSQ", "AVERAGEA", "MAXA", "MINA", "COUNTA", "STDEVA", "VARA", "SUMX2MY2", "COUNTUNIQUE",
];
const ALLOWED_FUNCS = new Set([...FUNCTION_NAMES, ...EXTRA_FUNCS]);

/** Công thức (đã dịch sang Excel) chỉ dùng hàm trong danh sách cho phép và không có DDE (`|`) ngoài chuỗi. */
export function formulaAllowed(f: string): boolean {
  const bare = f.replace(/"(?:[^"]|"")*"/g, '""').replace(/'(?:[^']|'')*'!/g, "S!");
  if (bare.includes("|")) return false;
  for (const m of bare.matchAll(/([A-Za-z_][A-Za-z0-9_.]*)\s*\(/g)) if (!ALLOWED_FUNCS.has(m[1].toUpperCase())) return false;
  return true;
}

function serialFromDate(iso: string): number | null {
  const m = /^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2})(?::(\d{2})(?:\.\d+)?)?)?/.exec(iso);
  if (!m) return null;
  const utc = Date.UTC(+m[1], +m[2] - 1, +m[3], +(m[4] ?? 0), +(m[5] ?? 0), +(m[6] ?? 0));
  if (!Number.isFinite(utc)) return null;
  const serial = (utc - Date.UTC(1899, 11, 30)) / 86400000;
  // Excel (hệ 1900) không biểu diễn ngày trước 1900-01-01; trước 1900-03-01 lệch 1 ngày do lỗi năm nhuận 1900 của Excel.
  if (serial < 1) return null;
  return serial < 61 ? serial - 1 : serial;
}
function fractionFromDuration(d: string): number | null {
  const m = /^(-?)P(?:(\d+)D)?T?(?:(\d+)H)?(?:(\d+)M)?(?:([\d.]+)S)?$/.exec(d);
  if (!m) return null;
  const v = ((+(m[2] ?? 0)) * 86400 + (+(m[3] ?? 0)) * 3600 + (+(m[4] ?? 0)) * 60 + parseFloat(m[5] ?? "0")) / 86400;
  if (!Number.isFinite(v)) return null;
  return m[1] ? -v : v;
}

function readDataStyles(roots: XNode[][]): Map<string, string> {
  const nodes = new Map<string, XNode>();
  const visit = (list: XNode[], d = 0) => {
    if (d > 4) return;
    for (const n of list) {
      const t = tagOf(n);
      const name = attrs(n)["style:name"];
      if (name && t.startsWith("number:") && t.endsWith("-style")) nodes.set(name, n);
      else visit(kids(n), d + 1);
    }
  };
  for (const r of roots) visit(r);
  const resolve = (name: string, depth = 0): string | undefined => {
    const n = nodes.get(name);
    if (!n || depth > 4) return undefined;
    const t = tagOf(n);
    if (t === "number:date-style") return kids(n).some((k) => tagOf(k) === "number:hours") ? "dd/mm/yyyy hh:mm" : "dd/mm/yyyy";
    if (t === "number:time-style") return "hh:mm:ss";
    const num = find(kids(n), "number:number");
    if (num && (t === "number:number-style" || t === "number:currency-style" || t === "number:percentage-style")) {
      const a = attrs(num);
      const dec = Math.min(parseInt(a["number:decimal-places"] ?? "0", 10) || 0, 10);
      const grp = a["number:grouping"] === "true";
      let f = (grp ? "#,##0" : "0") + (dec ? "." + "0".repeat(dec) : "");
      if (t === "number:percentage-style") f += "%";
      return f;
    }
    // Kiểu chính chỉ chứa phần âm + style:map → lấy kiểu của phần dương.
    for (const k of kids(n)) if (tagOf(k) === "style:map" && attrs(k)["style:apply-style-name"]) {
      const r = resolve(attrs(k)["style:apply-style-name"], depth + 1);
      if (r) return r;
    }
    return undefined;
  };
  const out = new Map<string, string>();
  for (const name of nodes.keys()) {
    const f = resolve(name);
    if (f && f !== "0") out.set(name, f);
  }
  return out;
}

export interface OdsResult {
  workbook: Workbook;
  fonts: string[];
  notes: string[];
}

export async function readOds(pkg: OdfPackage): Promise<OdsResult> {
  const content = await readXmlPart(pkg.zip, "content.xml");
  const stylesXml = await readXmlPart(pkg.zip, "styles.xml");
  const fontFaces = readFontFaces([content, stylesXml]);
  const styles = readStyles([stylesXml, content], fontFaces);
  const dataStyles = readDataStyles([stylesXml, content]);
  const body = findDeep(content, "office:spreadsheet");
  if (!body) throw new OdfError("noBody");
  const sheets: Sheet[] = [];
  let cellCount = 0;
  let formulaFallback = 0;
  let formulaBlocked = 0;
  let objects = 0;
  /** Ô có nội dung sinh ra do thuộc tính lặp (một ô khai báo lặp hàng triệu lần) — ngân sách riêng. */
  const REPEAT_BUDGET = 200_000;
  let repeatedCells = 0;
  let repeatCut = false;
  const numFmtOf = (styleName: string | undefined): string | undefined => {
    let cur = styleName;
    const seen = new Set<string>();
    while (cur && !seen.has(cur) && seen.size < 16) {
      seen.add(cur);
      const s = styles.get(cur);
      if (!s) return undefined;
      if (s.dataStyle) return dataStyles.get(s.dataStyle);
      cur = s.parent;
    }
    return undefined;
  };
  for (const tbl of kids(body)) {
    if (tagOf(tbl) !== "table:table") continue;
    if (sheets.length >= LIMITS.maxSheets) break;
    const ta = attrs(tbl);
    const sheet: Sheet = { name: ta["table:name"] ?? `Sheet${sheets.length + 1}`, cells: new Map(), merges: [], colWidths: new Map() };
    if (styles.get(ta["table:style-name"] ?? "")?.displayHidden) sheet.hidden = true;
    let col = 0;
    let row = 0;
    const colDefaultStyle: (string | undefined)[] = [];
    const visitCols = (nodes: XNode[]) => {
      for (const c of nodes) {
        const t = tagOf(c);
        if (t === "table:table-column") {
          const a = attrs(c);
          const rep = Math.min(parseInt(a["table:number-columns-repeated"] ?? "1", 10) || 1, LIMITS.maxCols - col);
          const w = styles.get(a["table:style-name"] ?? "")?.columnWidthIn;
          for (let k = 0; k < rep && col < 1024; k++, col++) {
            if (w) sheet.colWidths.set(col, Math.round(((w * 96) / 7) * 100) / 100);
            colDefaultStyle[col] = a["table:default-cell-style-name"];
          }
          if (rep > 0 && col >= 1024) col += 0;
        } else if (t === "table:table-column-group" || t === "table:table-header-columns" || t === "table:table-columns") visitCols(kids(c));
      }
    };
    visitCols(kids(tbl));
    const visitRows = (nodes: XNode[]) => {
      for (const r of nodes) {
        const t = tagOf(r);
        if (t === "table:table-row-group" || t === "table:table-header-rows" || t === "table:table-rows") {
          visitRows(kids(r));
          continue;
        }
        if (t === "draw:frame" || t === "table:shapes") objects++;
        if (t !== "table:table-row") continue;
        const ra = attrs(r);
        const rowRep = Math.max(1, parseInt(ra["table:number-rows-repeated"] ?? "1", 10) || 1);
        const cellsOfRow: { c: number; cell: SheetCell; span?: [number, number] }[] = [];
        let c = 0;
        for (const cellNode of kids(r)) {
          const ct = tagOf(cellNode);
          if (ct !== "table:table-cell" && ct !== "table:covered-table-cell") continue;
          const a = attrs(cellNode);
          const rep = Math.max(1, parseInt(a["table:number-columns-repeated"] ?? "1", 10) || 1);
          const vt = a["office:value-type"];
          const formula = a["table:formula"];
          const textNodes = kids(cellNode).filter((k) => tagOf(k) === "text:p");
          if (kids(cellNode).some((k) => tagOf(k) === "draw:frame")) objects++;
          const hasContent = !!vt || !!formula || textNodes.length > 0;
          if (!hasContent || ct === "table:covered-table-cell") {
            c += rep;
            continue;
          }
          const styleName = a["table:style-name"] ?? colDefaultStyle[c];
          const txt = resolveText(styles, styleName);
          let v: SheetCell["v"] = null;
          let numFmt = numFmtOf(styleName);
          if (vt === "float" || vt === "currency" || vt === "percentage") {
            v = parseFloat(a["office:value"] ?? "0");
            if (vt === "percentage" && !numFmt) numFmt = "0%";
          } else if (vt === "date") {
            v = serialFromDate(a["office:date-value"] ?? "");
            if (v === null) v = textNodes.map((p) => plainText(kids(p))).join("\n") || (a["office:date-value"] ?? ""); // ngày ngoài phạm vi Excel: giữ dạng chữ
            else numFmt ??= /T/.test(a["office:date-value"] ?? "") ? "dd/mm/yyyy hh:mm" : "dd/mm/yyyy";
          } else if (vt === "time") {
            v = fractionFromDuration(a["office:time-value"] ?? "");
            numFmt ??= "hh:mm:ss";
          } else if (vt === "boolean") v = a["office:boolean-value"] === "true";
          else v = textNodes.map((p) => plainText(kids(p))).join("\n");
          if (typeof v === "number" && !Number.isFinite(v)) v = null;
          const cell: SheetCell = { v };
          if (numFmt) cell.numFmt = numFmt;
          if (txt.bold) cell.bold = true;
          if (txt.italic) cell.italic = true;
          if (formula) {
            const ff = convertOfFormula(formula);
            if (ff === null) formulaFallback++;
            else if (!formulaAllowed(ff)) formulaBlocked++;
            else cell.f = ff;
          }
          const span: [number, number] | undefined =
            a["table:number-columns-spanned"] || a["table:number-rows-spanned"] ? [posInt(a["table:number-rows-spanned"], LIMITS.maxRows), posInt(a["table:number-columns-spanned"], LIMITS.maxCols)] : undefined;
          const n = Math.min(rep, LIMITS.maxCols - c);
          for (let k = 0; k < n; k++) {
            if (k > 0 && ++repeatedCells > REPEAT_BUDGET) {
              repeatCut = true;
              break;
            }
            cellsOfRow.push({ c: c + k, cell: { ...cell }, span: k === 0 ? span : undefined });
          }
          c += rep;
        }
        if (!cellsOfRow.length) {
          row += rowRep;
          continue;
        }
        const n = Math.min(rowRep, LIMITS.maxRows - row);
        for (let k = 0; k < n; k++) {
          if (k > 0 && (repeatedCells += cellsOfRow.length) > REPEAT_BUDGET) {
            repeatCut = true;
            break;
          }
          for (const x of cellsOfRow) {
            if (++cellCount > LIMITS.maxCells) throw new OdfError("tooManyCells");
            sheet.cells.set(cellKey(row + k, x.c), { ...x.cell });
            if (k === 0 && x.span && (x.span[0] > 1 || x.span[1] > 1)) sheet.merges.push({ r1: row, c1: x.c, r2: row + x.span[0] - 1, c2: x.c + x.span[1] - 1 });
          }
        }
        row += rowRep;
      }
    };
    visitRows(kids(tbl));
    sheets.push(sheet);
  }
  const notes: string[] = [];
  if (formulaFallback) notes.push(`${formulaFallback} công thức tham chiếu tệp ngoài hoặc cú pháp chưa dịch được — chỉ giữ giá trị đã tính.`);
  if (repeatCut) notes.push("Ô có nội dung được khai báo lặp lại quá nhiều lần — chỉ giữ một phần (giới hạn 200.000 ô lặp).");
  if (formulaBlocked) notes.push(`${formulaBlocked} công thức dùng hàm không được phép (liên kết DDE, web, tệp ngoài hoặc hàm lạ) đã bị bỏ — chỉ giữ giá trị đã tính.`);
  if (objects) notes.push(`${objects} biểu đồ/hình/ảnh trong bảng tính không được chuyển.`);
  notes.push("Định dạng có điều kiện, xác thực dữ liệu, màu nền và đường viền ô không được chuyển.");
  return { workbook: { sheets }, fonts: [...new Set(fontFaces.values())], notes };
}

// ---------- ODP ----------

export interface OdpResult {
  deck: Deck;
  fonts: string[];
  notes: string[];
}

export async function readOdp(pkg: OdfPackage): Promise<OdpResult> {
  const content = await readXmlPart(pkg.zip, "content.xml");
  const stylesXml = await readXmlPart(pkg.zip, "styles.xml");
  const fontFaces = readFontFaces([content, stylesXml]);
  const styles = readStyles([stylesXml, content], fontFaces);
  const body = findDeep(content, "office:presentation");
  if (!body) throw new OdfError("noBody");
  // Cỡ trang từ page-layout của master đầu tiên.
  let widthIn = 10;
  let heightIn = 7.5;
  const master = findDeep(stylesXml, "style:master-page");
  const layoutName = master ? attrs(master)["style:page-layout-name"] : undefined;
  let pl: XNode | undefined;
  const findLayout = (nodes: XNode[], d = 0) => {
    if (d > 4 || pl) return;
    for (const n of nodes) {
      if (tagOf(n) === "style:page-layout" && (!layoutName || attrs(n)["style:name"] === layoutName)) {
        pl = find(kids(n), "style:page-layout-properties");
        return;
      }
      findLayout(kids(n), d + 1);
    }
  };
  findLayout(stylesXml);
  if (pl) {
    widthIn = toInch(attrs(pl)["fo:page-width"]) || widthIn;
    heightIn = toInch(attrs(pl)["fo:page-height"]) || heightIn;
  }
  let objects = 0;
  let skippedImages = 0;
  const slides: Deck["slides"] = [];

  const parasOf = (nodes: XNode[], level = 0, bullet = false, depth = 0): NonNullable<SlideBox["paragraphs"]> => {
    const out: NonNullable<SlideBox["paragraphs"]> = [];
    if (depth > 20) return out;
    for (const n of nodes) {
      const t = tagOf(n);
      if (t === "text:p" || t === "text:h") {
        const st = resolveText(styles, attrs(n)["text:style-name"]);
        let bold = st.bold;
        let sizePt = st.sizePt;
        for (const k of kids(n))
          if (tagOf(k) === "text:span") {
            const ks = resolveText(styles, attrs(k)["text:style-name"]);
            bold ||= ks.bold;
            sizePt ??= ks.sizePt;
          }
        out.push({ text: plainText(kids(n)), level, bullet, ...(bold ? { bold } : {}), ...(sizePt ? { sizePt } : {}) });
      } else if (t === "text:list") {
        for (const item of kids(n)) if (tagOf(item) === "text:list-item" || tagOf(item) === "text:list-header") out.push(...parasOf(kids(item), depth === 0 && level === 0 && !bullet ? 0 : level + 1, true, depth + 1).map((p) => ({ ...p, level: Math.min(p.level, 8) })));
      }
    }
    return out;
  };

  const boxesOf = async (nodes: XNode[], into: SlideBox[], depth = 0) => {
    if (depth > 10) return;
    for (const n of nodes) {
      const t = tagOf(n);
      const a = attrs(n);
      if (t === "draw:g") {
        await boxesOf(kids(n), into, depth + 1);
        continue;
      }
      if (t !== "draw:frame" && t !== "draw:custom-shape" && t !== "draw:rect" && t !== "draw:ellipse") {
        if (t.startsWith("draw:")) objects++;
        continue;
      }
      const box = { x: toInch(a["svg:x"]), y: toInch(a["svg:y"]), w: toInch(a["svg:width"]) || widthIn / 2, h: toInch(a["svg:height"]) || 1 };
      const cls = a["presentation:class"];
      const tb = find(kids(n), "draw:text-box");
      const img = find(kids(n), "draw:image");
      if (t === "draw:frame" && img && !tb) {
        const loaded = await loadImage(pkg, attrs(img)["xlink:href"] ?? "");
        if (loaded && loaded.ext !== "bmp") into.push({ ...box, kind: "image", image: { data: loaded.data, ext: loaded.ext } });
        else skippedImages++;
        continue;
      }
      const textNodes = tb ? kids(tb) : t !== "draw:frame" ? kids(n) : [];
      if (t === "draw:frame" && !tb) {
        objects++; // biểu đồ, bảng, OLE
        continue;
      }
      const paragraphs = parasOf(textNodes).filter((p, i, arr) => p.text.trim() || (i > 0 && i < arr.length - 1));
      if (!paragraphs.length) {
        if (t !== "draw:frame") objects++;
        continue;
      }
      into.push({ ...box, kind: cls === "title" || cls === "subtitle" ? (cls === "title" ? "title" : "text") : cls === "outline" ? "body" : "text", paragraphs });
    }
  };

  for (const page of kids(body)) {
    if (tagOf(page) !== "draw:page") continue;
    if (slides.length >= LIMITS.maxSlides) break;
    const boxes: SlideBox[] = [];
    await boxesOf(kids(page), boxes);
    const notesNode = find(kids(page), "presentation:notes");
    let notesText = "";
    if (notesNode) {
      for (const fr of kids(notesNode)) if (attrs(fr)["presentation:class"] === "notes") notesText += plainText(kids(find(kids(fr), "draw:text-box") ?? {}));
    }
    slides.push({ boxes, ...(notesText.trim() ? { notes: notesText.trim() } : {}) });
  }
  const notes: string[] = [];
  if (objects) notes.push(`${objects} hình vẽ, biểu đồ hoặc bảng trên slide không được chuyển (chỉ giữ hộp chữ và ảnh).`);
  if (skippedImages) notes.push(`${skippedImages} ảnh không chuyển được.`);
  notes.push("Bố cục mẫu (master), nền, hiệu ứng và chuyển trang không được chuyển.");
  return { deck: { widthIn, heightIn, slides }, fonts: [...new Set(fontFaces.values())], notes };
}
