import fontkit from "@pdf-lib/fontkit";
import pako from "pako";
import { EncryptedPDFError, PDFArray, PDFDict, PDFDocument, PDFHexString, PDFName, PDFNumber, PDFRawStream, PDFStream, StandardFonts, type PDFRef, decodePDFRawStream, type PDFFont, type PDFPage } from "pdf-lib";
import { TakiError } from "@taki/core";
import { IDENTITY, apply, invert, matOf, mul, nums, parseContent, rebuildContent, serializeOp, type ContentOp, type Mat, type Operand } from "./content";
import { embedImageSafely } from "./images";
import type { PdfOpResult, PdfWarning } from "./index";

/**
 * Sửa nội dung thật của PDF (PDF-04): chữ và ảnh trong luồng nội dung trang được sửa/xóa/thay TRỰC TIẾP —
 * không dùng lớp phủ để giả là đã sửa. Mọi toán tử không bị sửa được chép nguyên văn.
 *
 * Chữ: sửa tại chỗ khi phông gốc mã hóa được chữ mới (phông chuẩn/đơn giản có bảng mã, phông nhúng có ToUnicode
 * chứa đủ glyph); nếu không, thay bằng phông nhúng có đủ tiếng Việt ở đúng vị trí, cỡ chữ và ma trận chữ,
 * đồng thời xóa toán tử gốc.
 * Ảnh: xóa, thay ảnh (giữ ma trận đặt ảnh, giữ tỉ lệ trong khung cũ), di chuyển/đổi kích thước.
 * Chữ/ảnh trong nhóm đối tượng (Form XObject) đặt trực tiếp trên trang: sửa trên BẢN SAO riêng của nhóm cho trang
 * này (nhóm dùng chung với trang khác không đổi; vị trí qua /Matrix của nhóm × CTM lúc Do).
 * Phông Type3: không sửa tại chỗ; chỉ thay bằng phông thay thế khi người dùng đồng ý (`forceSubstitute`).
 * Thêm chữ/ảnh MỚI: khối `q /TkAdd <<…>> BDC … EMC Q` nối sau luồng gốc (bọc q…Q luồng gốc khi cần cô lập trạng thái),
 * phông nhúng subset + ToUnicode, tài nguyên riêng của trang; mô tả khối được lưu trong BDC để sửa/xóa lại sau khi mở lại.
 * Giới hạn: nhóm lồng trong nhóm, cùng một nhóm đặt nhiều lần trên một trang (sửa → đổi mọi vị trí trên trang đó).
 *
 * An toàn: luồng nội dung giải nén có trần (64 MB/trang), luồng không giải mã được → từ chối (không bỏ qua im lặng);
 * ToUnicode/W có ngân sách số vòng lặp; mục Font/XObject sai kiểu được bỏ qua; tài nguyên dùng chung/kế thừa được
 * sao chép vào trang trước khi thêm phông/ảnh (không làm đổi trang khác).
 */

export interface Box {
  x0: number;
  y0: number;
  x1: number;
  y1: number;
}

export interface PdfTextRun {
  /** Chỉ số toán tử trong luồng nội dung trang (ổn định khi luồng không đổi — xem `contentHash`). */
  id: number;
  text: string;
  /** Giải mã được đầy đủ chữ (có ToUnicode/bảng mã). */
  decoded: boolean;
  fontName: string;
  baseFont: string;
  fontSize: number;
  /** Cỡ chữ hiển thị (point, đã nhân ma trận). */
  visualSize: number;
  /** Khung bao trong không gian người dùng mặc định của trang (đơn vị PDF, gốc dưới-trái). */
  box: Box;
  /** Sửa/xóa được tại chỗ (phông Type3: không). */
  editable: boolean;
  /** Phông Type3: chỉ sửa được khi người dùng đồng ý thay bằng phông thay thế. */
  substitutable?: boolean;
  /** Nằm trong nhóm đối tượng (Form XObject) — sửa sẽ tạo bản sao riêng của nhóm cho trang này. */
  inForm?: boolean;
}

export interface PdfImageObject {
  id: number;
  inline: boolean;
  inForm?: boolean;
  name?: string;
  width?: number;
  height?: number;
  box: Box;
}

export type AddFont = "sans" | "mono";
export type Align = "left" | "center" | "right";
/** Chữ dài tối đa của một khung chữ thêm mới. */
export const MAX_ADD_TEXT = 5000;

/** Nội dung do người dùng THÊM vào trang (chữ/ảnh thật trong luồng nội dung, sửa/xóa lại được sau khi lưu). */
export interface PdfAddedObject {
  id: number;
  kind: "text" | "image";
  box: Box;
  text?: string;
  font?: AddFont;
  size?: number;
  color?: [number, number, number];
  align?: Align;
}

export interface PageObjects {
  runs: PdfTextRun[];
  images: PdfImageObject[];
  /** Khung chữ/ảnh đã thêm bằng TAKI. */
  added: PdfAddedObject[];
  /** Băm luồng nội dung: chỉnh sửa gửi kèm để từ chối khi trang đã đổi (id cũ không còn đúng). */
  contentHash: string;
  /** Số nhóm đối tượng (Form XObject) lồng sâu/không đọc được — nội dung bên trong chưa sửa được. */
  formXObjects: number;
}

export interface AddTextSpec {
  box: Box;
  text: string;
  font?: AddFont;
  size?: number;
  color?: [number, number, number];
  align?: Align;
}

export type PdfEdit =
  /** `forceSubstitute`: chữ phông Type3 — người dùng đã đồng ý thay bằng phông thay thế. */
  | { kind: "text"; id: number; text: string; forceSubstitute?: boolean }
  | { kind: "deleteText"; id: number }
  | { kind: "deleteImage"; id: number }
  | { kind: "replaceImage"; id: number; bytes: Uint8Array }
  | { kind: "moveImage"; id: number; box: Box }
  | ({ kind: "addText" } & AddTextSpec)
  | { kind: "addImage"; box: Box; bytes: Uint8Array }
  | ({ kind: "editAdded"; id: number } & Partial<AddTextSpec>)
  | { kind: "deleteAdded"; id: number };

export interface EditResult extends PdfOpResult {
  /** Số lần sửa chữ phải dùng phông thay thế (phông gốc không mã hóa được chữ mới). */
  substituted: number;
  inPlace: number;
}

// ---------- Phông ----------

interface FontInfo {
  baseFont: string;
  type0: boolean;
  /** Độ dài mã (byte) cho phông đơn giản = 1; Type0 Identity = 2; theo codespace nếu có. */
  codeBytes: number;
  identity: boolean;
  embedded: boolean;
  toUnicode: Map<number, string> | null;
  /** Bảng mã cơ sở cho phông đơn giản (mã → Unicode). */
  encoding: Map<number, string> | null;
  widths: Map<number, number>;
  defaultWidth: number;
  /** Chiều rộng cho phông chuẩn không có /Widths (đo bằng pdf-lib). */
  stdFont?: PDFFont;
  type3: boolean;
  /** Bảng mã đáng tin để GHI chữ mới (không phải bảng mã dựng sẵn trong phông/phông ký hiệu). */
  encodable: boolean;
  /** Type3: hệ số FontMatrix (đơn vị glyph → đơn vị chữ); phông khác 0,001. */
  unitScale: number;
  /** Mã đã thấy được vẽ trên trang bằng phông này — phông nhúng (thường là subset) chắc chắn có glyph của các mã này. */
  seen: Set<number>;
}

const latin1 = (b: Uint8Array) => {
  let s = "";
  for (let i = 0; i < b.length; i++) s += String.fromCharCode(b[i]);
  return s;
};

/** Đọc khóa từ điển, trả `undefined` khi thiếu HOẶC sai kiểu (tệp hỏng không làm ném lỗi). */
function look<T>(dict: PDFDict | undefined, key: string, type: { prototype: T }): T | undefined {
  try {
    const v = dict?.lookup(PDFName.of(key));
    return v instanceof (type as unknown as abstract new () => unknown) ? (v as T) : undefined;
  } catch {
    return undefined;
  }
}

const TOO_BIG = new Error("too big");

/** FlateDecode có trần đầu ra (ném TOO_BIG khi vượt). */
function inflateZlibCapped(src: Uint8Array, cap: number): Uint8Array | null {
  const parts: Uint8Array[] = [];
  let n = 0;
  const inf = new pako.Inflate({ chunkSize: 256 * 1024 });
  inf.onData = (c: Uint8Array) => {
    n += c.length;
    if (n > cap) throw TOO_BIG;
    parts.push(c.slice());
  };
  inf.onEnd = () => undefined;
  try {
    inf.push(src, true);
  } catch (e) {
    if (e === TOO_BIG) throw e;
    return null;
  }
  if (inf.err && !n) return null;
  const out = new Uint8Array(n);
  let o = 0;
  for (const p of parts) {
    out.set(p, o);
    o += p.length;
  }
  return out;
}

/**
 * Giải mã một luồng với trần kích thước: Flate đơn (không predictor) giải nén theo khúc và dừng khi vượt trần;
 * bộ lọc khác dùng pdf-lib rồi kiểm kích thước. `null` = không giải mã được; ném TOO_BIG khi vượt trần.
 */
function streamBytes(obj: unknown, cap = 64 * 1024 * 1024): Uint8Array | null {
  let out: Uint8Array | null = null;
  try {
    if (obj instanceof PDFRawStream) {
      const f = obj.dict.lookup(PDFName.of("Filter"));
      const filters = f instanceof PDFName ? [f.asString()] : f instanceof PDFArray ? f.asArray().map((x) => (x instanceof PDFName ? x.asString() : "?")) : [];
      const parms = obj.dict.lookup(PDFName.of("DecodeParms"));
      if (filters.length === 1 && filters[0] === "/FlateDecode" && !parms) return inflateZlibCapped(obj.contents, cap);
      if (!filters.length) out = obj.contents;
      else out = decodePDFRawStream(obj).decode();
    } else if (obj instanceof PDFStream) out = (obj as unknown as { getUnencodedContents(): Uint8Array }).getUnencodedContents();
  } catch (e) {
    if (e === TOO_BIG) throw e;
    return null;
  }
  if (out && out.length > cap) throw TOO_BIG;
  return out;
}

function decodeUtf16be(hex: string): string {
  const bytes: number[] = [];
  for (let i = 0; i + 1 < hex.length; i += 2) bytes.push(parseInt(hex.slice(i, i + 2), 16));
  let s = "";
  for (let i = 0; i + 1 < bytes.length; i += 2) s += String.fromCharCode((bytes[i] << 8) | bytes[i + 1]);
  if (bytes.length === 1) s = String.fromCharCode(bytes[0]);
  return s;
}

/** Bảng ToUnicode (bfchar/bfrange). Giới hạn kích thước để luồng độc hại không làm treo. */
export function parseToUnicode(text: string): { map: Map<number, string>; codeBytes: number } {
  const map = new Map<number, string>();
  let codeBytes = 0;
  const cs = /begincodespacerange([\s\S]*?)endcodespacerange/g.exec(text);
  if (cs) {
    const m = /<([0-9a-fA-F]+)>/.exec(cs[1]);
    if (m) codeBytes = Math.ceil(m[1].length / 2);
  }
  const LIMIT = 70_000;
  // Ngân sách tổng số vòng lặp (khoảng trùng nhau không làm map lớn lên nhưng vẫn tốn thời gian).
  let budget = 200_000;
  for (const block of text.matchAll(/beginbfchar([\s\S]*?)endbfchar/g)) {
    if (budget <= 0) break;
    for (const m of block[1].matchAll(/<([0-9a-fA-F]+)>\s*<([0-9a-fA-F]*)>/g)) {
      if (map.size >= LIMIT || --budget <= 0) break;
      if (!codeBytes) codeBytes = Math.ceil(m[1].length / 2);
      map.set(parseInt(m[1], 16), decodeUtf16be(m[2]));
    }
  }
  for (const block of text.matchAll(/beginbfrange([\s\S]*?)endbfrange/g)) {
    if (budget <= 0) break;
    for (const m of block[1].matchAll(/<([0-9a-fA-F]+)>\s*<([0-9a-fA-F]+)>\s*(<[0-9a-fA-F]*>|\[[^\]]*\])/g)) {
      if (budget <= 0) break;
      if (!codeBytes) codeBytes = Math.ceil(m[1].length / 2);
      const lo = parseInt(m[1], 16);
      const hi = Math.min(parseInt(m[2], 16), lo + 65535);
      if (m[3].startsWith("[")) {
        const items = [...m[3].matchAll(/<([0-9a-fA-F]*)>/g)].map((x) => x[1]);
        for (let c = lo; c <= hi && c - lo < items.length && map.size < LIMIT && budget-- > 0; c++) map.set(c, decodeUtf16be(items[c - lo]));
      } else {
        const base = m[3].slice(1, -1);
        const start = decodeUtf16be(base);
        if (!start) continue;
        const last = start.charCodeAt(start.length - 1);
        for (let c = lo; c <= hi && map.size < LIMIT && budget-- > 0; c++) map.set(c, start.slice(0, -1) + String.fromCharCode(last + (c - lo)));
      }
    }
  }
  return { map, codeBytes: codeBytes || 1 };
}

let winAnsi: Map<number, string> | null = null;
function winAnsiTable(): Map<number, string> {
  if (winAnsi) return winAnsi;
  winAnsi = new Map();
  const dec = new TextDecoder("windows-1252");
  for (let c = 0x20; c <= 0xff; c++) {
    const ch = dec.decode(Uint8Array.of(c));
    if (ch && ch !== "�" && !(c >= 0x7f && c <= 0x9f && ch.charCodeAt(0) === c)) winAnsi.set(c, ch);
  }
  winAnsi.set(0x2d, "-");
  return winAnsi;
}

/** StandardEncoding của Adobe (phông Type1 chuẩn không khai báo /Encoding). */
let stdEnc: Map<number, string> | null = null;
function standardTable(): Map<number, string> {
  if (stdEnc) return stdEnc;
  stdEnc = new Map();
  for (let c = 0x20; c <= 0x7e; c++) stdEnc.set(c, String.fromCharCode(c));
  stdEnc.set(0x27, "’");
  stdEnc.set(0x60, "‘");
  const hi: Record<number, string> = {
    0o241: "¡", 0o242: "¢", 0o243: "£", 0o244: "⁄", 0o245: "¥", 0o246: "ƒ", 0o247: "§", 0o250: "¤", 0o251: "'", 0o252: "“", 0o253: "«", 0o254: "‹", 0o255: "›", 0o256: "ﬁ", 0o257: "ﬂ",
    0o261: "–", 0o262: "†", 0o263: "‡", 0o264: "·", 0o266: "¶", 0o267: "•", 0o270: "‚", 0o271: "„", 0o272: "”", 0o273: "»", 0o274: "…", 0o275: "‰", 0o277: "¿",
    0o301: "`", 0o302: "´", 0o303: "ˆ", 0o304: "˜", 0o305: "¯", 0o306: "˘", 0o307: "˙", 0o310: "¨", 0o312: "˚", 0o313: "¸", 0o315: "˝", 0o316: "˛", 0o317: "ˇ", 0o320: "—",
    0o341: "Æ", 0o343: "ª", 0o350: "Ł", 0o351: "Ø", 0o352: "Œ", 0o353: "º", 0o361: "æ", 0o365: "ı", 0o370: "ł", 0o371: "ø", 0o372: "œ", 0o373: "ß",
  };
  for (const [c, u] of Object.entries(hi)) stdEnc.set(Number(c), u);
  return stdEnc;
}

function macRomanTable(): Map<number, string> {
  try {
    const dec = new TextDecoder("macintosh");
    const m = new Map<number, string>();
    for (let c = 0x20; c <= 0xff; c++) m.set(c, dec.decode(Uint8Array.of(c)));
    return m;
  } catch {
    return new Map(winAnsiTable());
  }
}

/** Tên glyph thường gặp (Adobe Glyph List — phần Latin cơ bản) → Unicode. */
const GLYPH: Record<string, string> = {
  space: " ", exclam: "!", quotedbl: '"', numbersign: "#", dollar: "$", percent: "%", ampersand: "&", quotesingle: "'", quoteright: "’", quoteleft: "‘",
  parenleft: "(", parenright: ")", asterisk: "*", plus: "+", comma: ",", hyphen: "-", minus: "−", period: ".", slash: "/", colon: ":", semicolon: ";",
  less: "<", equal: "=", greater: ">", question: "?", at: "@", bracketleft: "[", backslash: "\\", bracketright: "]", asciicircum: "^", underscore: "_", grave: "`",
  braceleft: "{", bar: "|", braceright: "}", asciitilde: "~", zero: "0", one: "1", two: "2", three: "3", four: "4", five: "5", six: "6", seven: "7", eight: "8", nine: "9",
  endash: "–", emdash: "—", quotedblleft: "“", quotedblright: "”", bullet: "•", ellipsis: "…", degree: "°", copyright: "©", registered: "®",
  dotlessi: "ı", fi: "ﬁ", fl: "ﬂ", nbspace: " ", periodcentered: "·", Euro: "€", trademark: "™",
};

function glyphToUnicode(name: string): string | undefined {
  if (GLYPH[name]) return GLYPH[name];
  if (/^[A-Za-z]$/.test(name)) return name;
  let m = /^uni([0-9A-Fa-f]{4,})$/.exec(name);
  if (m) {
    const hex = m[1].slice(0, Math.floor(m[1].length / 4) * 4);
    let s = "";
    for (let i = 0; i < hex.length; i += 4) s += String.fromCharCode(parseInt(hex.slice(i, i + 4), 16));
    return s;
  }
  m = /^u([0-9A-Fa-f]{4,6})$/.exec(name);
  if (m) return String.fromCodePoint(parseInt(m[1], 16));
  // Tên Latin-1 có dấu chuẩn (eacute, Agrave…): ghép chữ + dấu rồi NFC.
  const acc: Record<string, string> = { acute: "́", grave: "̀", circumflex: "̂", tilde: "̃", dieresis: "̈", ring: "̊", cedilla: "̧", caron: "̌", breve: "̆", hookabove: "̉", dotbelow: "̣" };
  m = /^([A-Za-z])(acute|grave|circumflex|tilde|dieresis|ring|cedilla|caron|breve|hookabove|dotbelow)$/.exec(name);
  if (m) return (m[1] + acc[m[2]]).normalize("NFC");
  return undefined;
}

const STD14: Record<string, StandardFonts> = {
  Helvetica: StandardFonts.Helvetica, "Helvetica-Bold": StandardFonts.HelveticaBold, "Helvetica-Oblique": StandardFonts.HelveticaOblique, "Helvetica-BoldOblique": StandardFonts.HelveticaBoldOblique,
  Arial: StandardFonts.Helvetica, "Arial,Bold": StandardFonts.HelveticaBold, ArialMT: StandardFonts.Helvetica,
  "Times-Roman": StandardFonts.TimesRoman, "Times-Bold": StandardFonts.TimesRomanBold, "Times-Italic": StandardFonts.TimesRomanItalic, "Times-BoldItalic": StandardFonts.TimesRomanBoldItalic,
  TimesNewRoman: StandardFonts.TimesRoman, TimesNewRomanPSMT: StandardFonts.TimesRoman,
  Courier: StandardFonts.Courier, "Courier-Bold": StandardFonts.CourierBold, "Courier-Oblique": StandardFonts.CourierOblique, "Courier-BoldOblique": StandardFonts.CourierBoldOblique,
  Symbol: StandardFonts.Symbol, ZapfDingbats: StandardFonts.ZapfDingbats,
};

class FontCache {
  private cache = new Map<unknown, FontInfo>();
  private std = new Map<string, PDFFont>();
  private stdDoc: PDFDocument | null = null;
  async get(doc: PDFDocument, dict: PDFDict | undefined): Promise<FontInfo | null> {
    if (!dict) return null;
    const hit = this.cache.get(dict);
    if (hit) return hit;
    let info: FontInfo | null = null;
    try {
      info = await this.build(doc, dict);
    } catch {
      info = null;
    }
    if (info) this.cache.set(dict, info);
    return info;
  }
  private async stdFont(name: string): Promise<PDFFont | undefined> {
    const key = STD14[name] ?? STD14[name.replace(/[-,](Regular|Roman)$/, "")];
    if (!key) return undefined;
    if (!this.std.has(key)) {
      this.stdDoc ??= await PDFDocument.create();
      this.std.set(key, await this.stdDoc.embedFont(key));
    }
    return this.std.get(key);
  }
  private async build(doc: PDFDocument, dict: PDFDict): Promise<FontInfo> {
    const ctx = doc.context;
    const subtype = look(dict, "Subtype", PDFName)?.asString() ?? "";
    const baseFont = (look(dict, "BaseFont", PDFName)?.asString() ?? "").replace(/^\//, "").replace(/^[A-Z]{6}\+/, "");
    const type0 = subtype === "/Type0";
    const type3 = subtype === "/Type3";
    const tu = look(dict, "ToUnicode", PDFStream);
    let toUnicode: Map<number, string> | null = null;
    let codeBytes = type0 ? 2 : 1;
    let tuBytes: Uint8Array | null = null;
    try {
      tuBytes = streamBytes(tu, 4_000_000);
    } catch {
      tuBytes = null;
    }
    if (tuBytes) {
      const parsed = parseToUnicode(latin1(tuBytes));
      if (parsed.map.size) {
        toUnicode = parsed.map;
        if (type0) codeBytes = parsed.codeBytes;
      }
    }
    let identity = false;
    let encoding: Map<number, string> | null = null;
    const widths = new Map<number, number>();
    let defaultWidth = type0 ? 1000 : 0;
    let embedded = false;
    let encodable = true;
    let unitScale = 0.001;
    const descriptorOf = (d: PDFDict | undefined) => look(d, "FontDescriptor", PDFDict);
    const isEmbedded = (fd: PDFDict | undefined) => !!fd && ["FontFile", "FontFile2", "FontFile3"].some((k) => fd.get(PDFName.of(k)));
    if (type0) {
      const enc = look(dict, "Encoding", PDFName);
      identity = !!enc && (enc.asString() === "/Identity-H" || enc.asString() === "/Identity-V");
      // Identity-H/V: mã luôn 2 byte, bất kể codespace của ToUnicode.
      if (identity) codeBytes = 2;
      const descArr = look(dict, "DescendantFonts", PDFArray);
      let desc: PDFDict | undefined;
      try {
        const d0 = descArr ? ctx.lookup(descArr.get(0)) : undefined;
        desc = d0 instanceof PDFDict ? d0 : undefined;
      } catch {
        desc = undefined;
      }
      embedded = isEmbedded(descriptorOf(desc));
      const dw = look(desc, "DW", PDFNumber);
      if (dw) defaultWidth = dw.asNumber();
      const W = look(desc, "W", PDFArray);
      if (W) {
        const arr = W.asArray().slice(0, 200_000).map((x) => ctx.lookup(x));
        // Ngân sách tổng số lần gán (khoảng chồng nhau không làm map lớn lên nhưng vẫn tốn thời gian).
        let budget = 200_000;
        for (let i = 0; i < arr.length && widths.size < 70_000 && budget > 0; ) {
          const a = arr[i];
          const b = arr[i + 1];
          if (!(a instanceof PDFNumber)) break;
          if (b instanceof PDFArray) {
            const list = b.asArray().slice(0, budget);
            budget -= list.length + 1;
            list.forEach((x, k) => {
              const w = ctx.lookup(x);
              if (w instanceof PDFNumber) widths.set(a.asNumber() + k, w.asNumber());
            });
            i += 2;
          } else if (b instanceof PDFNumber && arr[i + 2] instanceof PDFNumber) {
            const lo = a.asNumber();
            const hi = Math.min(b.asNumber(), lo + 65535, lo + budget);
            const w = (arr[i + 2] as PDFNumber).asNumber();
            for (let c = lo; c <= hi; c++) widths.set(c, w);
            budget -= Math.max(1, hi - lo + 1);
            i += 3;
          } else break;
        }
      }
    } else {
      embedded = isEmbedded(descriptorOf(dict));
      const fd = descriptorOf(dict);
      const flags = look(fd, "Flags", PDFNumber)?.asNumber() ?? 0;
      const symbolFont = /^(Symbol|ZapfDingbats|Wingdings|Webdings)/i.test(baseFont);
      const symbolic = symbolFont || ((flags & 4) !== 0 && (flags & 32) === 0);
      const stdName = !embedded && !!(STD14[baseFont] ?? STD14[baseFont.replace(/[-,](Regular|Roman)$/, "")]);
      // Bảng mã không khai báo: phông chuẩn không ký hiệu → StandardEncoding (chính xác); phông nhúng → bảng mã dựng
      // sẵn trong phông (đọc gần đúng bằng StandardEncoding, KHÔNG dùng để ghi); phông ký hiệu → không giải mã.
      const builtin = () => (stdName && !symbolic ? new Map(standardTable()) : !symbolic ? new Map(standardTable()) : null);
      const base = (n: string | undefined) => (n === "/MacRomanEncoding" ? macRomanTable() : n === "/WinAnsiEncoding" ? new Map(winAnsiTable()) : n === "/StandardEncoding" ? new Map(standardTable()) : builtin());
      const enc = (() => {
        try {
          return dict.lookup(PDFName.of("Encoding"));
        } catch {
          return undefined;
        }
      })();
      if (symbolFont) encodable = false;
      if (enc instanceof PDFName) encoding = base(enc.asString());
      else if (enc instanceof PDFDict) {
        const be = look(enc, "BaseEncoding", PDFName)?.asString();
        if (!be && (embedded || symbolic)) encodable = false; // nền là bảng mã dựng sẵn của phông
        encoding = base(be) ?? new Map();
        const diff = look(enc, "Differences", PDFArray);
        if (diff) {
          let code = 0;
          for (const x of diff.asArray().slice(0, 4096)) {
            const v = ctx.lookup(x);
            if (v instanceof PDFNumber) code = v.asNumber();
            else if (v instanceof PDFName) {
              const u = glyphToUnicode(v.asString().slice(1));
              if (u) encoding.set(code, u);
              else encoding.delete(code);
              code++;
            }
          }
        }
      } else if (!type3) {
        encoding = builtin();
        if (!stdName || symbolic) encodable = false;
      }
      if (type3) {
        encodable = false;
        const fm = look(dict, "FontMatrix", PDFArray);
        const a = fm ? ctx.lookup(fm.get(0)) : undefined;
        if (a instanceof PDFNumber && Number.isFinite(a.asNumber()) && a.asNumber() !== 0) unitScale = Math.abs(a.asNumber());
      }
      const first = look(dict, "FirstChar", PDFNumber);
      const W = look(dict, "Widths", PDFArray);
      if (first && W) W.asArray().slice(0, 4096).forEach((x, k) => {
        const v = ctx.lookup(x);
        if (v instanceof PDFNumber) widths.set(first.asNumber() + k, v.asNumber());
      });
      const mw = look(descriptorOf(dict), "MissingWidth", PDFNumber);
      if (mw) defaultWidth = mw.asNumber();
    }
    const stdFont = !type0 && !embedded && !type3 && !widths.size ? await this.stdFont(baseFont) : undefined;
    return { baseFont, type0, codeBytes, identity, embedded, toUnicode, encoding, widths, defaultWidth, stdFont, type3, encodable, unitScale, seen: new Set() };
  }
}

/** Mã của chuỗi theo độ dài mã của phông. */
function codesOf(f: FontInfo, bytes: Uint8Array): number[] {
  const out: number[] = [];
  const n = f.codeBytes;
  for (let i = 0; i + n <= bytes.length; i += n) {
    let c = 0;
    for (let k = 0; k < n; k++) c = (c << 8) | bytes[i + k];
    out.push(c);
  }
  return out;
}

function unicodeOf(f: FontInfo, code: number): string | undefined {
  return f.toUnicode?.get(code) ?? f.encoding?.get(code);
}

/** Độ rộng glyph theo đơn vị chữ (đã nhân FontMatrix với Type3; 1/1000 với phông khác). */
function advanceOf(f: FontInfo, code: number, ch: string | undefined): number {
  if (f.type3) return (f.widths.get(code) ?? f.defaultWidth) * f.unitScale;
  return widthOf(f, code, ch) / 1000;
}

function widthOf(f: FontInfo, code: number, ch: string | undefined): number {
  const w = f.widths.get(code);
  if (w !== undefined) return w;
  if (f.stdFont && ch) {
    try {
      return f.stdFont.widthOfTextAtSize(ch, 1000);
    } catch {
      return 500;
    }
  }
  return f.defaultWidth || 500;
}

/** Mã hóa chữ mới bằng CHÍNH phông gốc; `null` nếu phông không có đủ glyph/mã. */
function encodeWith(f: FontInfo, text: string): Uint8Array | null {
  if (f.type3 || !f.encodable) return null;
  if (f.type0 && !f.identity) return null;
  const rev = new Map<string, number>();
  const add = (m: Map<number, string> | null) => m?.forEach((u, c) => {
    if (!rev.has(u)) rev.set(u, c);
  });
  add(f.toUnicode);
  if (!f.type0) add(f.toUnicode ? null : f.encoding);
  const out: number[] = [];
  for (const ch of text.normalize("NFC")) {
    const code = rev.get(ch);
    if (code === undefined) return null;
    // Phông nhúng (thường là subset): chỉ dùng mã đã được vẽ trên trang bằng chính phông này — glyph chắc chắn có
    // trong chương trình phông (bảng /Widths không chứng minh được điều đó).
    if (f.embedded && !f.seen.has(code)) return null;
    for (let k = f.codeBytes - 1; k >= 0; k--) out.push((code >> (8 * k)) & 0xff);
  }
  return Uint8Array.from(out);
}

// ---------- Duyệt luồng nội dung ----------

interface PageCtx {
  doc: PDFDocument;
  page: PDFPage;
  content: Uint8Array;
  ops: ContentOp[];
  fonts: FontCache;
}

interface ShowInfo {
  id: number;
  /** Chỉ số toán tử trong luồng của đích (trang = 0, Form XObject = khe + 1). */
  idx: number;
  target: number;
  op: ContentOp;
  fontName: string | null;
  fontSize: number;
  font: FontInfo | null;
  text: string;
  decoded: boolean;
  box: Box;
  visualSize: number;
}

interface ImageInfo2 {
  id: number;
  idx: number;
  target: number;
  op: ContentOp;
  ctm: Mat;
  inline: boolean;
  name?: string;
  width?: number;
  height?: number;
  box: Box;
}

export function resourcesOf(page: PDFPage): PDFDict | undefined {
  const r = page.node.Resources();
  if (r) return r;
  const inh = page.node.getInheritableAttribute(PDFName.of("Resources"));
  const v = inh ? page.doc.context.lookup(inh) : undefined;
  return v instanceof PDFDict ? v : undefined;
}

const owned = new WeakSet<object>();
/**
 * Sao chép tài nguyên của trang (và các từ điển Font/XObject/ExtGState) thành bản riêng của trang trước khi thêm mục:
 * tài nguyên kế thừa từ /Pages hoặc dùng chung (cùng tham chiếu) với trang khác không bị đổi.
 */
export function ownPageResources(page: PDFPage) {
  if (owned.has(page.node)) return;
  owned.add(page.node);
  const ctx = page.doc.context;
  const cur = resourcesOf(page);
  const copy = cur ? cur.clone(ctx) : ctx.obj({});
  for (const k of ["Font", "XObject", "ExtGState"]) {
    const sub = look(copy, k, PDFDict);
    copy.set(PDFName.of(k), sub ? sub.clone(ctx) : ctx.obj({}));
  }
  page.node.set(PDFName.of("Resources"), copy);
}

/** Trần dung lượng luồng nội dung một trang sau giải nén. */
export const MAX_PAGE_CONTENT = 64 * 1024 * 1024;

/**
 * Nội dung trang (các luồng nối nhau). Luồng không giải mã được hoặc vượt trần → ném lỗi (không bỏ qua im lặng:
 * sửa trên nội dung thiếu sẽ làm mất phần còn lại của trang).
 */
export function pageContentBytes(page: PDFPage): Uint8Array {
  const ctx = page.doc.context;
  const c = page.node.get(PDFName.of("Contents"));
  const resolved = c ? ctx.lookup(c) : undefined;
  const list = resolved instanceof PDFArray ? resolved.asArray() : c ? [c] : [];
  const parts: Uint8Array[] = [];
  let total = 0;
  for (const x of list) {
    const obj = ctx.lookup(x);
    if (obj === undefined || obj === null) continue;
    let s: Uint8Array | null;
    try {
      s = streamBytes(obj, MAX_PAGE_CONTENT - total);
    } catch {
      throw new TakiError("FORMAT_UNSUPPORTED", "pdf.contentTooLarge");
    }
    if (!s) throw new TakiError("FORMAT_UNSUPPORTED", "pdf.contentFilter");
    total += s.length + 1;
    parts.push(s, Uint8Array.of(10));
  }
  let n = 0;
  for (const p of parts) n += p.length;
  const out = new Uint8Array(n);
  let o = 0;
  for (const p of parts) {
    out.set(p, o);
    o += p.length;
  }
  return out;
}

function fnv(b: Uint8Array): string {
  let h = 0x811c9dc5;
  for (let i = 0; i < b.length; i++) h = Math.imul(h ^ b[i], 0x01000193);
  return (h >>> 0).toString(16) + ":" + b.length;
}

function boxOf(m: Mat, x0: number, y0: number, x1: number, y1: number): Box {
  const pts = [apply(m, x0, y0), apply(m, x1, y0), apply(m, x0, y1), apply(m, x1, y1)];
  const xs = pts.map((p) => p[0]);
  const ys = pts.map((p) => p[1]);
  return { x0: Math.min(...xs), y0: Math.min(...ys), x1: Math.max(...xs), y1: Math.max(...ys) };
}

/** id của đối tượng nằm trong Form XObject: (khe + 1) × FORM_ID + chỉ số toán tử trong luồng của nhóm. */
export const FORM_ID = 10_000_000;
/** Số lần đặt Form XObject (trực tiếp trên trang) tối đa được mở ra để sửa. */
const MAX_FORM_SLOTS = 64;
/** Tổng số toán tử được duyệt qua mọi lần đặt nhóm trên một trang (chặn khuếch đại: nhóm lớn đặt nhiều lần). */
const MAX_FORM_WALK_OPS = 4_000_000;

interface FormSlot {
  slot: number;
  /** Tên tài nguyên XObject trên trang. */
  name: string;
  /** Chỉ số luồng nhóm (các lần đặt cùng một luồng dùng chung bản phân tích và bản sao khi sửa). */
  key: number;
  stream: PDFStream;
  content: Uint8Array;
  ops: ContentOp[];
  res: PDFDict | undefined;
}

interface AddedBlock {
  id: number;
  start: number;
  end: number;
  data: AddedData;
}

/** Mô tả khối thêm mới — lấy TỪ TOÁN TỬ (JSON trong tệp chỉ góp căn lề và khung ngắt dòng đã kiểm). */
type AddedData =
  | { k: "text"; t: string; f: AddFont; s: number; c: [number, number, number]; a: Align; box: Box; r: string }
  | { k: "img"; n: string; iw: number; ih: number; box: Box };

const finite = (v: unknown): v is number => typeof v === "number" && Number.isFinite(v);
const okBox = (b: unknown): b is Box => {
  const x = b as Box;
  return !!x && finite(x.x0) && finite(x.y0) && finite(x.x1) && finite(x.y1) && x.x1 > x.x0 && x.y1 > x.y0 && [x.x0, x.y0, x.x1, x.y1].every((v) => Math.abs(v) < 1e6);
};

/** Ma trận xoay ngược cho trang /Rotate 90/180/270 (đặt trong khối). */
const ROT_MATS = [
  [0, 1, -1, 0],
  [-1, 0, 0, -1],
  [0, -1, 1, 0],
];
const isRotMat = (m: Mat) => ROT_MATS.some((r) => r.every((v, i) => m[i] === v));

/** JSON trong BDC (không tin cậy): chỉ đọc chữ, căn lề, khung. */
function blockJson(op: ContentOp): Record<string, unknown> | null {
  const d = op.operands[1];
  if (d?.t !== "dict") return null;
  const raw = d.entries.find(([k]) => k === "D")?.[1];
  if (raw?.t !== "str" || raw.bytes.length > 65536) return null;
  try {
    const j = JSON.parse(new TextDecoder().decode(raw.bytes)) as unknown;
    return j && typeof j === "object" && !Array.isArray(j) ? (j as Record<string, unknown>) : null;
  } catch {
    return null;
  }
}

interface BlockCand {
  id: number;
  start: number;
  end: number;
  json: Record<string, unknown>;
  kind: "text" | "img";
  font?: string;
  fontKind?: AddFont;
  size?: number;
  color?: [number, number, number];
  img?: string;
}

const numIs = (o: Operand | undefined, v: number) => o?.t === "num" && o.v === v;

/**
 * Khối thêm mới hợp lệ khi có ĐÚNG hình dạng TAKI ghi: `q /TkAdd <</D …>> BDC [cm xoay] (BT Tc0 Tw0 Tz100 Ts0 Tr0 rg Tf
 * (Tm Tj)+ ET | q cm Do Q) EMC Q`, phông là phông TAKI nhúng (Liberation Sans / JetBrains Mono), ảnh là Image XObject
 * có trong tài nguyên trang. Khối giả bọc nội dung gốc không khớp → nội dung gốc vẫn hiện và sửa như thường.
 * Duyệt một lượt (thân khối không chứa BDC nên mỗi lần dò dừng trước BDC kế tiếp) → tuyến tính.
 */
function findAddedBlocks(ops: ContentOp[], res: PDFDict | undefined): BlockCand[] {
  const out: BlockCand[] = [];
  const fonts = look(res, "Font", PDFDict);
  const xobjs = look(res, "XObject", PDFDict);
  for (let i = 1; i < ops.length; i++) {
    const op = ops[i];
    if (op.op !== "BDC" || op.operands[0]?.t !== "name" || op.operands[0].v !== "TkAdd" || ops[i - 1].op !== "q") continue;
    const json = blockJson(op);
    if (!json) continue;
    let j = i + 1;
    const at = (k: number) => ops[k] as ContentOp | undefined;
    if (at(j)?.op === "cm") {
      const m = matOf(ops[j].operands);
      if (!m || !isRotMat(m)) continue;
      j++;
    }
    let cand: BlockCand | null = null;
    if (at(j)?.op === "BT") {
      const seq: [string, number][] = [["Tc", 0], ["Tw", 0], ["Tz", 100], ["Ts", 0], ["Tr", 0]];
      let ok = true;
      for (const [o, v] of seq) {
        j++;
        const x = at(j);
        if (x?.op !== o || x.operands.length !== 1 || !numIs(x.operands[0], v)) ok = false;
        if (!ok) break;
      }
      if (!ok) continue;
      const rg = at(++j);
      const c = rg?.op === "rg" && rg.operands.length === 3 ? nums(rg.operands) : [];
      if (c.length !== 3 || !c.every((v) => v >= 0 && v <= 1)) continue;
      const tf = at(++j);
      if (tf?.op !== "Tf" || tf.operands[0]?.t !== "name" || tf.operands[1]?.t !== "num") continue;
      const fname = tf.operands[0].v;
      const size = tf.operands[1].v;
      if (!(size >= 2 && size <= 400)) continue;
      const fd = look(fonts, fname, PDFDict);
      const bf = look(fd, "BaseFont", PDFName)?.asString() ?? "";
      const fontKind: AddFont | null = /JetBrainsMono/.test(bf) ? "mono" : /LiberationSans/.test(bf) ? "sans" : null;
      if (!fontKind) continue;
      let lines = 0;
      j++;
      while (at(j)?.op === "Tm" && at(j + 1)?.op === "Tj" && lines <= 5000) {
        if (!matOf(ops[j].operands) || ops[j + 1].operands.length !== 1 || ops[j + 1].operands[0].t !== "str") break;
        j += 2;
        lines++;
      }
      if (!lines || at(j)?.op !== "ET") continue;
      cand = { id: i, start: i - 1, end: 0, json, kind: "text", font: fname, fontKind, size, color: c as [number, number, number] };
    } else if (at(j)?.op === "q") {
      const cm = at(j + 1);
      const m = cm?.op === "cm" ? matOf(cm.operands) : null;
      const d = at(j + 2);
      if (!m || !(m[0] > 0 && m[1] === 0 && m[2] === 0 && m[3] > 0) || d?.op !== "Do" || d.operands[0]?.t !== "name" || at(j + 3)?.op !== "Q") continue;
      const nm = d.operands[0].v;
      const x = look(xobjs, nm, PDFStream);
      if (look(x?.dict, "Subtype", PDFName)?.asString() !== "/Image") continue;
      j += 3;
      cand = { id: i, start: i - 1, end: 0, json, kind: "img", img: nm };
    }
    if (!cand || at(j + 1)?.op !== "EMC" || at(j + 2)?.op !== "Q") continue;
    cand.end = j + 2;
    out.push(cand);
    i = cand.end;
  }
  return out;
}

/** Mô phỏng trạng thái đồ họa + chữ để định vị từng lệnh vẽ chữ và vẽ ảnh (kể cả bên trong Form XObject cấp 1). */
async function walk(pc: PageCtx): Promise<{ shows: ShowInfo[]; images: ImageInfo2[]; formXObjects: number; forms: FormSlot[]; added: AddedBlock[] }> {
  const shows: ShowInfo[] = [];
  const images: ImageInfo2[] = [];
  const forms: FormSlot[] = [];
  let formXObjects = 0;
  // Mỗi luồng nhóm chỉ giải nén + phân tích MỘT lần; ngân sách chung cho mọi nhóm của trang.
  const formCache = new Map<PDFStream, { key: number; content: Uint8Array; ops: ContentOp[] } | null>();
  let formBytes = 0;
  let formWalkOps = 0;
  type GS = { ctm: Mat; tc: number; tw: number; th: number; tl: number; rise: number; fontName: string | null; fontSize: number };

  const walkOps = async (ops: ContentOp[], res: PDFDict | undefined, ctm0: Mat, target: number) => {
    const fontsDict = look(res, "Font", PDFDict);
    const xobjs = look(res, "XObject", PDFDict);
    const base = target * FORM_ID;
    let gs: GS = { ctm: ctm0, tc: 0, tw: 0, th: 1, tl: 0, rise: 0, fontName: null, fontSize: 0 };
    const stack: GS[] = [];
    let tm: Mat = IDENTITY;
    let tlm: Mat = IDENTITY;
    const fontInfo = async (name: string | null) => (name && fontsDict ? pc.fonts.get(pc.doc, look(fontsDict, name, PDFDict)) : null);
    const td = (tx: number, ty: number) => {
      tlm = mul([1, 0, 0, 1, tx, ty], tlm);
      tm = tlm;
    };
    const show = async (op: ContentOp, idx: number, items: Operand[]) => {
      const font = await fontInfo(gs.fontName);
      const fs = gs.fontSize;
      const start = tm;
      let adv = 0;
      let text = "";
      let decoded = !!font;
      for (const it of items) {
        if (it.t === "num") {
          adv += (-it.v / 1000) * fs * gs.th;
          continue;
        }
        if (it.t !== "str") continue;
        const codes = font ? codesOf(font, it.bytes) : Array.from(it.bytes);
        for (const c of codes) {
          const u = font ? unicodeOf(font, c) : undefined;
          if (u === undefined) decoded = false;
          text += u ?? "";
          font?.seen.add(c);
          const w0 = font ? advanceOf(font, c, u) : 0.5;
          const spaceW = font && font.codeBytes === 1 && c === 32 ? gs.tw : 0;
          adv += (w0 * fs + gs.tc + spaceW) * gs.th;
        }
      }
      tm = mul([1, 0, 0, 1, adv, 0], tm);
      const trm = mul(start, gs.ctm);
      const em = font?.type3 ? fs * font.unitScale * 1000 : fs;
      const box = boxOf(trm, Math.min(0, adv), -0.22 * em + gs.rise, Math.max(adv, 0.01), 0.9 * em + gs.rise);
      const visualSize = Math.abs(em) * Math.hypot(trm[2], trm[3]);
      shows.push({ id: base + idx, idx, target, op, fontName: gs.fontName, fontSize: fs, font, text, decoded: decoded && text.length > 0, box, visualSize });
    };
    for (let idx = 0; idx < ops.length; idx++) {
      const op = ops[idx];
      const o = op.operands;
      switch (op.op) {
        case "q":
          if (stack.length < 256) stack.push({ ...gs });
          break;
        case "Q":
          gs = stack.pop() ?? gs;
          break;
        case "cm": {
          const m = matOf(o);
          if (m) gs.ctm = mul(m, gs.ctm);
          break;
        }
        case "BT":
          tm = IDENTITY;
          tlm = IDENTITY;
          break;
        case "Tf":
          if (o[0]?.t === "name") gs.fontName = o[0].v;
          if (o[1]?.t === "num") gs.fontSize = o[1].v;
          break;
        case "Tc":
          if (o[0]?.t === "num") gs.tc = o[0].v;
          break;
        case "Tw":
          if (o[0]?.t === "num") gs.tw = o[0].v;
          break;
        case "Tz":
          if (o[0]?.t === "num") gs.th = o[0].v / 100;
          break;
        case "TL":
          if (o[0]?.t === "num") gs.tl = o[0].v;
          break;
        case "Ts":
          if (o[0]?.t === "num") gs.rise = o[0].v;
          break;
        case "Td": {
          const [tx, ty] = nums(o);
          if (Number.isFinite(tx) && Number.isFinite(ty)) td(tx, ty);
          break;
        }
        case "TD": {
          const [tx, ty] = nums(o);
          if (Number.isFinite(tx) && Number.isFinite(ty)) {
            gs.tl = -ty;
            td(tx, ty);
          }
          break;
        }
        case "Tm": {
          const m = matOf(o);
          if (m) {
            tm = m;
            tlm = m;
          }
          break;
        }
        case "T*":
          td(0, -gs.tl);
          break;
        case "Tj":
          await show(op, idx, o.slice(-1));
          break;
        case "'":
          td(0, -gs.tl);
          await show(op, idx, o.slice(-1));
          break;
        case '"': {
          const [aw, ac] = nums(o);
          if (Number.isFinite(aw)) gs.tw = aw;
          if (Number.isFinite(ac)) gs.tc = ac;
          td(0, -gs.tl);
          await show(op, idx, o.slice(-1));
          break;
        }
        case "TJ": {
          const arr = o[o.length - 1];
          await show(op, idx, arr?.t === "arr" ? arr.items : []);
          break;
        }
        case "Do": {
          const nm = o[0]?.t === "name" ? o[0].v : null;
          const x = nm ? look(xobjs, nm, PDFStream) : undefined;
          const st = x?.dict;
          const sub = look(st, "Subtype", PDFName)?.asString();
          if (sub === "/Image") {
            const w = look(st, "Width", PDFNumber);
            const h = look(st, "Height", PDFNumber);
            images.push({ id: base + idx, idx, target, op, ctm: gs.ctm, inline: false, name: nm ?? undefined, width: w?.asNumber(), height: h?.asNumber(), box: boxOf(gs.ctm, 0, 0, 1, 1) });
          } else if (sub === "/Form") {
            // Nhóm đặt trực tiếp trên trang: mở ra để sửa (nhóm lồng sâu hơn vẫn giữ nguyên).
            let parsed: { key: number; content: Uint8Array; ops: ContentOp[] } | null = null;
            if (target === 0 && x && nm && forms.length < MAX_FORM_SLOTS) {
              if (formCache.has(x)) parsed = formCache.get(x) ?? null;
              else {
                let fc: Uint8Array | null = null;
                try {
                  fc = streamBytes(x, MAX_PAGE_CONTENT - formBytes);
                } catch {
                  fc = null;
                }
                if (fc) formBytes += fc.length;
                parsed = fc ? { key: formCache.size, content: fc, ops: parseContent(fc) } : null;
                formCache.set(x, parsed);
              }
            }
            if (!parsed || !nm || !x || formWalkOps + parsed.ops.length > MAX_FORM_WALK_OPS) {
              formXObjects++;
              break;
            }
            formWalkOps += parsed.ops.length;
            const fm = look(st, "Matrix", PDFArray);
            const mv = fm?.asArray().map((n) => (n instanceof PDFNumber ? n.asNumber() : NaN));
            const fmat: Mat = mv && mv.length === 6 && mv.every(Number.isFinite) ? (mv as Mat) : IDENTITY;
            const fres = look(st, "Resources", PDFDict);
            const slot: FormSlot = { slot: forms.length, name: nm, key: parsed.key, stream: x, content: parsed.content, ops: parsed.ops, res: fres };
            forms.push(slot);
            await walkOps(parsed.ops, fres ?? res, mul(fmat, gs.ctm), slot.slot + 1);
          }
          break;
        }
        case "BI": {
          const d = o[0]?.t === "dict" ? o[0].entries : [];
          const get = (...keys: string[]) => {
            const e = d.find(([k]) => keys.includes(k));
            return e && e[1].t === "num" ? e[1].v : undefined;
          };
          images.push({ id: base + idx, idx, target, op, ctm: gs.ctm, inline: true, width: get("W", "Width"), height: get("H", "Height"), box: boxOf(gs.ctm, 0, 0, 1, 1) });
          break;
        }
      }
    }
  };
  const pageRes = resourcesOf(pc.page);
  await walkOps(pc.ops, pageRes, IDENTITY, 0);
  // Khối thêm mới: hình dạng đúng + nội dung vẽ ra khớp mô tả; khung tính từ toán tử.
  const cands = findAddedBlocks(pc.ops, pageRes);
  const mark = new Int32Array(pc.ops.length).fill(-1);
  cands.forEach((b, k) => mark.fill(k, b.start, b.end + 1));
  const inShows: ShowInfo[][] = cands.map(() => []);
  const inImages: ImageInfo2[][] = cands.map(() => []);
  for (const s of shows) if (s.target === 0 && mark[s.idx] >= 0) inShows[mark[s.idx]].push(s);
  for (const s of images) if (s.target === 0 && mark[s.idx] >= 0) inImages[mark[s.idx]].push(s);
  const added: AddedBlock[] = [];
  const accepted = new Set<number>();
  cands.forEach((b, k) => {
    const j = b.json;
    const a: Align = j.a === "center" || j.a === "right" ? j.a : "left";
    if (b.kind === "img") {
      const im = inImages[k][0];
      if (!im || inImages[k].length !== 1 || !im.width || !im.height) return;
      added.push({ id: b.id, start: b.start, end: b.end, data: { k: "img", n: b.img!, iw: im.width, ih: im.height, box: im.box } });
      accepted.add(k);
      return;
    }
    const ss = inShows[k];
    if (typeof j.t !== "string" || j.t.length > MAX_ADD_TEXT || !ss.length || !ss.every((s) => s.decoded)) return;
    const strip = (t: string) => t.replace(/\s+/g, "");
    const drawn = strip(ss.map((s) => s.text).join(""));
    const want = strip(j.t);
    // Chữ RTL (Do Thái…, có thể lẫn chữ Latin) được vẽ theo thứ tự HIỂN THỊ → so cùng một tập ký tự (vẫn đòi đúng từng ký tự).
    const sameChars = (a: string, b: string) => [...a].sort().join("") === [...b].sort().join("");
    if (drawn !== want && !(/[\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFF]/.test(want) && sameChars(drawn, want))) return;
    const u: Box = { x0: Math.min(...ss.map((s) => s.box.x0)), y0: Math.min(...ss.map((s) => s.box.y0)), x1: Math.max(...ss.map((s) => s.box.x1)), y1: Math.max(...ss.map((s) => s.box.y1)) };
    const tol = 2 + b.size! * 0.5;
    const jb = j.box;
    const fits = okBox(jb) && jb.x0 <= u.x0 + tol && jb.y0 <= u.y0 + tol && jb.x1 >= u.x1 - tol && jb.y1 >= u.y1 - tol && jb.x1 - jb.x0 <= 5000 && jb.y1 - jb.y0 <= 5000;
    added.push({ id: b.id, start: b.start, end: b.end, data: { k: "text", t: j.t, f: b.fontKind!, s: b.size!, c: b.color!, a, box: fits ? jb : u, r: b.font! } });
    accepted.add(k);
  });
  const hidden = (s: { target: number; idx: number }) => s.target === 0 && mark[s.idx] >= 0 && accepted.has(mark[s.idx]);
  return { shows: shows.filter((s) => !hidden(s)), images: images.filter((s) => !hidden(s)), formXObjects, forms, added };
}

async function loadForEdit(bytes: Uint8Array): Promise<PDFDocument> {
  try {
    return await PDFDocument.load(bytes, { updateMetadata: false });
  } catch (e) {
    if (e instanceof EncryptedPDFError || (e as Error)?.constructor?.name === "EncryptedPDFError" || /encrypt/i.test(String((e as Error)?.message))) throw new TakiError("PASSWORD_REQUIRED", "pdf.encrypted");
    throw new TakiError("INVALID_FILE", "pdf.load", { cause: e });
  }
}

function pageOf(doc: PDFDocument, index: number): PDFPage {
  const page = doc.getPages()[index];
  if (!page) throw new TakiError("INVALID_FILE", `pageIndex:${index}`);
  return page;
}

/** Liệt kê chữ và ảnh sửa được trên một trang (tọa độ không gian người dùng mặc định của trang). */
export async function listPageObjects(bytes: Uint8Array, pageIndex: number): Promise<PageObjects> {
  const doc = await loadForEdit(bytes);
  const page = pageOf(doc, pageIndex);
  const content = pageContentBytes(page);
  const ops = parseContent(content);
  const { shows, images, formXObjects, added } = await walk({ doc, page, content, ops, fonts: new FontCache() });
  return {
    runs: shows
      .filter((s) => s.text.trim().length > 0 || !s.decoded)
      .map((s) => ({
        id: s.id,
        text: s.text,
        decoded: s.decoded,
        fontName: s.fontName ?? "",
        baseFont: s.font?.baseFont ?? "",
        fontSize: s.fontSize,
        visualSize: s.visualSize,
        box: s.box,
        editable: !s.font?.type3,
        ...(s.font?.type3 ? { substitutable: true } : {}),
        ...(s.target ? { inForm: true } : {}),
      })),
    images: images.map((i) => ({ id: i.id, inline: i.inline, name: i.name, width: i.width, height: i.height, box: i.box, ...(i.target ? { inForm: true } : {}) })),
    added: added.map((b) =>
      b.data.k === "text"
        ? { id: b.id, kind: "text" as const, box: b.data.box, text: b.data.t, font: b.data.f, size: b.data.s, color: b.data.c, align: b.data.a }
        : { id: b.id, kind: "image" as const, box: b.data.box },
    ),
    contentHash: fnv(content),
    formXObjects,
  };
}

type NewOp = Pick<ContentOp, "op" | "operands" | "inlineData">;
const str = (b: Uint8Array): Operand => ({ t: "str", bytes: b, hex: true });
const num = (v: number): Operand => ({ t: "num", v: Math.round(v * 10000) / 10000 });
const nameOp = (v: string): Operand => ({ t: "name", v });

/**
 * Luồng gốc có để lại trạng thái (q chưa đóng, Q thừa, BT mở, nội dung đánh dấu BDC/BMC chưa đóng, cm/clip/gs ở cấp
 * ngoài cùng) → bọc trước khi nối nội dung mới: mở đủ q để Q thừa không chạm trạng thái ngoài, đóng ET/EMC/Q còn
 * thiếu (lần thêm sau không phải bọc lại).
 */
function needsWrap(ops: ContentOp[]): { wrap: boolean; open: string; close: string } {
  let depth = 0;
  let minDepth = 0;
  let inText = false;
  let outer = false;
  let marked = 0;
  for (const o of ops) {
    switch (o.op) {
      case "q":
        depth++;
        break;
      case "Q":
        depth--;
        if (depth < minDepth) minDepth = depth;
        break;
      case "BT":
        inText = true;
        break;
      case "ET":
        inText = false;
        break;
      case "BDC":
      case "BMC":
        marked++;
        break;
      case "EMC":
        if (marked > 0) marked--;
        break;
      case "cm":
      case "W":
      case "W*":
      case "gs":
        if (depth <= 0) outer = true;
        break;
    }
  }
  const pre = Math.min(1 - minDepth, 1024);
  const closeQ = Math.min(Math.max(pre + depth, 0), 2048);
  return {
    wrap: outer || depth !== 0 || minDepth < 0 || inText || marked > 0,
    open: "q\n".repeat(pre),
    close: (inText ? "ET\n" : "") + "EMC\n".repeat(Math.min(marked, 1024)) + "Q\n".repeat(closeQ),
  };
}

/** Tên tài nguyên chưa dùng trong `res[kind]` (tạo từ điển con nếu thiếu). */
function addResource(doc: PDFDocument, res: PDFDict, kind: "Font" | "XObject", prefix: string, ref: PDFRef): string {
  let sub = look(res, kind, PDFDict);
  if (!sub) {
    sub = doc.context.obj({});
    res.set(PDFName.of(kind), sub);
  }
  for (let i = 1; ; i++) {
    const n = `${prefix}${i}`;
    if (!sub.has(PDFName.of(n))) {
      sub.set(PDFName.of(n), ref);
      return n;
    }
  }
}

function blockOps(json: Record<string, unknown>, body: NewOp[], rot: Mat | null): NewOp[] {
  const data = new TextEncoder().encode(JSON.stringify(json));
  return [
    { op: "q", operands: [] },
    { op: "BDC", operands: [nameOp("TkAdd"), { t: "dict", entries: [["D", str(data)]] }] },
    ...(rot ? [{ op: "cm", operands: rot.map((v) => ({ t: "num", v }) as Operand) }] : []),
    ...body,
    { op: "EMC", operands: [] },
    { op: "Q", operands: [] },
  ];
}

/** Số dòng tối đa của một khung chữ thêm mới (vượt → báo lỗi, không cắt im lặng). */
export const MAX_ADD_LINES = 2000;

/**
 * Ngắt dòng theo bề rộng khung (ngắt theo từ; từ quá dài ngắt theo ký tự). Đo cộng dồn (bề rộng từ/ký tự được
 * nhớ) → tuyến tính theo độ dài chữ. Quá MAX_ADD_LINES dòng → lỗi.
 */
export function wrapLines(text: string, maxW: number, width: (s: string) => number): string[] {
  const out: string[] = [];
  const memo = new Map<string, number>();
  const w = (t: string) => {
    let v = memo.get(t);
    if (v === undefined) memo.set(t, (v = width(t)));
    return v;
  };
  const space = w(" ");
  const push = (l: string) => {
    if (out.length >= MAX_ADD_LINES) throw new TakiError("INVALID_FILE", "pdf.addTooManyLines");
    out.push(l);
  };
  for (const para of text.split("\n")) {
    let cur = "";
    let curW = 0;
    for (const word of para.split(" ")) {
      const ww = word.length > 64 ? Array.from(word).reduce((n, ch) => n + w(ch), 0) : w(word);
      const candW = cur ? curW + space + ww : ww;
      if (candW <= maxW || (!cur && ww <= maxW)) {
        cur = cur ? `${cur} ${word}` : word;
        curW = candW;
        continue;
      }
      if (cur) push(cur);
      cur = "";
      curW = 0;
      // Từ dài hơn khung: cắt theo ký tự.
      let piece = "";
      let pw = 0;
      for (const ch of Array.from(word)) {
        const cw = w(ch);
        if (piece && pw + cw > maxW) {
          push(piece);
          piece = "";
          pw = 0;
        }
        piece += ch;
        pw += cw;
      }
      if (ww <= maxW) {
        cur = word;
        curW = ww;
      } else {
        cur = piece;
        curW = pw;
      }
    }
    push(cur);
  }
  return out;
}

/** Ký tự phông không có glyph → lỗi liệt kê ký tự thiếu (không bỏ chữ im lặng). */
function assertGlyphs(font: PDFFont, text: string) {
  const ff = (font as unknown as { embedder?: { font?: { hasGlyphForCodePoint?: (c: number) => boolean } } }).embedder?.font;
  if (!ff?.hasGlyphForCodePoint) return;
  const missing = new Set<string>();
  for (const ch of text) {
    if (ch === "\n") continue;
    if (!ff.hasGlyphForCodePoint(ch.codePointAt(0)!)) missing.add(ch);
    if (missing.size >= 12) break;
  }
  if (missing.size) throw new TakiError("FORMAT_UNSUPPORTED", `pdf.addGlyphs:${[...missing].join("")}`);
}

/** Khung theo hướng màn hình của trang /Rotate → (ma trận khối, khung cục bộ). Khung vào/ra theo không gian trang. */
function rotFrame(rot: number, b: Box): { M: Mat | null; local: Box; toUser: (l: Box) => Box } {
  const w = b.x1 - b.x0;
  const h = b.y1 - b.y0;
  let M: Mat | null = null;
  let local: Box = b;
  if (rot === 90) [M, local] = [[0, 1, -1, 0, b.x1, b.y0], { x0: 0, y0: 0, x1: h, y1: w }];
  else if (rot === 180) [M, local] = [[-1, 0, 0, -1, b.x1, b.y1], { x0: 0, y0: 0, x1: w, y1: h }];
  else if (rot === 270) [M, local] = [[0, -1, 1, 0, b.x0, b.y1], { x0: 0, y0: 0, x1: h, y1: w }];
  const toUser = (l: Box): Box => {
    if (!M) return l;
    const pts = [apply(M, l.x0, l.y0), apply(M, l.x1, l.y1)];
    return { x0: Math.min(pts[0][0], pts[1][0]), y0: Math.min(pts[0][1], pts[1][1]), x1: Math.max(pts[0][0], pts[1][0]), y1: Math.max(pts[0][1], pts[1][1]) };
  };
  return { M, local, toUser };
}

/** Khung chữ thêm mới → luồng BT…ET (phông nhúng subset có ToUnicode), trả về khung đã tính lại. */
function layoutText(spec: Required<AddTextSpec>, font: PDFFont, resName: string): { body: NewOp[]; box: Box } {
  const { box, size } = spec;
  const maxW = Math.max(box.x1 - box.x0, size);
  assertGlyphs(font, spec.text);
  const lines = wrapLines(spec.text, maxW, (s) => font.widthOfTextAtSize(s, size));
  const ascent = font.heightAtSize(size, { descender: false });
  const lh = size * 1.2;
  const need = ascent + (lines.length - 1) * lh + size * 0.3;
  const nb: Box = { x0: box.x0, x1: box.x0 + maxW, y1: box.y1, y0: Math.min(box.y0, box.y1 - need) };
  const body: NewOp[] = [
    { op: "BT", operands: [] },
    { op: "Tc", operands: [num(0)] },
    { op: "Tw", operands: [num(0)] },
    { op: "Tz", operands: [num(100)] },
    { op: "Ts", operands: [num(0)] },
    { op: "Tr", operands: [num(0)] },
    { op: "rg", operands: spec.color.map(num) },
    { op: "Tf", operands: [nameOp(resName), num(size)] },
  ];
  lines.forEach((ln, i) => {
    if (!ln) return;
    const w = font.widthOfTextAtSize(ln, size);
    const x = spec.align === "center" ? nb.x0 + (maxW - w) / 2 : spec.align === "right" ? nb.x1 - w : nb.x0;
    const y = box.y1 - ascent - i * lh;
    body.push({ op: "Tm", operands: [1, 0, 0, 1, x, y].map(num) }, { op: "Tj", operands: [str((font.encodeText(ln) as PDFHexString).asBytes())] });
  });
  body.push({ op: "ET", operands: [] });
  return { body, box: nb };
}

function imageBody(n: string, iw: number, ih: number, box: Box): { body: NewOp[]; box: Box } {
  const bw = box.x1 - box.x0;
  const bh = box.y1 - box.y0;
  const s = Math.min(bw / iw, bh / ih);
  const w = iw * s;
  const h = ih * s;
  const x = box.x0 + (bw - w) / 2;
  const y = box.y0 + (bh - h) / 2;
  return {
    body: [{ op: "q", operands: [] }, { op: "cm", operands: [w, 0, 0, h, x, y].map(num) }, { op: "Do", operands: [nameOp(n)] }, { op: "Q", operands: [] }],
    box: { x0: x, y0: y, x1: x + w, y1: y + h },
  };
}

/** Bỏ nửa cặp thay thế (surrogate) lẻ; chuẩn hóa NFC, xuống dòng, ký tự điều khiển. */
const dropLoneSurrogates = (t: string) => t.replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "");
const cleanText = (t: string) => dropLoneSurrogates(t).normalize("NFC").replace(/\r\n?/g, "\n").replace(/[\u0000-\u0009\u000b-\u001f\u007f]/g, " ");

function checkSpec(s: Partial<AddTextSpec>) {
  if (s.box !== undefined && !(okBox(s.box) && s.box.x1 - s.box.x0 >= 2 && s.box.y1 - s.box.y0 >= 2)) throw new TakiError("INVALID_FILE", "pdf.addBox");
  if (s.size !== undefined && !(finite(s.size) && s.size >= 2 && s.size <= 400)) throw new TakiError("INVALID_FILE", "pdf.addSize");
  if (s.color !== undefined && !(Array.isArray(s.color) && s.color.length === 3 && s.color.every((v) => finite(v) && v >= 0 && v <= 1))) throw new TakiError("INVALID_FILE", "pdf.addColor");
  if (s.font !== undefined && s.font !== "sans" && s.font !== "mono") throw new TakiError("INVALID_FILE", "pdf.addFont");
  if (s.align !== undefined && s.align !== "left" && s.align !== "center" && s.align !== "right") throw new TakiError("INVALID_FILE", "pdf.addAlign");
  if (s.text !== undefined && (typeof s.text !== "string" || s.text.length > MAX_ADD_TEXT)) throw new TakiError("INVALID_FILE", "pdf.addText");
}

/**
 * Áp dụng chỉnh sửa lên MỘT trang. `contentHash` phải khớp với `listPageObjects` — nếu trang đã đổi, từ chối
 * (id toán tử không còn đúng). Trả PDF mới; tệp gốc không bị đụng.
 */
export async function applyPdfEdits(
  bytes: Uint8Array,
  pageIndex: number,
  edits: PdfEdit[],
  opts: { contentHash: string; fallbackFont: Uint8Array; monoFont?: Uint8Array },
): Promise<EditResult> {
  if (!edits.length) throw new TakiError("INVALID_FILE", "noEdits");
  const doc = await loadForEdit(bytes);
  doc.registerFontkit(fontkit);
  const page = pageOf(doc, pageIndex);
  const content = pageContentBytes(page);
  if (fnv(content) !== opts.contentHash) throw new TakiError("FILE_CHANGED", "pdf.pageChanged");
  const ops = parseContent(content);
  const pc: PageCtx = { doc, page, content, ops, fonts: new FontCache() };
  const { shows, images, forms, added } = await walk(pc);
  const rotA = page.getRotation().angle;
  const rot = (((Math.round(rotA / 90) * 90) % 360) + 360) % 360;
  /** Thay thế theo đích: 0 = trang, k = Form XObject khe k − 1. */
  const replacedBy = new Map<number, Map<number, NewOp[]>>();
  const rep = (target: number) => {
    let m = replacedBy.get(target);
    if (!m) replacedBy.set(target, (m = new Map()));
    return m;
  };
  const appended: NewOp[] = [];
  const touched = new Set<number>();
  const warnings: PdfWarning[] = [];
  let substituted = 0;
  let inPlace = 0;

  // Tài nguyên theo đích (chép-khi-ghi: trang → bản riêng của trang; nhóm → bản sao Resources của nhóm).
  const formRes = new Map<number, PDFDict>();
  /** Khóa tài nguyên: trang, hoặc luồng nhóm (mọi lần đặt cùng luồng dùng chung một bản sao). */
  const resKey = (target: number) => (target === 0 ? 0 : forms[target - 1].key + 1);
  const resOf = (target: number): PDFDict => {
    if (target === 0) {
      ownPageResources(page);
      const r = resourcesOf(page);
      if (!r) throw new TakiError("INVALID_FILE", "pdf.resources");
      return r;
    }
    let r = formRes.get(resKey(target));
    if (!r) {
      const f = forms[target - 1];
      const src = f.res ?? resourcesOf(page);
      r = src ? (src.clone(doc.context) as PDFDict) : doc.context.obj({});
      for (const k of ["Font", "XObject"]) {
        const sub = look(r, k, PDFDict);
        if (sub) r.set(PDFName.of(k), sub.clone(doc.context));
      }
      formRes.set(resKey(target), r);
    }
    return r;
  };
  const fontCache = new Map<string, PDFFont>();
  const embedFont = async (kind: AddFont | "sub") => {
    let f = fontCache.get(kind);
    if (!f) {
      const data = kind === "mono" ? opts.monoFont : opts.fallbackFont;
      if (!data) throw new TakiError("FORMAT_UNSUPPORTED", "pdf.addFont");
      f = await doc.embedFont(data, { subset: true, features: { calt: false, liga: false, dlig: false, clig: false } } as never);
      fontCache.set(kind, f);
    }
    return f;
  };
  const fontNames = new Map<string, string>();
  const fontRes = async (target: number, kind: AddFont | "sub", prefix: string) => {
    const key = `${resKey(target)}:${kind}`;
    const f = await embedFont(kind);
    let n = fontNames.get(key);
    if (!n) fontNames.set(key, (n = addResource(doc, resOf(target), "Font", prefix, f.ref)));
    return { font: f, name: n };
  };

  /** Toán tử giữ chuyển động dòng của ' và " khi chữ bị xóa/thay. */
  const lineMove = (op: ContentOp): NewOp[] => {
    if (op.op === "'") return [{ op: "T*", operands: [] }];
    if (op.op === '"') {
      const [aw, ac] = op.operands;
      return [
        { op: "Tw", operands: [aw ?? num(0)] },
        { op: "Tc", operands: [ac ?? num(0)] },
        { op: "T*", operands: [] },
      ];
    }
    return [];
  };
  const claim = (id: number) => {
    if (touched.has(id)) throw new TakiError("INVALID_FILE", "pdf.duplicateEdit");
    touched.add(id);
  };
  const textSpec = (s: Partial<AddTextSpec> & { box: Box; text: string }): Required<AddTextSpec> => ({
    box: s.box,
    text: cleanText(s.text),
    font: s.font ?? "sans",
    size: s.size ?? 12,
    color: s.color ?? [0, 0, 0],
    align: s.align ?? "left",
  });
  // Trang /Rotate: bố cục theo hướng màn hình trong khung cục bộ, khối có cm xoay ngược.
  const textBlock = async (spec: Required<AddTextSpec>) => {
    const { font, name } = await fontRes(0, spec.font, "TkF");
    const fr = rotFrame(rot, spec.box);
    const { body, box } = layoutText({ ...spec, box: fr.local }, font, name);
    return blockOps({ k: "text", t: spec.text, f: spec.font, s: spec.size, c: spec.color, a: spec.align, box: fr.toUser(box) }, body, fr.M);
  };
  const imageBlock = (n: string, iw: number, ih: number, ubox: Box) => {
    const fr = rotFrame(rot, ubox);
    // Khung cục bộ đã theo hướng màn hình → ảnh đứng thẳng, giữ tỉ lệ gốc.
    const { body, box } = imageBody(n, iw, ih, fr.local);
    return blockOps({ k: "img", box: fr.toUser(box) }, body, fr.M);
  };

  for (const e of edits) {
    if (e.kind === "addText") {
      checkSpec(e);
      if (!cleanText(e.text).trim()) throw new TakiError("INVALID_FILE", "pdf.addText");
      appended.push(...(await textBlock(textSpec(e))));
      continue;
    }
    if (e.kind === "addImage") {
      checkSpec({ box: e.box });
      const emb = await embedImageSafely(doc, e.bytes);
      const n = addResource(doc, resOf(0), "XObject", "TkAi", emb.ref);
      appended.push(...imageBlock(n, emb.width, emb.height, e.box));
      continue;
    }
    if (e.kind === "editAdded" || e.kind === "deleteAdded") {
      const b = added.find((x) => x.id === e.id);
      if (!b) throw new TakiError("NOT_FOUND", "pdf.added");
      claim(b.id);
      const m = rep(0);
      for (let i = b.start; i <= b.end; i++) m.set(i, []);
      if (e.kind === "deleteAdded") continue;
      checkSpec(e);
      let ops2: NewOp[];
      if (b.data.k === "text") {
        const d = b.data;
        const t = e.text !== undefined ? cleanText(e.text) : d.t;
        if (!t.trim()) continue; // xóa hết chữ = xóa khung
        // Đổi khung: giữ chiều cao người dùng đặt (bố cục tự nới khi cần).
        ops2 = await textBlock(textSpec({ box: e.box ?? d.box, text: t, font: e.font ?? d.f, size: e.size ?? d.s, color: e.color ?? d.c, align: e.align ?? d.a }));
      } else {
        const d = b.data;
        if (!look(look(resOf(0), "XObject", PDFDict), d.n, PDFStream)) throw new TakiError("NOT_FOUND", "pdf.image");
        ops2 = imageBlock(d.n, d.iw, d.ih, e.box ?? d.box);
      }
      m.set(b.start, ops2);
      continue;
    }
    if (e.kind === "text" || e.kind === "deleteText") {
      const s = shows.find((x) => x.id === e.id);
      if (!s) throw new TakiError("NOT_FOUND", "pdf.textRun");
      claim(s.id);
      const type3 = !!s.font?.type3;
      if (type3 && !(e.kind === "text" && e.forceSubstitute)) throw new TakiError("FORMAT_UNSUPPORTED", "pdf.type3");
      if (e.kind === "deleteText") {
        rep(s.target).set(s.idx, lineMove(s.op));
        continue;
      }
      const text = dropLoneSurrogates(e.text).normalize("NFC").replace(/[\u0000-\u001f\u007f]/g, " ");
      const own = s.font && !type3 ? encodeWith(s.font, text) : null;
      if (own) {
        // Sửa tại chỗ: giữ phông, giữ toán tử (TJ thành một chuỗi — bỏ khoảng chỉnh chữ cũ).
        const operands = s.op.op === "TJ" ? [{ t: "arr" as const, items: [str(own)] }] : [...s.op.operands.slice(0, -1), str(own)];
        rep(s.target).set(s.idx, [{ op: s.op.op, operands }]);
        inPlace++;
        continue;
      }
      // Phông gốc không mã hóa được (hoặc Type3 đã được đồng ý thay): phông nhúng subset tại đúng vị trí/cỡ/ma trận chữ.
      const { font, name } = await fontRes(s.target, "sub", "TkSub");
      assertGlyphs(font, text);
      const em = type3 && s.font ? s.fontSize * s.font.unitScale * 1000 : s.fontSize;
      const encoded = (font.encodeText(text) as PDFHexString).asBytes();
      const out: NewOp[] = [...lineMove(s.op), { op: "Tf", operands: [nameOp(name), num(em)] }, { op: "Tj", operands: [str(encoded)] }];
      if (s.fontName) out.push({ op: "Tf", operands: [nameOp(s.fontName), { t: "num", v: s.fontSize }] });
      rep(s.target).set(s.idx, out);
      substituted++;
      continue;
    }
    const im = images.find((x) => x.id === e.id);
    if (!im) throw new TakiError("NOT_FOUND", "pdf.image");
    claim(im.id);
    if (e.kind === "deleteImage") {
      rep(im.target).set(im.idx, []);
      continue;
    }
    if (e.kind === "replaceImage") {
      const emb = await embedImageSafely(doc, e.bytes);
      const nm = addResource(doc, resOf(im.target), "XObject", "TkIm", emb.ref);
      // Giữ ma trận đặt ảnh; giữ tỉ lệ ảnh mới bên trong khung cũ (căn giữa).
      const wU = Math.hypot(im.ctm[0], im.ctm[1]);
      const hU = Math.hypot(im.ctm[2], im.ctm[3]);
      const R = wU > 0 ? hU / wU : 1;
      const r = emb.height / emb.width;
      let sx = 1;
      let sy = 1;
      if (r > R) sx = R / r;
      else sy = r / R;
      rep(im.target).set(im.idx, [
        { op: "q", operands: [] },
        { op: "cm", operands: [sx, 0, 0, sy, (1 - sx) / 2, (1 - sy) / 2].map(num) },
        { op: "Do", operands: [nameOp(nm)] },
        { op: "Q", operands: [] },
      ]);
      continue;
    }
    // Di chuyển/đổi kích thước: M = CTM × S × CTM⁻¹, S đưa khung cũ về khung mới (giữ góc xoay của ảnh).
    // CTM gồm cả /Matrix của nhóm và ma trận lúc Do → đúng cả khi ảnh nằm trong Form XObject.
    const b = im.box;
    const nb = e.box;
    const bw = b.x1 - b.x0;
    const bh = b.y1 - b.y0;
    const inv = invert(im.ctm);
    if (!inv || !(bw > 0 && bh > 0) || !okBox(nb) || !(nb.x1 - nb.x0 > 0.5 && nb.y1 - nb.y0 > 0.5)) throw new TakiError("INVALID_FILE", "pdf.imageBox");
    const S = mul(mul([1, 0, 0, 1, -b.x0, -b.y0], [(nb.x1 - nb.x0) / bw, 0, 0, (nb.y1 - nb.y0) / bh, 0, 0]), [1, 0, 0, 1, nb.x0, nb.y0]);
    const M = mul(mul(im.ctm, S), inv);
    rep(im.target).set(im.idx, [{ op: "q", operands: [] }, { op: "cm", operands: M.map((v) => ({ t: "num", v })) }, { op: im.op.op, operands: im.op.operands, inlineData: im.op.inlineData }, { op: "Q", operands: [] }]);
  }

  // Nhóm đối tượng đã sửa: tạo luồng MỚI cho trang này (nhóm dùng chung với trang/vị trí khác không bị đổi).
  // Sửa trên nhiều lần đặt của CÙNG một luồng nhóm: gộp theo luồng (cùng toán tử bị sửa hai lần → từ chối rõ).
  const byStream = new Map<number, { f: FormSlot; m: Map<number, NewOp[]> }>();
  for (const [target, m] of replacedBy) {
    if (target === 0) continue;
    const f = forms[target - 1];
    const g = byStream.get(f.key) ?? { f, m: new Map<number, NewOp[]>() };
    byStream.set(f.key, g);
    for (const [idx, v] of m) {
      if (g.m.has(idx)) throw new TakiError("INVALID_FILE", "pdf.formConflict");
      g.m.set(idx, v);
    }
  }
  for (const [key, { f, m }] of byStream) {
    const ns = doc.context.flateStream(rebuildContent(f.content, f.ops, m));
    for (const [k, v] of f.stream.dict.entries()) {
      const key = k.asString();
      if (key !== "/Length" && key !== "/Filter" && key !== "/DecodeParms") ns.dict.set(k, v);
    }
    const fr = formRes.get(key + 1);
    if (fr) ns.dict.set(PDFName.of("Resources"), fr);
    const ref = doc.context.register(ns);
    const xo = look(resOf(0), "XObject", PDFDict);
    if (!xo) throw new TakiError("INVALID_FILE", "pdf.resources");
    for (const n of new Set(forms.filter((x) => x.key === key).map((x) => x.name))) xo.set(PDFName.of(n), ref);
  }

  const pageRep = replacedBy.get(0);
  if (pageRep || appended.length) {
    let out = pageRep ? rebuildContent(content, ops, pageRep) : content;
    if (appended.length) {
      const enc = new TextEncoder();
      const w = needsWrap(ops);
      const parts: Uint8Array[] = w.wrap ? [enc.encode(w.open), out, enc.encode("\n" + w.close)] : [out];
      for (const o of appended) parts.push(enc.encode("\n"), serializeOp(o));
      parts.push(enc.encode("\n"));
      out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
      let at = 0;
      for (const p of parts) {
        out.set(p, at);
        at += p.length;
      }
    }
    const stream = doc.context.flateStream(out);
    page.node.set(PDFName.of("Contents"), doc.context.obj([doc.context.register(stream)]));
  }
  // Khung đã thêm bị sửa/xóa: bỏ tài nguyên TAKI không còn ai dùng. Không xóa tên mà nội dung gốc (ngoài khối),
  // khối còn giữ hoặc khối mới vẫn dùng, cũng không xóa khi đối tượng đó còn được tên khác trỏ tới.
  const gone = new Set(edits.flatMap((e) => (e.kind === "deleteAdded" || e.kind === "editAdded" ? [e.id] : [])));
  if (gone.size) {
    const blockAt = new Int32Array(ops.length).fill(0);
    for (const b of added) blockAt.fill(1, b.start, b.end + 1);
    const usedOutside = new Set<string>();
    ops.forEach((o, i) => {
      if (blockAt[i]) return;
      if ((o.op === "Tf" || o.op === "Do") && o.operands[0]?.t === "name") usedOutside.add(o.operands[0].v);
    });
    const keepNames = new Set(added.filter((o) => !gone.has(o.id)).map((o) => (o.data.k === "img" ? o.data.n : o.data.r)));
    for (const v of fontNames.values()) keepNames.add(v);
    for (const o of appended) if ((o.op === "Tf" || o.op === "Do") && o.operands[0]?.t === "name") keepNames.add(o.operands[0].v);
    const drop = (kind: "Font" | "XObject", n: string) => {
      if (!/^Tk(F|Ai)\d+$/.test(n) || usedOutside.has(n) || keepNames.has(n)) return;
      const sub = look(resOf(0), kind, PDFDict);
      const ref = sub?.get(PDFName.of(n));
      if (!sub || !ref) return;
      const shared = sub.entries().some(([k, v]) => k.asString() !== `/${n}` && v === ref);
      if (!shared) sub.delete(PDFName.of(n));
    };
    for (const e of edits) {
      if (e.kind !== "deleteAdded" && e.kind !== "editAdded") continue;
      const b = added.find((x) => x.id === e.id);
      if (b?.data.k === "img" && e.kind === "deleteAdded") drop("XObject", b.data.n);
      if (b?.data.k === "text") drop("Font", b.data.r);
    }
  }
  const signed = hasSigField(doc);
  if (signed) warnings.push("signatureInvalidated");
  const saved = await doc.save({ useObjectStreams: false });
  return { bytes: saved, warnings, substituted, inPlace };
}

function hasSigField(doc: PDFDocument): boolean {
  const af = doc.catalog.lookup(PDFName.of("AcroForm"));
  if (!(af instanceof PDFDict)) return false;
  const sf = af.lookup(PDFName.of("SigFlags"));
  if (sf instanceof PDFNumber && sf.asNumber() & 1) return true;
  const fields = af.lookup(PDFName.of("Fields"));
  if (!(fields instanceof PDFArray)) return false;
  return fields.asArray().some((r) => {
    const f = doc.context.lookup(r);
    return f instanceof PDFDict && (f.get(PDFName.of("FT")) as PDFName | undefined)?.asString() === "/Sig" && !!f.get(PDFName.of("V"));
  });
}

