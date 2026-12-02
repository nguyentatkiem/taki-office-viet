import fontkit from "@pdf-lib/fontkit";
import pako from "pako";
import { EncryptedPDFError, PDFArray, PDFDict, PDFDocument, PDFHexString, PDFName, PDFNumber, PDFRawStream, PDFStream, StandardFonts, decodePDFRawStream, type PDFFont, type PDFPage } from "pdf-lib";
import { TakiError } from "@taki/core";
import { IDENTITY, apply, invert, matOf, mul, nums, parseContent, rebuildContent, type ContentOp, type Mat, type Operand } from "./content";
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
 * Giới hạn: chữ/ảnh nằm trong nhóm đối tượng (Form XObject) và phông Type3 chưa sửa được (vẫn được giữ nguyên).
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
  /** Sửa/xóa được (phông Type3: không). */
  editable: boolean;
}

export interface PdfImageObject {
  id: number;
  inline: boolean;
  name?: string;
  width?: number;
  height?: number;
  box: Box;
}

export interface PageObjects {
  runs: PdfTextRun[];
  images: PdfImageObject[];
  /** Băm luồng nội dung: chỉnh sửa gửi kèm để từ chối khi trang đã đổi (id cũ không còn đúng). */
  contentHash: string;
  /** Số nhóm đối tượng (Form XObject) trên trang — nội dung bên trong chưa sửa được. */
  formXObjects: number;
}

export type PdfEdit =
  | { kind: "text"; id: number; text: string }
  | { kind: "deleteText"; id: number }
  | { kind: "deleteImage"; id: number }
  | { kind: "replaceImage"; id: number; bytes: Uint8Array }
  | { kind: "moveImage"; id: number; box: Box };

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

/** Mô phỏng trạng thái đồ họa + chữ để định vị từng lệnh vẽ chữ và vẽ ảnh. */
async function walk(pc: PageCtx): Promise<{ shows: ShowInfo[]; images: ImageInfo2[]; formXObjects: number }> {
  const res = resourcesOf(pc.page);
  const fontsDict = look(res, "Font", PDFDict);
  const xobjs = look(res, "XObject", PDFDict);
  const shows: ShowInfo[] = [];
  const images: ImageInfo2[] = [];
  let formXObjects = 0;
  type GS = { ctm: Mat; tc: number; tw: number; th: number; tl: number; rise: number; fontName: string | null; fontSize: number };
  let gs: GS = { ctm: IDENTITY, tc: 0, tw: 0, th: 1, tl: 0, rise: 0, fontName: null, fontSize: 0 };
  const stack: GS[] = [];
  let tm: Mat = IDENTITY;
  let tlm: Mat = IDENTITY;
  const fontInfo = async (name: string | null) => (name && fontsDict ? pc.fonts.get(pc.doc, look(fontsDict, name, PDFDict)) : null);
  const td = (tx: number, ty: number) => {
    tlm = mul([1, 0, 0, 1, tx, ty], tlm);
    tm = tlm;
  };
  const show = async (op: ContentOp, id: number, items: Operand[]) => {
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
    const box = boxOf(trm, Math.min(0, adv), -0.22 * fs + gs.rise, Math.max(adv, 0.01), 0.9 * fs + gs.rise);
    const visualSize = Math.abs(fs) * Math.hypot(trm[2], trm[3]);
    shows.push({ id, op, fontName: gs.fontName, fontSize: fs, font, text, decoded: decoded && text.length > 0, box, visualSize });
  };
  for (let id = 0; id < pc.ops.length; id++) {
    const op = pc.ops[id];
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
        await show(op, id, o.slice(-1));
        break;
      case "'":
        td(0, -gs.tl);
        await show(op, id, o.slice(-1));
        break;
      case '"': {
        const [aw, ac] = nums(o);
        if (Number.isFinite(aw)) gs.tw = aw;
        if (Number.isFinite(ac)) gs.tc = ac;
        td(0, -gs.tl);
        await show(op, id, o.slice(-1));
        break;
      }
      case "TJ": {
        const arr = o[o.length - 1];
        await show(op, id, arr?.t === "arr" ? arr.items : []);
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
          images.push({ id, op, ctm: gs.ctm, inline: false, name: nm ?? undefined, width: w?.asNumber(), height: h?.asNumber(), box: boxOf(gs.ctm, 0, 0, 1, 1) });
        } else if (sub === "/Form") formXObjects++;
        break;
      }
      case "BI": {
        const d = o[0]?.t === "dict" ? o[0].entries : [];
        const get = (...keys: string[]) => {
          const e = d.find(([k]) => keys.includes(k));
          return e && e[1].t === "num" ? e[1].v : undefined;
        };
        images.push({ id, op, ctm: gs.ctm, inline: true, width: get("W", "Width"), height: get("H", "Height"), box: boxOf(gs.ctm, 0, 0, 1, 1) });
        break;
      }
    }
  }
  return { shows, images, formXObjects };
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
  const { shows, images, formXObjects } = await walk({ doc, page, content, ops, fonts: new FontCache() });
  return {
    runs: shows
      .filter((s) => s.text.trim().length > 0 || !s.decoded)
      .map((s) => ({ id: s.id, text: s.text, decoded: s.decoded, fontName: s.fontName ?? "", baseFont: s.font?.baseFont ?? "", fontSize: s.fontSize, visualSize: s.visualSize, box: s.box, editable: !s.font?.type3 })),
    images: images.map((i) => ({ id: i.id, inline: i.inline, name: i.name, width: i.width, height: i.height, box: i.box })),
    contentHash: fnv(content),
    formXObjects,
  };
}

/**
 * Áp dụng chỉnh sửa lên MỘT trang. `contentHash` phải khớp với `listPageObjects` — nếu trang đã đổi, từ chối
 * (id toán tử không còn đúng). Trả PDF mới; tệp gốc không bị đụng.
 */
export async function applyPdfEdits(
  bytes: Uint8Array,
  pageIndex: number,
  edits: PdfEdit[],
  opts: { contentHash: string; fallbackFont: Uint8Array },
): Promise<EditResult> {
  if (!edits.length) throw new TakiError("INVALID_FILE", "noEdits");
  const doc = await loadForEdit(bytes);
  doc.registerFontkit(fontkit);
  const page = pageOf(doc, pageIndex);
  const content = pageContentBytes(page);
  if (fnv(content) !== opts.contentHash) throw new TakiError("FILE_CHANGED", "pdf.pageChanged");
  const ops = parseContent(content);
  const pc: PageCtx = { doc, page, content, ops, fonts: new FontCache() };
  const { shows, images } = await walk(pc);
  const replaced = new Map<number, Array<Pick<ContentOp, "op" | "operands" | "inlineData">>>();
  const warnings: PdfWarning[] = [];
  let substituted = 0;
  let inPlace = 0;
  let subFont: PDFFont | null = null;
  let subName: string | null = null;
  const ownResources = () => ownPageResources(page);
  const str = (b: Uint8Array): Operand => ({ t: "str", bytes: b, hex: true });
  const num = (v: number): Operand => ({ t: "num", v });
  const name = (v: string): Operand => ({ t: "name", v });

  /** Toán tử giữ chuyển động dòng của ' và " khi chữ bị xóa/thay. */
  const lineMove = (op: ContentOp): Array<Pick<ContentOp, "op" | "operands">> => {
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

  for (const e of edits) {
    if (replaced.has(e.id)) throw new TakiError("INVALID_FILE", "pdf.duplicateEdit");
    if (e.kind === "text" || e.kind === "deleteText") {
      const s = shows.find((x) => x.id === e.id);
      if (!s) throw new TakiError("NOT_FOUND", "pdf.textRun");
      if (s.font?.type3) throw new TakiError("FORMAT_UNSUPPORTED", "pdf.type3");
      if (e.kind === "deleteText") {
        replaced.set(e.id, lineMove(s.op));
        continue;
      }
      const text = e.text.normalize("NFC").replace(/[\u0000-\u001f\u007f]/g, " ");
      const own = s.font ? encodeWith(s.font, text) : null;
      if (own) {
        // Sửa tại chỗ: giữ phông, giữ toán tử (TJ thành một chuỗi — bỏ khoảng chỉnh chữ cũ).
        const operands = s.op.op === "TJ" ? [{ t: "arr" as const, items: [str(own)] }] : [...s.op.operands.slice(0, -1), str(own)];
        replaced.set(e.id, [{ op: s.op.op, operands }]);
        inPlace++;
        continue;
      }
      // Phông gốc không mã hóa được: phông thay thế nhúng (subset) tại đúng vị trí/cỡ/ma trận chữ.
      if (!subFont) {
        ownResources();
        subFont = await doc.embedFont(opts.fallbackFont, { subset: true, features: { calt: false, liga: false, dlig: false, clig: false } } as never);
        subName = page.node.newFontDictionary("TkSub", subFont.ref).asString().slice(1);
      }
      const encoded = (subFont.encodeText(text) as PDFHexString).asBytes();
      const out: Array<Pick<ContentOp, "op" | "operands">> = [...lineMove(s.op), { op: "Tf", operands: [name(subName!), num(s.fontSize)] }, { op: "Tj", operands: [str(encoded)] }];
      if (s.fontName) out.push({ op: "Tf", operands: [name(s.fontName), num(s.fontSize)] });
      replaced.set(e.id, out);
      substituted++;
      continue;
    }
    const im = images.find((x) => x.id === e.id);
    if (!im) throw new TakiError("NOT_FOUND", "pdf.image");
    if (e.kind === "deleteImage") {
      replaced.set(e.id, []);
      continue;
    }
    if (e.kind === "replaceImage") {
      const emb = await embedImageSafely(doc, e.bytes);
      ownResources();
      const nm = page.node.newXObject("TkIm", emb.ref).asString().slice(1);
      // Giữ ma trận đặt ảnh; giữ tỉ lệ ảnh mới bên trong khung cũ (căn giữa).
      const wU = Math.hypot(im.ctm[0], im.ctm[1]);
      const hU = Math.hypot(im.ctm[2], im.ctm[3]);
      const R = wU > 0 ? hU / wU : 1;
      const r = emb.height / emb.width;
      let sx = 1;
      let sy = 1;
      if (r > R) sx = R / r;
      else sy = r / R;
      replaced.set(e.id, [
        { op: "q", operands: [] },
        { op: "cm", operands: [sx, 0, 0, sy, (1 - sx) / 2, (1 - sy) / 2].map(num) },
        { op: "Do", operands: [name(nm)] },
        { op: "Q", operands: [] },
      ]);
      continue;
    }
    // Di chuyển/đổi kích thước: M = CTM × S × CTM⁻¹, S đưa khung cũ về khung mới (giữ góc xoay của ảnh).
    const b = im.box;
    const nb = e.box;
    const bw = b.x1 - b.x0;
    const bh = b.y1 - b.y0;
    const inv = invert(im.ctm);
    if (!inv || !(bw > 0 && bh > 0) || !(nb.x1 - nb.x0 > 0.5 && nb.y1 - nb.y0 > 0.5)) throw new TakiError("INVALID_FILE", "pdf.imageBox");
    const S = mul(mul([1, 0, 0, 1, -b.x0, -b.y0], [(nb.x1 - nb.x0) / bw, 0, 0, (nb.y1 - nb.y0) / bh, 0, 0]), [1, 0, 0, 1, nb.x0, nb.y0]);
    const M = mul(mul(im.ctm, S), inv);
    replaced.set(e.id, [{ op: "q", operands: [] }, { op: "cm", operands: M.map(num) }, { op: im.op.op, operands: im.op.operands, inlineData: im.op.inlineData }, { op: "Q", operands: [] }]);
  }

  const out = rebuildContent(content, ops, replaced);
  const stream = doc.context.flateStream(out);
  page.node.set(PDFName.of("Contents"), doc.context.obj([doc.context.register(stream)]));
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

