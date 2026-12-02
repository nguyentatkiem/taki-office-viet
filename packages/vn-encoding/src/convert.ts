import { BASES, byteOf, charOfByte, splitTone, TCVN3_DECODE, TCVN3_ENCODE, toned, VNI_BREVE, VNI_CIRC, VNI_DECODE, VNI_I, VNI_SINGLE, VNI_TONE } from "./tables";

export type LegacyEncoding = "tcvn3" | "vni" | "viqr" | "nfd";

export interface ConvertOptions {
  /** TCVN3 từ phông "H" (.VnTimeH…): mọi chữ hiển thị là chữ HOA. */
  tcvn3Uppercase?: boolean;
  /**
   * VIQR chặt: mọi ? . sau nguyên âm là dấu thanh (dấu câu thật phải thoát bằng "").
   * Mặc định tự bật khi văn bản có ký tự thoát "\." hoặc "\?".
   */
  viqrStrict?: boolean;
}

/** Chuyển văn bản bảng mã cũ (đọc như cp1252) sang Unicode NFC. Ký tự không thuộc bảng mã giữ nguyên. */
export function convertLegacy(text: string, enc: LegacyEncoding, opts: ConvertOptions = {}): string {
  switch (enc) {
    case "tcvn3":
      return fromTcvn3(text, opts.tcvn3Uppercase ?? false);
    case "vni":
      return fromVni(text);
    case "viqr":
      return fromViqr(text, opts.viqrStrict ?? /\\[.?]/.test(text));
    case "nfd":
      return text.normalize("NFC");
  }
}

function fromTcvn3(text: string, upper: boolean): string {
  let out = "";
  for (const ch of text) {
    const b = byteOf(ch.codePointAt(0)!);
    const m = b >= 0 ? TCVN3_DECODE.get(b) : undefined;
    out += m ?? ch;
  }
  return upper ? out.toLocaleUpperCase("vi") : out.normalize("NFC");
}

function fromVni(text: string): string {
  const chars = [...text];
  let out = "";
  for (let i = 0; i < chars.length; i++) {
    const two = chars[i] + (chars[i + 1] ?? "");
    const hit2 = chars[i + 1] !== undefined ? VNI_DECODE.get(two) : undefined;
    if (hit2) {
      out += hit2;
      i++;
      continue;
    }
    out += VNI_DECODE.get(chars[i]) ?? chars[i];
  }
  return out.normalize("NFC");
}

// ---------- VIQR (RFC 1456) ----------
const VIQR_TONE: Record<string, number> = { "'": 1, "`": 2, "?": 3, "~": 4, ".": 5 };
const VIQR_SHAPE: Record<string, Record<string, string>> = {
  a: { "(": "ă", "^": "â" },
  e: { "^": "ê" },
  o: { "^": "ô", "+": "ơ" },
  u: { "+": "ư" },
};
const VOWEL = /[aeiouy]/i;
const LETTER = /\p{L}/u;

function isWordStart(s: string, i: number) {
  return i === 0 || !LETTER.test(s[i - 1]);
}

/** ? và . sau nguyên âm: là dấu thanh nếu chữ tiếp tục, hoặc từ kế tiếp viết thường (cùng câu). */
function punctIsTone(s: string, j: number): boolean {
  const next = s[j + 1];
  if (next === undefined) return false;
  if (LETTER.test(next)) return true;
  // dấu câu khác theo ngay sau (nghi., / ba?)) → ký tự trước đó là dấu thanh
  if (/[,;:!?.)\]}"”’»]/.test(next)) return true;
  if (!/[ \t]/.test(next)) return false;
  let k = j + 1;
  while (k < s.length && /[ \t]/.test(s[k])) k++;
  const w = s[k];
  return !!w && LETTER.test(w) && w === w.toLowerCase() && w !== w.toUpperCase();
}

function fromViqr(s: string, strict: boolean): string {
  let out = "";
  for (let i = 0; i < s.length; i++) {
    const c = s[i];
    // đ: dd/DD/Dd ở đầu từ
    if ((c === "d" || c === "D") && (s[i + 1] === "d" || s[i + 1] === "D") && isWordStart(s, i)) {
      out += c === "D" ? "Đ" : "đ";
      i++;
      continue;
    }
    if (c === "\\" && /['`?~.^(+]/.test(s[i + 1] ?? "")) {
      out += s[i + 1];
      i++;
      continue;
    }
    if (!VOWEL.test(c)) {
      out += c;
      continue;
    }
    const upper = c !== c.toLowerCase();
    let base = c.toLowerCase();
    let j = i + 1;
    const shapes = VIQR_SHAPE[base];
    if (shapes && s[j] && shapes[s[j]]) {
      base = shapes[s[j]];
      j++;
    }
    let tone = 0;
    const t = s[j];
    if (t && VIQR_TONE[t] !== undefined) {
      const isPunctLike = t === "?" || t === ".";
      if (!isPunctLike || strict || punctIsTone(s, j)) {
        tone = VIQR_TONE[t];
        j++;
      }
    }
    const ch = toned(base, tone);
    out += upper ? ch.toUpperCase() : ch;
    i = j - 1;
  }
  return out.normalize("NFC");
}

// ---------- Bộ mã hóa ngược (Unicode → bảng mã cũ), dùng cho kiểm thử và công cụ ----------

/** Unicode → TCVN3 (chuỗi ký tự cp1252). Chữ hoa có dấu thanh không có trong VN3: mã như chữ thường. */
export function toTcvn3(text: string): string {
  let out = "";
  for (const ch of text.normalize("NFC")) {
    let b = TCVN3_ENCODE.get(ch);
    if (b === undefined && ch !== ch.toLowerCase()) b = TCVN3_ENCODE.get(ch.toLowerCase());
    out += b === undefined ? ch : charOfByte(b);
  }
  return out;
}

/** Unicode → VNI-Windows. */
export function toVni(text: string): string {
  let out = "";
  for (const ch of text.normalize("NFC")) {
    const upper = ch !== ch.toLowerCase();
    const lower = ch.toLowerCase();
    const k = upper ? 1 : 0;
    if (lower === "đ") {
      out += upper ? "Ñ" : "ñ";
      continue;
    }
    const { base, tone } = splitTone(lower);
    if (!(BASES as readonly string[]).includes(base)) {
      out += ch;
      continue;
    }
    const cs = (s: string) => (upper ? s.toUpperCase() : s);
    switch (base) {
      case "i":
        out += tone ? VNI_I[tone][k] : cs("i");
        break;
      case "y":
        out += tone === 5 ? (upper ? "Î" : "î") : cs("y") + VNI_TONE[tone][k];
        break;
      case "â":
        out += cs("a") + VNI_CIRC[tone][k];
        break;
      case "ê":
        out += cs("e") + VNI_CIRC[tone][k];
        break;
      case "ô":
        out += cs("o") + VNI_CIRC[tone][k];
        break;
      case "ă":
        out += cs("a") + VNI_BREVE[tone][k];
        break;
      case "ơ":
        out += (upper ? "Ô" : "ô") + VNI_TONE[tone][k];
        break;
      case "ư":
        out += (upper ? "Ö" : "ö") + VNI_TONE[tone][k];
        break;
      default:
        out += cs(base) + VNI_TONE[tone][k];
    }
  }
  void VNI_SINGLE;
  return out;
}

const VIQR_TONE_CHAR = ["", "'", "`", "?", "~", "."];
const VIQR_SHAPE_OF: Record<string, [string, string]> = { ă: ["a", "("], â: ["a", "^"], ê: ["e", "^"], ô: ["o", "^"], ơ: ["o", "+"], ư: ["u", "+"] };

/** Unicode → VIQR. Ký tự dấu đứng ngay sau nguyên âm không dấu được thoát bằng "\". */
export function toViqr(text: string): string {
  const src = [...text.normalize("NFC")];
  let out = "";
  for (let i = 0; i < src.length; i++) {
    const ch = src[i];
    const upper = ch !== ch.toLowerCase();
    const lower = ch.toLowerCase();
    if (lower === "đ") {
      out += upper ? "DD" : "dd";
      continue;
    }
    const { base, tone } = splitTone(lower);
    if (!(BASES as readonly string[]).includes(base)) {
      // thoát dấu câu dễ bị hiểu nhầm là dấu thanh sau nguyên âm
      const prev = src[i - 1];
      if (/['`?~.^(+]/.test(ch) && prev) {
        const p = splitTone(prev.toLowerCase());
        if (p.tone === 0 && (BASES as readonly string[]).includes(p.base)) out += "\\";
      }
      out += ch;
      continue;
    }
    const [b, shape] = VIQR_SHAPE_OF[base] ?? [base, ""];
    out += (upper ? b.toUpperCase() : b) + shape + VIQR_TONE_CHAR[tone];
  }
  return out;
}
