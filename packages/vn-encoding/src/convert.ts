import { isValidVietnameseSyllable } from "./syllable";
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

type Emit = (out: string, src: number) => void;

/** Chạy bộ giải mã, gọi emit(chuỗi ra, vị trí ký tự nguồn đầu tiên tạo ra nó). Chưa chuẩn hóa NFC. */
function decode(text: string, enc: LegacyEncoding, opts: ConvertOptions, emit: Emit): void {
  switch (enc) {
    case "tcvn3":
      return fromTcvn3(text, emit);
    case "vni":
      return fromVni(text, emit);
    case "viqr":
      return fromViqr(text, opts.viqrStrict ?? /\\[.?]/.test(text), emit);
    case "nfd":
      for (let i = 0; i < text.length; i++) emit(text[i], i);
  }
}

const finish = (s: string, enc: LegacyEncoding, opts: ConvertOptions) => (enc === "tcvn3" && opts.tcvn3Uppercase ? s.toLocaleUpperCase("vi") : s.normalize("NFC"));

/** Chuyển văn bản bảng mã cũ (đọc như cp1252) sang Unicode NFC. Ký tự không thuộc bảng mã giữ nguyên. */
export function convertLegacy(text: string, enc: LegacyEncoding, opts: ConvertOptions = {}): string {
  let out = "";
  decode(text, enc, opts, (s) => (out += s));
  return finish(out, enc, opts);
}

/**
 * Chuyển nhiều đoạn liền nhau (các run của cùng một đoạn văn) như MỘT chuỗi — dấu VNI/VIQR có thể nằm ở run kế tiếp —
 * rồi chia kết quả lại theo đoạn: ký tự ra thuộc đoạn chứa ký tự nguồn đầu tiên tạo ra nó.
 */
export function convertLegacySegments(segments: string[], enc: LegacyEncoding, opts: ConvertOptions = {}): string[] {
  const text = segments.join("");
  const starts: number[] = [];
  let acc = 0;
  for (const s of segments) {
    starts.push(acc);
    acc += s.length;
  }
  const chunks: { s: string; src: number }[] = [];
  decode(text, enc, opts, (s, src) => chunks.push({ s, src }));
  const full = finish(chunks.map((c) => c.s).join(""), enc, opts);
  // Độ dài (sau NFC) của phần ra sinh từ các ký tự nguồn trước mỗi ranh giới. Dấu tổ hợp chỉ ghép về trước nên phần đầu luôn khớp.
  const cut: number[] = [0];
  let ci = 0;
  let prefix = "";
  for (let k = 1; k < segments.length; k++) {
    while (ci < chunks.length && chunks[ci].src < starts[k]) prefix += chunks[ci++].s;
    cut.push(Math.min(full.length, finish(prefix, enc, opts).length));
  }
  cut.push(full.length);
  return segments.map((_, k) => full.slice(cut[k], Math.max(cut[k], cut[k + 1])));
}

function fromTcvn3(text: string, emit: Emit): void {
  let i = 0;
  for (const ch of text) {
    const b = byteOf(ch.codePointAt(0)!);
    const m = b >= 0 ? TCVN3_DECODE.get(b) : undefined;
    emit(m ?? ch, i);
    i += ch.length;
  }
}

function fromVni(text: string, emit: Emit): void {
  for (let i = 0; i < text.length; i++) {
    const hit2 = i + 1 < text.length ? VNI_DECODE.get(text[i] + text[i + 1]) : undefined;
    if (hit2) {
      emit(hit2, i);
      i++;
      continue;
    }
    emit(VNI_DECODE.get(text[i]) ?? text[i], i);
  }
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
/** Văn bản có dấu hiệu VIQR rõ ràng (dấu mũ/móc/huyền/ngã sau nguyên âm, hoặc dd đầu từ)? */
const VIQR_EVIDENCE = /[aeiouy][\^(+`~]|(^|[^\p{L}])dd[aeiouy]/iu;

function isWordStart(s: string, i: number) {
  return i === 0 || !LETTER.test(s[i - 1]);
}

/**
 * ? và . sau nguyên âm (chế độ không chặt): là dấu thanh nếu chữ tiếp tục, ngay sau có dấu câu thoát (\. \?),
 * hoặc nguyên âm vừa mang dấu mũ/móc (o+? = ở). Ở cuối từ, chỉ coi là dấu thanh khi văn bản có dấu hiệu VIQR khác
 * — để câu tiếng Anh/không dấu ("Is it ok? yes. a. b.") không bị đổi.
 */
function punctIsTone(s: string, i: number, j: number, shaped: boolean, evidence: boolean, base: string, tone: number): boolean {
  const next = s[j + 1];
  if (shaped) return true;
  if (next === undefined) return false;
  if (LETTER.test(next)) {
    if (evidence) return true;
    // Không có dấu hiệu VIQR khác (file.txt, a.b@c.com): chỉ nhận khi từ ghép lại là âm tiết tiếng Việt hợp lệ.
    let a = i;
    while (a > 0 && LETTER.test(s[a - 1])) a--;
    let b = j + 1;
    while (b < s.length && LETTER.test(s[b])) b++;
    return isValidVietnameseSyllable(s.slice(a, i) + toned(base, tone) + s.slice(j + 1, b));
  }
  if (next === "\\" && /[.?]/.test(s[j + 2] ?? "")) return true;
  if (!evidence) return false;
  // dấu câu khác theo ngay sau (nghi., / ba?)) → ký tự trước đó là dấu thanh
  if (/[,;:!?.)\]}"”’»]/.test(next)) return true;
  if (!/[ \t]/.test(next)) return false;
  let k = j + 1;
  while (k < s.length && /[ \t]/.test(s[k])) k++;
  const w = s[k];
  return !!w && LETTER.test(w) && w === w.toLowerCase() && w !== w.toUpperCase();
}

function fromViqr(s: string, strict: boolean, emit: Emit): void {
  const evidence = VIQR_EVIDENCE.test(s);
  for (let i = 0; i < s.length; i++) {
    const c = s[i];
    // đ: dd/DD/Dd ở đầu từ
    if ((c === "d" || c === "D") && (s[i + 1] === "d" || s[i + 1] === "D") && isWordStart(s, i)) {
      emit(c === "D" ? "Đ" : "đ", i);
      i++;
      continue;
    }
    if (c === "\\" && /['`?~.^(+]/.test(s[i + 1] ?? "")) {
      emit(s[i + 1], i);
      i++;
      continue;
    }
    if (!VOWEL.test(c)) {
      emit(c, i);
      continue;
    }
    const upper = c !== c.toLowerCase();
    let base = c.toLowerCase();
    let j = i + 1;
    const shapes = VIQR_SHAPE[base];
    let shaped = false;
    if (shapes && s[j] && shapes[s[j]]) {
      base = shapes[s[j]];
      shaped = true;
      j++;
    }
    let tone = 0;
    const t = s[j];
    if (t && VIQR_TONE[t] !== undefined) {
      const isPunctLike = t === "?" || t === ".";
      if (!isPunctLike || strict || punctIsTone(s, i, j, shaped, evidence, base, VIQR_TONE[t])) {
        tone = VIQR_TONE[t];
        j++;
      }
    }
    const ch = toned(base, tone);
    emit(upper ? ch.toUpperCase() : ch, i);
    i = j - 1;
  }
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
