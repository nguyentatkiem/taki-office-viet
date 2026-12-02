import { splitTone } from "./tables";

const INITIALS = ["ngh", "ng", "nh", "ch", "gh", "gi", "kh", "ph", "th", "tr", "qu", "b", "c", "d", "đ", "g", "h", "k", "l", "m", "n", "p", "r", "s", "t", "v", "x", ""];
const NUCLEI = new Set([
  "a", "ă", "â", "e", "ê", "i", "y", "o", "ô", "ơ", "u", "ư",
  "ai", "ao", "au", "ay", "âu", "ây", "eo", "êu", "ia", "iu", "iê", "yê", "oa", "oă", "oe", "oi", "ôi", "ơi", "oo", "ôô",
  "ua", "uâ", "uê", "ui", "uô", "uơ", "uy", "ưa", "ưi", "ưu", "ươ", "oai", "oay", "oao", "oeo", "uây", "uôi", "uya",
  "uyê", "uyu", "ươi", "ươu", "iêu", "yêu", "uêu", "uơi", "ưo",
]);
const FINALS = ["ch", "nh", "ng", "c", "m", "n", "p", "t", ""];

/** Chữ cái tiếng Việt hợp lệ (thường + HOA, mọi dấu). */
const VN_LETTER = /^[a-zA-ZàáảãạăằắẳẵặâầấẩẫậèéẻẽẹêềếểễệìíỉĩịòóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵđÀÁẢÃẠĂẰẮẲẴẶÂẦẤẨẪẬÈÉẺẼẸÊỀẾỂỄỆÌÍỈĨỊÒÓỎÕỌÔỒỐỔỖỘƠỜỚỞỠỢÙÚỦŨỤƯỪỨỬỮỰỲÝỶỸỴĐ]$/;
const VN_DIACRITIC = /[àáảãạăằắẳẵặâầấẩẫậèéẻẽẹêềếểễệìíỉĩịòóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵđ]/i;

/** Âm tiết có đúng cấu trúc tiếng Việt (phụ âm đầu + vần + âm cuối, tối đa một dấu thanh)? */
export function isValidVietnameseSyllable(word: string): boolean {
  if (!word) return false;
  const w = word.normalize("NFC").toLocaleLowerCase("vi");
  let tones = 0;
  let plain = "";
  for (const ch of w) {
    const { base, tone } = splitTone(ch);
    if (tone) tones++;
    plain += base;
  }
  if (tones > 1) return false;
  if (![...plain].every((c) => VN_LETTER.test(c))) return false;
  for (const ini of INITIALS) {
    if (!plain.startsWith(ini)) continue;
    const rest = plain.slice(ini.length);
    if (!rest) return ini === "gi"; // "gì", "gỉ"
    for (const fin of FINALS) {
      if (!rest.endsWith(fin)) continue;
      const nuc = rest.slice(0, rest.length - fin.length);
      if (!nuc) continue;
      if (NUCLEI.has(nuc)) return true;
      // "gi" + vần bắt đầu bằng i (giữ, giếng): phần còn lại sau "g"
      if (ini === "gi" && NUCLEI.has("i" + nuc)) return true;
      if (ini === "qu" && NUCLEI.has("u" + nuc)) return true;
    }
  }
  return false;
}

export interface SuspiciousWord {
  word: string;
  index: number;
  reason: "garbage" | "invalidSyllable";
}

/** Tách từ: giữ cả ký tự "rác" latin1 trong từ để phát hiện. */
export function tokenize(text: string): { word: string; index: number }[] {
  const out: { word: string; index: number }[] = [];
  const re = /[^\s.,;:!?()"“”'‘’[\]{}<>/\\|\-–—…*_=+#%&@0-9]+/gu;
  for (const m of text.matchAll(re)) out.push({ word: m[0], index: m.index ?? 0 });
  return out;
}

/** Từ cần kiểm tra lại sau chuyển đổi: còn ký tự lạ, hoặc có dấu tiếng Việt nhưng sai cấu trúc âm tiết. */
export function suspiciousWords(text: string): SuspiciousWord[] {
  const out: SuspiciousWord[] = [];
  for (const { word, index } of tokenize(text)) {
    const chars = [...word.normalize("NFC")];
    if (chars.some((c) => !VN_LETTER.test(c))) {
      out.push({ word, index, reason: "garbage" });
      continue;
    }
    if (VN_DIACRITIC.test(word) && !isValidVietnameseSyllable(word)) out.push({ word, index, reason: "invalidSyllable" });
  }
  return out;
}

export function hasVietnameseDiacritics(text: string): boolean {
  return VN_DIACRITIC.test(text.normalize("NFC"));
}
