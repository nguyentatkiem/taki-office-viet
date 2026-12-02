import { convertLegacy, type LegacyEncoding } from "./convert";
import { hasVietnameseDiacritics, suspiciousWords, tokenize } from "./syllable";

export type DetectedEncoding = LegacyEncoding | "unicode";

export interface Detection {
  encoding: DetectedEncoding;
  /** 0–1. */
  confidence: number;
  /** Giải thích ngắn (tiếng Việt) để hiển thị. */
  evidence: string;
  scores: Record<LegacyEncoding, number>;
}

/** Chữ Việt dựng sẵn ngoài latin1: đã là Unicode. */
const UNICODE_VN = /[ăĂđĐơƠưƯẠ-ỹ]/;
const COMBINING = /[̛̣̀́̃̉̂̆]/;

function score(text: string, enc: LegacyEncoding) {
  const out = convertLegacy(text, enc);
  const before = tokenize(text);
  const after = tokenize(out);
  let changed = 0;
  // so khớp theo vị trí từ (số từ có thể lệch với VIQR/dd)
  const n = Math.min(before.length, after.length);
  for (let i = 0; i < n; i++) if (before[i].word !== after[i].word) changed++;
  if (before.length !== after.length) changed += Math.abs(before.length - after.length);
  const bad = suspiciousWords(out).length;
  const badBefore = suspiciousWords(text).length;
  const fixed = Math.max(0, badBefore - bad);
  return { changed, bad, fixed, value: changed - 3 * bad + fixed };
}

/** Đoán bảng mã của văn bản (đã đọc như cp1252). */
export function detectEncoding(text: string): Detection {
  const zero: Record<LegacyEncoding, number> = { tcvn3: 0, vni: 0, viqr: 0, nfd: 0 };
  if (!text.trim()) return { encoding: "unicode", confidence: 1, evidence: "Văn bản trống.", scores: zero };
  if (COMBINING.test(text) && text.normalize("NFC") !== text)
    return { encoding: "nfd", confidence: 0.95, evidence: "Có dấu tổ hợp tách rời (Unicode tổ hợp) — chỉ cần chuẩn hóa NFC.", scores: { ...zero, nfd: 1 } };
  if (UNICODE_VN.test(text)) {
    const bad = suspiciousWords(text).length;
    return { encoding: "unicode", confidence: bad ? 0.7 : 0.98, evidence: "Văn bản đã dùng chữ Việt Unicode dựng sẵn.", scores: zero };
  }
  // Chữ Việt chỉ dùng dấu có trong Latin-1 (Giá bán, Bà Tâm, Hà Nội…): nếu mọi từ đều là chữ cái hợp lệ (không có ký tự "rác"
  // kiểu ¸ µ ­ Ö ä) và hầu hết từ có dấu là âm tiết tiếng Việt đúng → đã là Unicode, KHÔNG chuyển.
  const suspicious = suspiciousWords(text);
  const hasDiacritics = hasVietnameseDiacritics(text);
  if (hasDiacritics && !suspicious.some((w) => w.reason === "garbage")) {
    const marked = tokenize(text).filter((w) => hasVietnameseDiacritics(w.word)).length || 1;
    const invalid = suspicious.length;
    if (invalid / marked <= 0.2) return { encoding: "unicode", confidence: invalid ? 0.85 : 0.95, evidence: "Các từ có dấu đều là chữ Việt Unicode hợp lệ — giữ nguyên.", scores: zero };
  }
  const cand: LegacyEncoding[] = ["tcvn3", "vni", "viqr"];
  const res = cand.map((e) => ({ e, ...score(text, e) }));
  const scores = { ...zero };
  for (const r of res) scores[r.e] = r.value;
  res.sort((a, b) => b.value - a.value);
  const best = res[0];
  const words = tokenize(text).length || 1;
  // Văn bản có chữ Việt/Latin có dấu: bảng mã cũ chỉ được chọn khi chuyển đổi thật sự sửa được từ lỗi.
  if (best.changed === 0 || best.value <= 0 || (hasDiacritics && best.fixed === 0)) {
    return { encoding: "unicode", confidence: 0.6, evidence: "Không thấy mẫu ký tự của bảng mã cũ (có thể là văn bản không dấu hoặc đã là Unicode).", scores };
  }
  const second = res[1]?.value ?? 0;
  const good = Math.max(0, best.changed - best.bad);
  let confidence = good / Math.max(1, best.changed);
  if (second > 0) confidence *= Math.min(1, (best.value - second) / Math.max(1, best.value) + 0.5);
  confidence = Math.max(0.05, Math.min(0.99, confidence * Math.min(1, 0.6 + best.changed / words)));
  const name = { tcvn3: "TCVN3 (ABC)", vni: "VNI", viqr: "VIQR", nfd: "Unicode tổ hợp" }[best.e];
  return {
    encoding: best.e,
    confidence: Math.round(confidence * 100) / 100,
    evidence: `${best.changed} từ khớp mẫu ${name}${best.bad ? `, ${best.bad} từ cần kiểm tra lại sau khi chuyển` : ", không có từ nghi vấn sau khi chuyển"}.`,
    scores,
  };
}
