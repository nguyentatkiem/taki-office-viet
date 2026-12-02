import type { Affine } from "./ocr-layer";
import type { OcrPage, OcrWord } from "./ocr-result";

/**
 * Tự nhận hướng trang scan cho OCR (PDF-05). Bản build chỉ có lõi tesseract LSTM (không có dữ liệu OSD),
 * nên hướng được chọn bằng cách nhận dạng ảnh thu nhỏ ở 90/180/270° rồi so điểm với kết quả 0° (độ phân giải đầy đủ):
 * số chữ cái VÀ chữ số trong các từ engine tin cậy (≥ 60) — chữ ngược/nằm ngang cho rất ít từ tin cậy.
 * Đếm cả chữ số để trang bảng số đứng thẳng không bị xoay nhầm.
 *
 * Quy ước: `deg` là góc xoay ẢNH theo chiều kim đồng hồ để chữ đứng thẳng.
 */
export type Orientation = 0 | 90 | 180 | 270;

const LETTER = /[\p{L}\p{N}]/gu;

/** Điểm của một kết quả OCR: tổng số chữ cái/chữ số trong các từ ≥ 2 ký tự, có độ tin cậy ≥ ngưỡng, nhân tỉ lệ tin cậy. */
export function orientationScore(p: Pick<OcrPage, "words">, minConfidence = 60): number {
  let s = 0;
  for (const w of p.words) {
    const c = w.confidence;
    if (c === undefined || c < minConfidence) continue;
    const letters = w.text.match(LETTER)?.length ?? 0;
    if (letters < 2) continue;
    s += letters * (c / 100);
  }
  return s;
}

/** Kết quả ở hướng 0° đủ tốt thì không cần thử hướng khác (tiết kiệm 3–4 lần nhận dạng). */
export function uprightLooksGood(p: Pick<OcrPage, "words" | "meanConfidence">): boolean {
  const good = p.words.filter((w) => (w.confidence ?? 0) >= 60 && (w.text.match(LETTER)?.length ?? 0) >= 2).length;
  const total = p.words.length;
  if (total === 0) return false;
  return (p.meanConfidence ?? 0) >= 70 && good >= 5 && good / total >= 0.6;
}

/**
 * Chọn hướng từ điểm của từng hướng đã thử. Hướng khác 0° chỉ được chọn khi rõ ràng hơn: ≥ 1,5 lần điểm 0°,
 * ≥ 20 điểm, và khi 0° gần như không đọc được gì (< 10 điểm) thì phải ≥ 40 điểm — tránh xoay nhầm trang ít chữ,
 * toàn hình hoặc chữ số mà engine đọc kém ở mọi hướng.
 */
export function pickOrientation(scores: Partial<Record<Orientation, number>>): Orientation {
  const s0 = scores[0] ?? 0;
  let best: Orientation = 0;
  let bestScore = s0;
  for (const d of [90, 180, 270] as const) {
    const v = scores[d];
    if (v !== undefined && v > bestScore) {
      best = d;
      bestScore = v;
    }
  }
  if (best === 0) return 0;
  const floor = s0 < 10 ? 40 : 20;
  return bestScore >= floor && bestScore >= 1.5 * s0 ? best : 0;
}

/**
 * Ma trận từ tọa độ ảnh ĐÃ XOAY `deg` (chiều kim đồng hồ) về tọa độ ảnh gốc kích thước W×H (pixel, y xuống).
 * Dạng [a,b,c,d,e,f]: x = a·x' + c·y' + e, y = b·x' + d·y' + f.
 */
export function rotatedToOriginal(deg: Orientation, W: number, H: number): Affine {
  switch (deg) {
    case 90:
      // ảnh xoay có kích thước H×W; x' = H − y, y' = x
      return [0, -1, 1, 0, 0, H];
    case 180:
      return [-1, 0, 0, -1, W, H];
    case 270:
      // x' = y, y' = W − x
      return [0, 1, -1, 0, W, 0];
    default:
      return [1, 0, 0, 1, 0, 0];
  }
}

/** m1 ∘ m2: áp m2 trước rồi m1 (cùng quy ước ma trận pdf.js). */
export function composeAffine(m1: Affine, m2: Affine): Affine {
  const [a1, b1, c1, d1, e1, f1] = m1;
  const [a2, b2, c2, d2, e2, f2] = m2;
  return [a1 * a2 + c1 * b2, b1 * a2 + d1 * b2, a1 * c2 + c1 * d2, b1 * c2 + d1 * d2, a1 * e2 + c1 * f2 + e1, b1 * e2 + d1 * f2 + f1];
}

/** Hộp bao của từ trên ảnh đã xoay → hộp bao (trục thẳng) trên ảnh gốc, để vẽ đánh dấu lên ảnh trang như đang hiển thị. */
export function bboxToOriginal(b: NonNullable<OcrWord["bbox"]>, deg: Orientation, W: number, H: number): NonNullable<OcrWord["bbox"]> {
  if (deg === 0) return b;
  const m = rotatedToOriginal(deg, W, H);
  const pts = [
    [b.x0, b.y0],
    [b.x1, b.y0],
    [b.x0, b.y1],
    [b.x1, b.y1],
  ].map(([x, y]) => [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]]);
  const xs = pts.map((p) => p[0]);
  const ys = pts.map((p) => p[1]);
  return { x0: Math.min(...xs), y0: Math.min(...ys), x1: Math.max(...xs), y1: Math.max(...ys) };
}
