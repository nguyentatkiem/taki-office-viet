import type { Affine } from "./ocr-layer";

/**
 * Chỉnh nghiêng trang scan (PDF-05): ước lượng góc nghiêng nhỏ (±15°) bằng biên dạng chiếu (projection profile)
 * trên ảnh xám đã thu nhỏ — dòng chữ thẳng hàng cho biên dạng "nhọn" nhất (tổng bình phương số điểm tối theo hàng lớn nhất).
 * Hàm thuần, chạy được trong Web Worker hoặc Node.
 *
 * Quy ước: `angle` là góc (độ) xoay ẢNH theo chiều kim đồng hồ (trục y hướng xuống) để chữ nằm ngang;
 * âm = xoay ngược chiều kim đồng hồ.
 */
export interface SkewEstimate {
  angle: number;
  /** Độ tin cậy 0–1: biên dạng ở góc tốt nhất sắc hơn biên dạng ở 0° bao nhiêu (0 = không phân biệt được). */
  confidence: number;
  /** Số điểm tối đã dùng. */
  samples: number;
  /** Số "dòng" (dải hàng tối tách biệt) ở góc tốt nhất — bằng chứng trang là chữ. */
  lines?: number;
  /** Biên dạng giống trang chữ: nhiều dòng hẹp, không bị một khối lớn (ảnh, hình) chiếm phần lớn. */
  textLike?: boolean;
}

/** Bỏ qua góc nhỏ hơn mức này (không đáng xoay ảnh lại). */
export const MIN_DESKEW_ANGLE = 0.3;
const MAX_SAMPLES = 200_000;

/** Ngưỡng Otsu cho ảnh xám 8-bit. */
export function otsu(gray: Uint8Array): number {
  const hist = new Float64Array(256);
  for (let i = 0; i < gray.length; i++) hist[gray[i]]++;
  const total = gray.length;
  let sum = 0;
  for (let t = 0; t < 256; t++) sum += t * hist[t];
  let sumB = 0;
  let wB = 0;
  let best = 0;
  let thr = 127;
  for (let t = 0; t < 256; t++) {
    wB += hist[t];
    if (!wB) continue;
    const wF = total - wB;
    if (!wF) break;
    sumB += t * hist[t];
    const mB = sumB / wB;
    const mF = (sum - sumB) / wF;
    const v = wB * wF * (mB - mF) ** 2;
    if (v > best) {
      best = v;
      thr = t;
    }
  }
  return thr;
}

function profileScore(xs: Float32Array, ys: Float32Array, n: number, deg: number, bins: Float64Array, w: number): number {
  const rad = (deg * Math.PI) / 180;
  const s = Math.sin(rad);
  const c = Math.cos(rad);
  bins.fill(0);
  const off = w + 1;
  for (let i = 0; i < n; i++) {
    const y = Math.round(xs[i] * s + ys[i] * c) + off;
    if (y >= 0 && y < bins.length) bins[y]++;
  }
  let sc = 0;
  for (let i = 0; i < bins.length; i++) sc += bins[i] * bins[i];
  return sc / Math.max(1, n);
}

/** Ước lượng góc nghiêng của ảnh xám w×h (đã thu nhỏ, khoảng 1000–1500 điểm ảnh cạnh dài). */
export function estimateSkew(gray: Uint8Array, w: number, h: number, maxAngle = 15): SkewEstimate {
  if (!(w > 8 && h > 8) || gray.length < w * h) return { angle: 0, confidence: 0, samples: 0 };
  const thr = Math.min(otsu(gray), 160);
  // Điểm tối; bỏ khung viền 2% (mép scan, lỗ dập ghim) để không lệch theo cạnh giấy.
  const mx = Math.floor(w * 0.02);
  const my = Math.floor(h * 0.02);
  let count = 0;
  for (let y = my; y < h - my; y++) for (let x = mx; x < w - mx; x++) if (gray[y * w + x] <= thr) count++;
  if (count < 300) return { angle: 0, confidence: 0, samples: count };
  // Trang gần như đen (ảnh chụp tối) — không ước lượng được.
  if (count > 0.5 * (w - 2 * mx) * (h - 2 * my)) return { angle: 0, confidence: 0, samples: count };
  const step = Math.max(1, Math.ceil(count / MAX_SAMPLES));
  const xs = new Float32Array(Math.ceil(count / step));
  const ys = new Float32Array(xs.length);
  let n = 0;
  let k = 0;
  for (let y = my; y < h - my; y++)
    for (let x = mx; x < w - mx; x++)
      if (gray[y * w + x] <= thr && k++ % step === 0 && n < xs.length) {
        xs[n] = x;
        ys[n] = y;
        n++;
      }
  const bins = new Float64Array(w + h + 2 * (w + 1));
  let best = 0;
  let bestScore = -1;
  for (let a = -maxAngle; a <= maxAngle + 1e-9; a += 0.5) {
    const sc = profileScore(xs, ys, n, a, bins, w);
    if (sc > bestScore) {
      bestScore = sc;
      best = a;
    }
  }
  for (let a = best - 0.5; a <= best + 0.5 + 1e-9; a += 0.05) {
    const sc = profileScore(xs, ys, n, a, bins, w);
    if (sc > bestScore) {
      bestScore = sc;
      best = a;
    }
  }
  const s0 = profileScore(xs, ys, n, 0, bins, w);
  const confidence = Math.max(0, Math.min(1, (bestScore - s0) / Math.max(1e-9, bestScore)));
  profileScore(xs, ys, n, best, bins, w);
  const { lines, textLike } = lineEvidence(bins);
  return { angle: Math.round(best * 100) / 100, confidence, samples: n, lines, textLike };
}

/**
 * Bằng chứng trang chữ từ biên dạng chiếu ở góc tốt nhất: đếm dải hàng "tối" (> 20% đỉnh) tách nhau bởi khoảng trống.
 * Trang chữ: ≥ 3 dải, dải dài nhất không quá 25% chiều cao vùng có nội dung. Ảnh chụp/hình lớn: một vài dải rất dày.
 */
export function lineEvidence(bins: ArrayLike<number>): { lines: number; textLike: boolean } {
  let max = 0;
  let lo = -1;
  let hi = -1;
  for (let i = 0; i < bins.length; i++) {
    if (bins[i] > max) max = bins[i];
    if (bins[i] > 0) {
      if (lo < 0) lo = i;
      hi = i;
    }
  }
  if (max <= 0 || lo < 0) return { lines: 0, textLike: false };
  const thr = 0.2 * max;
  let lines = 0;
  let run = 0;
  let longest = 0;
  for (let i = lo; i <= hi + 1; i++) {
    if (i <= hi && bins[i] > thr) run++;
    else if (run) {
      lines++;
      longest = Math.max(longest, run);
      run = 0;
    }
  }
  const span = hi - lo + 1;
  return { lines, textLike: lines >= 3 && longest <= 0.25 * span };
}

/**
 * Có nên chỉnh nghiêng không: góc đủ lớn, biên dạng rõ ràng hơn ở 0° và có dạng dòng chữ
 * (trang toàn hình/ảnh chụp/ít chữ → không xoay).
 */
export function shouldDeskew(e: SkewEstimate): boolean {
  return Math.abs(e.angle) >= MIN_DESKEW_ANGLE && e.samples >= 300 && e.confidence >= 0.05 && e.textLike !== false;
}

/** Kích thước ảnh sau khi xoay `angle` độ quanh tâm (mở rộng để không cắt góc). */
export function rotatedSize(angle: number, w: number, h: number): { w: number; h: number } {
  const r = (Math.abs(angle) * Math.PI) / 180;
  return { w: Math.ceil(w * Math.cos(r) + h * Math.sin(r)), h: Math.ceil(w * Math.sin(r) + h * Math.cos(r)) };
}

/**
 * Ma trận từ tọa độ ảnh ĐÃ chỉnh nghiêng (W2×H2, xoay `angle` độ chiều kim đồng hồ quanh tâm) về tọa độ ảnh gốc W×H
 * (điểm ảnh, y xuống). Cùng quy ước với `rotatedToOriginal`: x = a·x' + c·y' + e, y = b·x' + d·y' + f.
 */
export function skewToOriginal(angle: number, W: number, H: number, W2: number, H2: number): Affine {
  const r = (angle * Math.PI) / 180;
  const c = Math.cos(r);
  const s = Math.sin(r);
  // p = R(−θ)(p' − c2) + c1, R(−θ) = [c s; −s c]
  const cx2 = W2 / 2;
  const cy2 = H2 / 2;
  return [c, -s, s, c, W / 2 - (c * cx2 + s * cy2), H / 2 - (-s * cx2 + c * cy2)];
}

/** Hộp bao (trục thẳng) của một hộp sau phép biến đổi afin — để vẽ đánh dấu từ lên ảnh trang như đang hiển thị. */
export function bboxThrough(m: Affine, b: { x0: number; y0: number; x1: number; y1: number }): { x0: number; y0: number; x1: number; y1: number } {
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
