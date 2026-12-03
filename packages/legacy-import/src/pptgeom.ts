/**
 * Hình tùy biến Office Art ([MS-ODRAW] 2.3.6): pVertices + pSegmentInfo + pGuides (MSOSG) + adjustValue → đường dẫn
 * chuẩn hóa 0–1 theo khung. Tính công thức (sum, product, mid, abs, min, max, if, mod, atan2, sin, cos, cosatan2,
 * sinatan2, sqrt, sumangle, ellipse, tan, …) bằng số thực, ghi nhớ theo chỉ số, có giới hạn độ sâu đệ quy, phát hiện
 * vòng lặp và ngân sách số bước tính cho cả tệp. Lệnh thoát cung elip/cung tròn/Bézier bậc hai được đổi sang Bézier bậc ba.
 *
 * LibreOffice ghi mọi hình dựng sẵn OOXML thành kiểu 0xFFF theo cách riêng: lệnh `arcTo` của OOXML (bán kính + góc bắt
 * đầu/quét, đơn vị 1/60000 độ) được ghi như lệnh nối thẳng nhưng dùng HAI đỉnh. Khi số đỉnh nhiều hơn số đỉnh các lệnh
 * cần, đỉnh thứ hai có độ lớn kiểu góc được hiểu là cung. Kết quả vô lý (không hữu hạn, vượt xa khung) → null (bộ gọi
 * vẽ gần đúng).
 */

export type PathPt = { x: number; y: number; move?: boolean; close?: boolean; c?: [number, number, number, number] };

/** Giới hạn: số công thức, độ sâu đệ quy khi công thức tham chiếu nhau, đỉnh, lệnh đoạn. */
export const GUIDE_LIMITS = { guides: 1024, depth: 64, vertices: 5000, segments: 10_000, outPoints: 10_000 };
/** Ngân sách số bước tính công thức + đỉnh cho cả tệp (chia sẻ giữa các slide). */
export const GUIDE_STEP_BUDGET = 2_000_000;

export interface CustomGeom {
  vertices: Uint8Array;
  segments: Uint8Array;
  guides?: Uint8Array;
  /** adjustValue … adjust10Value (0x147–0x150). */
  adjust: (number | undefined)[];
  /** geoLeft/Top/Right/Bottom. */
  geo?: [number, number, number, number];
}

/** Mảng IMsoArray: số phần tử, cỡ phần tử (0xFFF0 = 4 byte). */
function msoArray(b: Uint8Array): { n: number; size: number; dv: DataView } | null {
  if (b.length < 6) return null;
  const dv = new DataView(b.buffer, b.byteOffset, b.byteLength);
  const n = dv.getUint16(0, true);
  const raw = dv.getUint16(4, true);
  const size = raw === 0xfff0 ? 4 : raw;
  if (!size || 6 + n * size > b.length) return null;
  return { n, size, dv };
}

/**
 * Độ dài thật của dữ liệu phức một thuộc tính mảng: Office ghi cả 6 byte đầu mảng, LibreOffice ghi thiếu 6 byte.
 * `avail` = số byte còn lại sau vị trí đầu dữ liệu.
 */
export function msoArrayLength(b: Uint8Array, at: number, declared: number, avail: number): number {
  if (declared >= 0 && at + 6 <= b.length && avail >= 6) {
    const n = b[at] | (b[at + 1] << 8);
    const raw = b[at + 4] | (b[at + 5] << 8);
    const size = raw === 0xfff0 ? 4 : raw;
    if (size && 6 + n * size === declared + 6 && declared + 6 <= avail) return declared + 6;
  }
  return declared;
}

const FD = 65536; // độ cố định 16.16
const rad = (fd: number) => ((fd / FD) * Math.PI) / 180;

/**
 * Tính đường dẫn. `scale` ≈ cạnh lớn nhất của hình theo đơn vị tọa độ của LibreOffice (1/100 mm) — dùng để nhận ra cặp
 * (góc bắt đầu, góc quét) của cung ghi dạng LibreOffice. `budget.left` giảm theo số bước.
 */
export function customPath(g: CustomGeom, budget: { left: number }, scale = 0): PathPt[] | null {
  const va = msoArray(g.vertices);
  const sa = msoArray(g.segments);
  if (!va || !sa || (va.size !== 4 && va.size !== 8) || va.n > GUIDE_LIMITS.vertices) return null;
  const ssz = sa.size;
  if (ssz !== 2 || sa.n > GUIDE_LIMITS.segments) return null;
  const ga = g.guides ? msoArray(g.guides) : null;
  if (g.guides && (!ga || ga.size !== 8)) return null;
  const nG = ga ? Math.min(ga.n, GUIDE_LIMITS.guides) : 0;
  const [gl, gt, gr, gb] = g.geo ?? [0, 0, 21600, 21600];
  // LibreOffice ghi geo* = 0; công thức của nó mất thông tin (hằng 100000/200000 bão hòa thành 32767, hằng góc ép int16,
  // biểu thức lồng trỏ nhầm công thức) → đỉnh phụ thuộc các công thức đó không tin được (bộ gọi vẽ chữ nhật / tra bảng hình dựng sẵn).
  const loSat = !!g.geo && g.geo.every((v) => v === 0);
  const memo = new Float64Array(nG);
  const state = new Uint8Array(nG); // 0 chưa tính, 1 đang tính, 2 xong
  /** Công thức phụ thuộc hằng LibreOffice ghi hỏng (bão hòa ±32767, góc 1·n/11520 ép int16) — không tin được. */
  const lossy = new Uint8Array(nG);
  let failed = false;
  const step = () => {
    if (--budget.left < 0) failed = true;
    return !failed;
  };
  const guide = (i: number, depth: number): number => {
    if (failed || i < 0 || i >= nG || depth > GUIDE_LIMITS.depth || !step()) return ((failed = true), NaN);
    if (state[i] === 2) return memo[i];
    if (state[i] === 1) return ((failed = true), NaN); // vòng lặp
    state[i] = 1;
    const q = 6 + i * 8;
    const flags = ga!.dv.getUint16(q, true);
    const op = flags & 0x1fff;
    const param = (k: number): number => {
      const raw = ga!.dv.getUint16(q + 2 + k * 2, true);
      if (!(flags & (0x2000 << k))) return (raw << 16) >> 16; // hằng số 16 bit có dấu
      if (raw & 0x400) return guide(raw & 0x3ff, depth + 1);
      if (raw >= 0x140 && raw <= 0x143) return [gl, gt, gr, gb][raw - 0x140];
      if (raw >= 0x147 && raw <= 0x150) return g.adjust[raw - 0x147] ?? 0;
      failed = true; // tham số đặc biệt không hỗ trợ
      return NaN;
    };
    const a = param(0);
    const b = op === 3 || op === 13 ? 0 : param(1);
    const c = [0, 1, 6, 7, 11, 12, 14, 15, 0x80, 0x81, 0x82].includes(op) ? param(2) : 0;
    if (loSat) {
      if (op === 1 && !(flags & 0x2000) && !(flags & 0x8000) && a === 1 && c === 11520) lossy[i] = 1;
      for (let k = 0; k < 3; k++) {
        const raw = ga!.dv.getUint16(q + 2 + k * 2, true);
        if (flags & (0x2000 << k) ? raw & 0x400 && (raw & 0x3ff) < nG && lossy[raw & 0x3ff] : raw === 0x7fff || raw === 0x8000) lossy[i] = 1;
      }
    }
    let v: number;
    switch (op) {
      case 0: v = a + b - c; break;
      case 1: v = c === 0 ? 0 : (a * b) / c; break;
      case 2: v = (a + b) / 2; break;
      case 3: v = Math.abs(a); break;
      case 4: v = Math.min(a, b); break;
      case 5: v = Math.max(a, b); break;
      case 6: v = a > 0 ? b : c; break;
      case 7: v = Math.sqrt(a * a + b * b + c * c); break;
      case 8: v = ((Math.atan2(b, a) * 180) / Math.PI) * FD; break;
      case 9: v = a * Math.sin(rad(b)); break;
      case 10: v = a * Math.cos(rad(b)); break;
      case 11: v = a * Math.cos(Math.atan2(c, b)); break;
      case 12: v = a * Math.sin(Math.atan2(c, b)); break;
      case 13: v = Math.sqrt(Math.max(0, a)); break;
      case 14: v = a + b * FD - c * FD; break;
      case 15: v = b === 0 ? 0 : c * Math.sqrt(Math.max(0, 1 - (a / b) * (a / b))); break;
      case 16: v = a * Math.tan(rad(b)); break;
      case 0x80: v = Math.sqrt(Math.max(0, c * c - a * a)); break;
      case 0x81: v = Math.cos(rad(c)) * (a - 10800) + Math.sin(rad(c)) * (b - 10800) + 10800; break;
      case 0x82: v = -(Math.sin(rad(c)) * (a - 10800) - Math.cos(rad(c)) * (b - 10800)) + 10800; break;
      default:
        failed = true;
        v = NaN;
    }
    if (!Number.isFinite(v)) failed = true;
    memo[i] = v;
    state[i] = 2;
    return v;
  };
  // Đỉnh: giá trị 0x80000000+n (32 bit) / 0x8000+n (16 bit) = kết quả công thức n.
  const coord = (raw: number, wide: boolean): number => {
    if (wide ? raw >>> 0 >= 0x80000000 && raw >>> 0 <= 0x800003ff : (raw & 0xfc00) === 0x8000) {
      const v = guide(raw & 0x3ff, 0);
      if ((raw & 0x3ff) < nG && lossy[raw & 0x3ff]) failed = true;
      return v;
    }
    return wide ? raw | 0 : (raw << 16) >> 16;
  };
  const pts: [number, number][] = [];
  for (let i = 0; i < va.n; i++) {
    if (!step()) return null;
    const q = 6 + i * va.size;
    const wide = va.size === 8;
    const x = coord(wide ? va.dv.getUint32(q, true) : va.dv.getUint16(q, true), wide);
    const y = coord(wide ? va.dv.getUint32(q + 4, true) : va.dv.getUint16(q + 2, true), wide);
    if (failed) return null;
    pts.push([x, y]);
  }
  // Số đỉnh các lệnh cần nếu không có cung kiểu LibreOffice.
  const segs: number[] = [];
  for (let i = 0; i < sa.n; i++) segs.push(sa.dv.getUint16(6 + i * 2, true));
  let need = 0;
  for (const w of segs) {
    const type = w >> 13;
    const count = w & 0x1fff;
    if (type === 0) need += Math.max(1, count);
    else if (type === 1) need += 3 * Math.max(1, count);
    else if (type === 2) need += 1;
    else if (type === 5) need += w & 0xff;
  }
  let extra = Math.max(0, pts.length - need);
  const angleLike = (p: [number, number] | undefined) => !!p && Math.abs(p[1]) >= Math.max(60_000, 4 * scale) && Math.abs(p[1]) <= 21_600_000 && Math.abs(p[0]) <= 43_200_000;

  // Đường dẫn trong hệ tọa độ hình (chưa chuẩn hóa).
  const out: PathPt[] = [];
  let vi = 0;
  let cur: [number, number] | null = null;
  let start: [number, number] | null = null;
  const next = () => (vi < pts.length ? pts[vi++] : null);
  const lineTo = (p: [number, number]) => {
    out.push({ x: p[0], y: p[1], ...(cur ? {} : { move: true }) });
    if (!cur) start = p;
    cur = p;
  };
  const moveTo = (p: [number, number]) => {
    out.push({ x: p[0], y: p[1], move: true });
    cur = p;
    start = p;
  };
  const cubic = (c1: [number, number], c2: [number, number], p: [number, number]) => {
    if (!cur) moveTo(c1);
    out.push({ x: p[0], y: p[1], c: [c1[0], c1[1], c2[0], c2[1]] });
    cur = p;
  };
  /** Cung elip tâm (cx, cy), bán kính (rx, ry), góc tham số a0 → a0+da (radian, chiều dương theo trục y hướng xuống). */
  const ellArc = (cx: number, cy: number, rx: number, ry: number, a0: number, da: number, connect: boolean) => {
    const P = (a: number): [number, number] => [cx + rx * Math.cos(a), cy + ry * Math.sin(a)];
    const p0 = P(a0);
    if (!cur || !connect) moveTo(p0);
    else if (Math.hypot(cur[0] - p0[0], cur[1] - p0[1]) > 1e-9) lineTo(p0);
    const n = Math.min(64, Math.max(1, Math.ceil(Math.abs(da) / (Math.PI / 2))));
    const d = da / n;
    const k = (4 / 3) * Math.tan(d / 4);
    for (let i = 0; i < n; i++) {
      const s = a0 + i * d;
      const e = s + d;
      const ps = P(s);
      const pe = P(e);
      cubic([ps[0] - k * rx * Math.sin(s), ps[1] + k * ry * Math.cos(s)], [pe[0] + k * rx * Math.sin(e), pe[1] - k * ry * Math.cos(e)], pe);
    }
  };
  /** Cung theo kiểu OOXML arcTo từ điểm hiện tại: bán kính (wR, hR), góc bắt đầu/quét theo 1/60000 độ (góc nhìn). */
  const ooxmlArc = (wR: number, hR: number, st: number, sw: number) => {
    if (!cur) return;
    const vis = (deg: number) => {
      const t = (deg * Math.PI) / 180;
      return Math.atan2(wR * Math.sin(t), hR * Math.cos(t));
    };
    const s = vis(st / 60000);
    const e0 = (st + sw) / 60000;
    let da = vis(e0) - s;
    // Giữ chiều và số vòng quét như góc gốc.
    const swRad = ((sw / 60000) * Math.PI) / 180;
    while (swRad > 0 && da < 0) da += 2 * Math.PI;
    while (swRad < 0 && da > 0) da -= 2 * Math.PI;
    if (Math.abs(swRad) >= 2 * Math.PI - 1e-9) da = Math.sign(swRad) * 2 * Math.PI;
    const cx = cur[0] - wR * Math.cos(s);
    const cy = cur[1] - hR * Math.sin(s);
    ellArc(cx, cy, wR, hR, s, da, true);
  };
  for (const w of segs) {
    if (failed || out.length > GUIDE_LIMITS.outPoints) return null;
    const type = w >> 13;
    const count = w & 0x1fff;
    if (type === 0 || type === 2) {
      for (let k = 0; k < Math.max(1, count); k++) {
        // Cung kiểu LibreOffice: còn đỉnh thừa và đỉnh sau mang cặp góc.
        const degLike = loSat && extra > 0 && !!pts[vi + 1] && pts[vi + 1].every((v) => Number.isInteger(v) && Math.abs(v) <= 360);
        if (type === 0 && extra > 0 && (angleLike(pts[vi + 1]) || degLike)) {
          const r = next()!;
          const a = next()!;
          extra--;
          // LibreOffice: góc theo độ (đã chia 60000); tệp khác: 1/60000 độ.
          const k = degLike && !angleLike(a) ? 60000 : 1;
          ooxmlArc(r[0], r[1], a[0] * k, a[1] * k);
          continue;
        }
        const p = next();
        if (!p) return null;
        if (type === 2) moveTo(p);
        else lineTo(p);
      }
    } else if (type === 1) {
      for (let k = 0; k < Math.max(1, count); k++) {
        const a = next();
        const c = next();
        const p = next();
        if (!a || !c || !p) return null;
        cubic(a, c, p);
      }
    } else if (type === 3) {
      if (cur) out.push({ x: 0, y: 0, close: true });
      cur = start;
    } else if (type === 4) {
      cur = null;
      start = null;
    } else if (type === 5) {
      const esc = (w >> 8) & 0x1f;
      const n = w & 0xff;
      if (esc === 0xa || esc === 0xb || esc === 0 || esc >= 0xc) {
        // Không tô/không viền/mở rộng/kiểu nối: không vẽ; bỏ qua đỉnh kèm theo (nếu có).
        vi += n;
        continue;
      }
      if (esc === 1 || esc === 2) {
        // angleEllipseTo / angleEllipse: tâm, bán kính, (góc bắt đầu, góc quét) — độ hoặc 16.16.
        for (let k = 0; k + 3 <= n; k += 3) {
          const c = next();
          const r = next();
          const a = next();
          if (!c || !r || !a) return null;
          const deg = (v: number) => (Math.abs(v) > 1440 ? v / FD : v);
          // Góc dương ngược chiều kim đồng hồ (trục y hướng xuống → đổi dấu).
          ellArc(c[0], c[1], Math.abs(r[0]), Math.abs(r[1]), (-deg(a[0]) * Math.PI) / 180, (-deg(a[1]) * Math.PI) / 180, esc === 1);
        }
      } else if (esc >= 3 && esc <= 6) {
        // arcTo/arc (ngược chiều kim đồng hồ), clockwiseArcTo/clockwiseArc: khung (l,t)-(r,b), điểm đầu, điểm cuối.
        for (let k = 0; k + 4 <= n; k += 4) {
          const p1 = next();
          const p2 = next();
          const s = next();
          const e = next();
          if (!p1 || !p2 || !s || !e) return null;
          const cx = (p1[0] + p2[0]) / 2;
          const cy = (p1[1] + p2[1]) / 2;
          const rx = Math.abs(p2[0] - p1[0]) / 2 || 1;
          const ry = Math.abs(p2[1] - p1[1]) / 2 || 1;
          const a0 = Math.atan2((s[1] - cy) / ry, (s[0] - cx) / rx);
          const a1 = Math.atan2((e[1] - cy) / ry, (e[0] - cx) / rx);
          const cw = esc === 5 || esc === 6;
          let da = a1 - a0;
          if (cw) while (da <= 0) da += 2 * Math.PI;
          else while (da >= 0) da -= 2 * Math.PI;
          ellArc(cx, cy, rx, ry, a0, da, esc === 3 || esc === 5);
        }
      } else if (esc === 7 || esc === 8) {
        // ellipticalQuadrantX/Y: một phần tư elip tới điểm, bắt đầu theo trục X/Y, luân phiên.
        let xFirst = esc === 7;
        for (let k = 0; k < n; k++) {
          const p = next();
          if (!p) return null;
          if (!cur) {
            moveTo(p);
            continue;
          }
          const [x0, y0] = cur as [number, number];
          const K = 0.5522847498;
          if (xFirst) cubic([x0 + (p[0] - x0) * K, y0], [p[0], p[1] - (p[1] - y0) * K], p);
          else cubic([x0, y0 + (p[1] - y0) * K], [p[0] - (p[0] - x0) * K, p[1]], p);
          xFirst = !xFirst;
        }
      } else if (esc === 9) {
        // Bézier bậc hai → bậc ba.
        for (let k = 0; k + 2 <= n; k += 2) {
          const c = next();
          const p = next();
          if (!c || !p) return null;
          const p0: [number, number] = cur ?? c;
          cubic([p0[0] + (2 / 3) * (c[0] - p0[0]), p0[1] + (2 / 3) * (c[1] - p0[1])], [p[0] + (2 / 3) * (c[0] - p[0]), p[1] + (2 / 3) * (c[1] - p[1])], p);
        }
      } else return null;
    } else return null;
  }
  if (failed || out.length < 2) return null;
  // Khung: geo* nếu hợp lệ (LibreOffice ghi 0,0,0,0 → khung bao đường dẫn).
  let [l, t, r, b] = g.geo && g.geo[2] > g.geo[0] && g.geo[3] > g.geo[1] ? g.geo : [Infinity, Infinity, -Infinity, -Infinity];
  if (!(r > l)) {
    for (const p of out) {
      if (p.close) continue;
      l = Math.min(l, p.x);
      r = Math.max(r, p.x);
      t = Math.min(t, p.y);
      b = Math.max(b, p.y);
    }
  }
  const W = r - l;
  const H = b - t;
  if (!(W > 0 || H > 0) || !Number.isFinite(W) || !Number.isFinite(H)) return null;
  const nx = (x: number) => (W > 0 ? (x - l) / W : 0.5);
  const ny = (y: number) => (H > 0 ? (y - t) / H : 0.5);
  const res = out.map((p) => (p.close ? p : { ...p, x: nx(p.x), y: ny(p.y), ...(p.c ? { c: [nx(p.c[0]), ny(p.c[1]), nx(p.c[2]), ny(p.c[3])] as [number, number, number, number] } : {}) }));
  // Hợp lý: mọi điểm (kể cả điểm điều khiển) trong [-1, 2] theo khung.
  const ok = (v: number) => Number.isFinite(v) && v >= -1 && v <= 2;
  if (res.some((p) => !p.close && (!ok(p.x) || !ok(p.y) || (p.c && !p.c.every(ok))))) return null;
  // Hình LibreOffice không nhận dạng được: đường viền tự cắt → coi là méo (bộ gọi vẽ chữ nhật).
  if (loSat && selfIntersects(res)) return null;
  if (!res[0].move) res[0] = { ...res[0], move: true };
  return res;
}

/** Có cặp cạnh không kề nhau của cùng một đường con cắt nhau (đường cong làm phẳng 8 đoạn). Quá nhiều cạnh → coi như cắt. */
export function selfIntersects(path: PathPt[]): boolean {
  const subs: [number, number][][] = [];
  let cur: [number, number][] | null = null;
  let last: [number, number] | null = null;
  for (const p of path) {
    if (p.close) {
      if (cur && cur.length > 2) cur.push(cur[0]);
      cur = null;
      continue;
    }
    if (p.move || !cur) {
      cur = [[p.x, p.y]];
      subs.push(cur);
    } else if (p.c && last) {
      const [x0, y0] = last;
      for (let k = 1; k <= 8; k++) {
        const t = k / 8;
        const u = 1 - t;
        cur.push([u * u * u * x0 + 3 * u * u * t * p.c[0] + 3 * u * t * t * p.c[2] + t * t * t * p.x, u * u * u * y0 + 3 * u * u * t * p.c[1] + 3 * u * t * t * p.c[3] + t * t * t * p.y]);
      }
    } else cur.push([p.x, p.y]);
    last = [p.x, p.y];
  }
  const total = subs.reduce((n, s) => n + s.length, 0);
  if (total > 3000) return true;
  const EPS = 1e-9;
  const cross = (ax: number, ay: number, bx: number, by: number, cx: number, cy: number) => (bx - ax) * (cy - ay) - (by - ay) * (cx - ax);
  for (const s of subs) {
    const n = s.length - 1;
    const closed = n > 2 && s[0][0] === s[n][0] && s[0][1] === s[n][1];
    for (let i = 0; i < n; i++) {
      for (let j = i + 2; j < n; j++) {
        if (closed && i === 0 && j === n - 1) continue; // kề nhau qua điểm đầu
        const [a, b, c, d] = [s[i], s[i + 1], s[j], s[j + 1]];
        const d1 = cross(c[0], c[1], d[0], d[1], a[0], a[1]);
        const d2 = cross(c[0], c[1], d[0], d[1], b[0], b[1]);
        const d3 = cross(a[0], a[1], b[0], b[1], c[0], c[1]);
        const d4 = cross(a[0], a[1], b[0], b[1], d[0], d[1]);
        if (((d1 > EPS && d2 < -EPS) || (d1 < -EPS && d2 > EPS)) && ((d3 > EPS && d4 < -EPS) || (d3 < -EPS && d4 > EPS))) return true;
      }
    }
  }
  return false;
}

/**
 * Dấu vân tay cấu trúc của hình tùy biến LibreOffice (bỏ hằng số — kích thước khung khác nhau giữa các hình): phép toán + cờ +
 * tham chiếu công thức/giá trị đặc biệt của từng công thức, số đỉnh và đỉnh nào trỏ công thức, mảng lệnh đoạn. FNV-1a 32 bit ×2.
 */
export function geomFingerprint(g: { vertices: Uint8Array; segments: Uint8Array; guides?: Uint8Array }): string | null {
  const va = msoArray(g.vertices);
  const sa = msoArray(g.segments);
  const ga = g.guides ? msoArray(g.guides) : null;
  if (!va || !sa || (g.guides && (!ga || ga.size !== 8))) return null;
  let h1 = 0x811c9dc5;
  let h2 = 0x01000193 ^ 0x5bd1e995;
  const mix = (v: number) => {
    for (let k = 0; k < 4; k++) {
      const b = (v >>> (k * 8)) & 0xff;
      h1 = Math.imul(h1 ^ b, 0x01000193) >>> 0;
      h2 = Math.imul(h2 ^ b, 0x5bd1e995) >>> 0;
    }
  };
  mix(va.n);
  mix(va.size);
  for (let i = 0; i < va.n; i++) {
    for (let k = 0; k < 2; k++) {
      const raw = va.size === 8 ? va.dv.getUint32(6 + i * 8 + k * 4, true) : va.dv.getUint16(6 + i * 4 + k * 2, true);
      const ref = va.size === 8 ? (raw >>> 0 >= 0x80000000 && raw >>> 0 <= 0x800003ff ? raw & 0x3ff : -1) : (raw & 0xfc00) === 0x8000 ? raw & 0x3ff : -1;
      // Hằng 0 không phụ thuộc cỡ khung (phân biệt hình lật nhau); hằng khác = cỡ khung.
      mix(ref >= 0 ? ref : raw === 0 ? -2 : -1);
    }
  }
  mix(sa.n);
  for (let i = 0; i < sa.n; i++) mix(sa.dv.getUint16(6 + i * sa.size, true));
  mix(ga ? ga.n : 0);
  for (let i = 0; ga && i < ga.n; i++) {
    const q = 6 + i * 8;
    const flags = ga.dv.getUint16(q, true);
    mix(flags);
    for (let k = 0; k < 3; k++) {
      const raw = ga.dv.getUint16(q + 2 + k * 2, true);
      const c = (raw << 16) >> 16;
      // Hằng nhỏ (góc theo độ, hệ số 1, 2, 3…) là một phần của hình; hằng lớn là cỡ khung.
      mix(flags & (0x2000 << k) ? raw : Math.abs(c) <= 360 ? 0x10000 + c : 0xffff);
    }
  }
  return h1.toString(16).padStart(8, "0") + h2.toString(16).padStart(8, "0");
}
