/**
 * Chuyển ảnh vector Windows (EMF / WMF) sang SVG để Chromium vẽ được trong trang soạn, PDF và bản in.
 * Hỗ trợ: đường gấp khúc/đa giác (32 và 16 bit, nhiều đa giác), đường cong Bézier, hình chữ nhật (bo góc), ellipse,
 * MoveTo/LineTo, đường dẫn (BeginPath…FillPath/StrokePath), bút/cọ (đặc, rỗng), chữ (ExtTextOutW/TextOut), ảnh
 * điểm (BitBlt, StretchDIBits, SetDIBitsToDevice, StretchDIB) → BMP nhúng, biến đổi (window/viewport, world transform),
 * SaveDC/RestoreDC. Bản ghi EMF+ trong GDI comment bị bỏ qua (tệp "dual" vẫn có bản ghi GDI dự phòng).
 * Ngân sách: kích thước vào, số bản ghi, số phần tử ra, thời gian — vượt ngân sách → null (người gọi hiện ô thay thế).
 */

export interface VectorBudget {
  maxBytes: number;
  maxRecords: number;
  maxElements: number;
  maxMs: number;
  /** Tổng số điểm (mọi đường/đa giác) tối đa. */
  maxPoints?: number;
  /** Độ dài SVG kết quả tối đa (ký tự). */
  maxSvgChars?: number;
  /** Hạn chót tuyệt đối (Date.now()) dùng chung cho cả tài liệu. */
  deadline?: number;
}
export const DEFAULT_VECTOR_BUDGET: VectorBudget = { maxBytes: 12 * 1024 * 1024, maxRecords: 200_000, maxElements: 40_000, maxMs: 1500, maxPoints: 400_000, maxSvgChars: 4_000_000 };
/** Ảnh điểm nhúng trong EMF/WMF: cạnh và số điểm ảnh tối đa. */
const MAX_DIB_SIDE = 8192;
const MAX_DIB_PIXELS = 16_000_000;

export interface VectorResult {
  svg: string;
  width: number;
  height: number;
  /** Số bản ghi vẽ không hỗ trợ (bỏ qua). */
  skipped: number;
}

type Pt = [number, number];
interface Pen {
  color: string;
  width: number;
  none: boolean;
}
interface Brush {
  color: string;
  none: boolean;
}
interface Font {
  height: number;
  weight: number;
  italic: boolean;
  underline: boolean;
  face: string;
  escapement: number;
}
type Obj = { k: "pen"; v: Pen } | { k: "brush"; v: Brush } | { k: "font"; v: Font } | { k: "other" };
interface DC {
  pen: Pen;
  brush: Brush;
  font: Font;
  textColor: string;
  textAlign: number;
  fillRule: "evenodd" | "nonzero";
  winOrg: Pt;
  winExt: Pt;
  vpOrg: Pt;
  vpExt: Pt;
  mapMode: number;
  xf: [number, number, number, number, number, number];
  cur: Pt;
}

const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const colorref = (v: number) => `#${(v & 0xff).toString(16).padStart(2, "0")}${((v >> 8) & 0xff).toString(16).padStart(2, "0")}${((v >> 16) & 0xff).toString(16).padStart(2, "0")}`;
const n2 = (v: number) => (Number.isFinite(v) ? Math.round(v * 100) / 100 : 0);

function b64ToBytes(s: string): Uint8Array {
  const bin = atob(s.replace(/\s/g, ""));
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

function b64(bytes: Uint8Array): string {
  let s = "";
  for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(s);
}

/** DIB (BITMAPINFO + bits) → tệp BMP (data URI). */
export function dibToBmp(info: Uint8Array, bits: Uint8Array): string | null {
  if (info.length < 12 || bits.length === 0 || info.length + bits.length > 16 * 1024 * 1024) return null;
  const iv = new DataView(info.buffer, info.byteOffset, info.byteLength);
  const hs = iv.getUint32(0, true);
  if (hs !== 12 && (hs < 40 || info.length < 16)) return null;
  const w = hs === 12 ? iv.getUint16(4, true) : iv.getInt32(4, true);
  const h = Math.abs(hs === 12 ? iv.getUint16(6, true) : iv.getInt32(8, true));
  if (!(w > 0 && h > 0) || w > MAX_DIB_SIDE || h > MAX_DIB_SIDE || w * h > MAX_DIB_PIXELS) return null;
  const out = new Uint8Array(14 + info.length + bits.length);
  const dv = new DataView(out.buffer);
  out[0] = 0x42;
  out[1] = 0x4d;
  dv.setUint32(2, out.length, true);
  dv.setUint32(10, 14 + info.length, true);
  out.set(info, 14);
  out.set(bits, 14 + info.length);
  return `data:image/bmp;base64,${b64(out)}`;
}

const DEFAULT_FONT: Font = { height: -12, weight: 400, italic: false, underline: false, face: "Arial", escapement: 0 };

class Painter {
  els: string[] = [];
  skipped = 0;
  dc: DC;
  stack: DC[] = [];
  path: string | null = null;
  /** Vượt ngân sách điểm/độ dài/thời gian → hủy cả ảnh. */
  over = false;
  points = 0;
  chars = 0;
  readonly deadline: number;
  constructor(private budget: VectorBudget) {
    this.deadline = Math.min(budget.deadline ?? Infinity, Date.now() + budget.maxMs);
    this.dc = {
      pen: { color: "#000000", width: 1, none: false },
      brush: { color: "#ffffff", none: false },
      font: { ...DEFAULT_FONT },
      textColor: "#000000",
      textAlign: 0,
      fillRule: "evenodd",
      winOrg: [0, 0],
      winExt: [1, 1],
      vpOrg: [0, 0],
      vpExt: [1, 1],
      mapMode: 1,
      xf: [1, 0, 0, 1, 0, 0],
      cur: [0, 0],
    };
  }
  full(): boolean {
    return this.over || this.els.length >= this.budget.maxElements;
  }
  timeUp(): boolean {
    if (Date.now() > this.deadline) this.over = true;
    return this.over;
  }
  /** Ghi nhận n điểm sắp đọc; false (và hủy) nếu vượt ngân sách điểm. */
  takePoints(n: number): boolean {
    this.points += n;
    if (this.points > (this.budget.maxPoints ?? 400_000)) this.over = true;
    return !this.over;
  }
  save() {
    this.stack.push({ ...this.dc, xf: [...this.dc.xf] as DC["xf"] });
  }
  restore(rel: number) {
    const n = rel < 0 ? -rel : this.stack.length - rel;
    for (let i = 1; i < n && this.stack.length; i++) this.stack.pop();
    const d = this.stack.pop();
    if (d) this.dc = d;
  }
  /** Tỉ lệ page → device. */
  scale(): Pt {
    const d = this.dc;
    if (d.mapMode !== 7 && d.mapMode !== 8) return [1, 1];
    return [d.winExt[0] ? d.vpExt[0] / d.winExt[0] : 1, d.winExt[1] ? d.vpExt[1] / d.winExt[1] : 1];
  }
  tp(p: Pt): Pt {
    const [a, b, c, dd, e, f] = this.dc.xf;
    const wx = p[0] * a + p[1] * c + e;
    const wy = p[0] * b + p[1] * dd + f;
    const d = this.dc;
    if (d.mapMode !== 7 && d.mapMode !== 8) return [wx - d.winOrg[0] + d.vpOrg[0], wy - d.winOrg[1] + d.vpOrg[1]];
    const [sx, sy] = this.scale();
    return [(wx - d.winOrg[0]) * sx + d.vpOrg[0], (wy - d.winOrg[1]) * sy + d.vpOrg[1]];
  }
  len(v: number): number {
    const [sx, sy] = this.scale();
    const [a, b, c, d] = this.dc.xf;
    return Math.abs(v) * Math.sqrt(Math.abs((a * d - b * c) * sx * sy)) || Math.abs(v);
  }
  stroke(): string {
    const p = this.dc.pen;
    return p.none ? 'stroke="none"' : `stroke="${p.color}" stroke-width="${n2(Math.max(0.5, this.len(p.width || 1)))}" stroke-linejoin="round" stroke-linecap="round"`;
  }
  fill(): string {
    const b = this.dc.brush;
    return b.none ? 'fill="none"' : `fill="${b.color}" fill-rule="${this.dc.fillRule}"`;
  }
  pts(ps: Pt[]): string {
    return ps.map((p) => this.tp(p).map(n2).join(",")).join(" ");
  }
  add(el: string) {
    if (this.full()) return;
    this.chars += el.length;
    if (this.chars > (this.budget.maxSvgChars ?? 4_000_000)) {
      this.over = true;
      return;
    }
    this.els.push(el);
  }
  poly(ps: Pt[], closed: boolean) {
    if (ps.length < 2) return;
    if (this.path !== null) {
      this.path += `M${this.pts([ps[0]])}L${this.pts(ps.slice(1))}${closed ? "Z" : ""}`;
      return;
    }
    this.add(closed ? `<polygon points="${this.pts(ps)}" ${this.fill()} ${this.stroke()}/>` : `<polyline points="${this.pts(ps)}" fill="none" ${this.stroke()}/>`);
  }
  polyPoly(polys: Pt[][], closed: boolean) {
    if (!closed) return polys.forEach((p) => this.poly(p, false));
    const d = polys.filter((p) => p.length > 1).map((p) => `M${this.pts([p[0]])}L${this.pts(p.slice(1))}Z`).join("");
    if (this.path !== null) this.path += d;
    else if (d) this.add(`<path d="${d}" ${this.fill()} ${this.stroke()}/>`);
  }
  bezier(ps: Pt[], to: boolean) {
    const start = to ? this.dc.cur : ps[0];
    const rest = to ? ps : ps.slice(1);
    let d = `M${this.pts([start])}`;
    for (let i = 0; i + 2 < rest.length; i += 3) d += `C${this.pts(rest.slice(i, i + 3))}`;
    if (rest.length) this.dc.cur = rest[rest.length - 1];
    if (this.path !== null) this.path += to ? d.replace(/^M[^C]*/, "") : d;
    else this.add(`<path d="${d}" fill="none" ${this.stroke()}/>`);
  }
  lineTo(p: Pt) {
    if (this.path !== null) this.path += `${this.path ? "" : `M${this.pts([this.dc.cur])}`}L${this.pts([p])}`;
    else this.add(`<polyline points="${this.pts([this.dc.cur, p])}" fill="none" ${this.stroke()}/>`);
    this.dc.cur = p;
  }
  moveTo(p: Pt) {
    this.dc.cur = p;
    if (this.path !== null) this.path += `M${this.pts([p])}`;
  }
  rect(l: number, t: number, r: number, b: number, rx = 0, ry = 0) {
    const a = this.tp([l, t]);
    const c = this.tp([r, b]);
    const x = Math.min(a[0], c[0]);
    const y = Math.min(a[1], c[1]);
    const w = Math.abs(c[0] - a[0]);
    const h = Math.abs(c[1] - a[1]);
    if (this.path !== null) {
      this.path += `M${n2(x)},${n2(y)}h${n2(w)}v${n2(h)}h${n2(-w)}Z`;
      return;
    }
    this.add(`<rect x="${n2(x)}" y="${n2(y)}" width="${n2(w)}" height="${n2(h)}"${rx ? ` rx="${n2(this.len(rx) / 2)}" ry="${n2(this.len(ry) / 2)}"` : ""} ${this.fill()} ${this.stroke()}/>`);
  }
  ellipse(l: number, t: number, r: number, b: number) {
    const a = this.tp([l, t]);
    const c = this.tp([r, b]);
    this.add(`<ellipse cx="${n2((a[0] + c[0]) / 2)}" cy="${n2((a[1] + c[1]) / 2)}" rx="${n2(Math.abs(c[0] - a[0]) / 2)}" ry="${n2(Math.abs(c[1] - a[1]) / 2)}" ${this.fill()} ${this.stroke()}/>`);
  }
  endPath(mode: "fill" | "stroke" | "both") {
    const d = this.path;
    this.path = null;
    if (!d) return;
    const f = mode === "stroke" ? 'fill="none"' : this.fill();
    const s = mode === "fill" ? 'stroke="none"' : this.stroke();
    this.add(`<path d="${d}" ${f} ${s}/>`);
  }
  text(p: Pt, str: string, dxs?: number[]) {
    const t = str.replace(/[\u0000-\u001f]/g, "");
    if (!t.trim()) return;
    const f = this.dc.font;
    const size = Math.max(1, this.len(Math.abs(f.height) || 12) * (f.height > 0 ? 0.8 : 1));
    const al = this.dc.textAlign;
    const anchor = (al & 6) === 6 ? "middle" : (al & 6) === 2 ? "end" : "start";
    const base = (al & 24) === 24 ? "alphabetic" : (al & 24) === 8 ? "text-after-edge" : "text-before-edge";
    const at = this.tp(p);
    let pos = "";
    if (dxs && dxs.length === [...t].length && anchor === "start") {
      // Vị trí từng ký tự theo mảng dx (giữ khoảng cách như bản gốc).
      let x = at[0];
      const xs: string[] = [];
      for (const d of dxs) {
        xs.push(String(n2(x)));
        x += this.len(d);
      }
      pos = ` x="${xs.join(" ")}"`;
    } else pos = ` x="${n2(at[0])}"`;
    const rot = f.escapement ? ` transform="rotate(${n2(-f.escapement / 10)} ${n2(at[0])} ${n2(at[1])})"` : "";
    this.add(
      `<text${pos} y="${n2(at[1])}" font-family="${esc(f.face || "Arial")}, sans-serif" font-size="${n2(size)}"${f.weight >= 600 ? ' font-weight="bold"' : ""}${f.italic ? ' font-style="italic"' : ""}${f.underline ? ' text-decoration="underline"' : ""} fill="${this.dc.textColor}" text-anchor="${anchor}" dominant-baseline="${base}" xml:space="preserve"${rot}>${esc(t)}</text>`,
    );
  }
  image(x: number, y: number, w: number, h: number, uri: string | null) {
    if (!uri) {
      this.skipped++;
      return;
    }
    const a = this.tp([x, y]);
    const c = this.tp([x + w, y + h]);
    const fx = c[0] < a[0];
    const fy = c[1] < a[1];
    const X = Math.min(a[0], c[0]);
    const Y = Math.min(a[1], c[1]);
    const W = Math.abs(c[0] - a[0]);
    const H = Math.abs(c[1] - a[1]);
    const tr = fx || fy ? ` transform="translate(${n2(fx ? 2 * X + W : 0)} ${n2(fy ? 2 * Y + H : 0)}) scale(${fx ? -1 : 1} ${fy ? -1 : 1})"` : "";
    this.add(`<image x="${n2(X)}" y="${n2(Y)}" width="${n2(W)}" height="${n2(H)}" preserveAspectRatio="none" href="${uri}"${tr}/>`);
  }
  fillRect(x: number, y: number, w: number, h: number) {
    const a = this.tp([x, y]);
    const c = this.tp([x + w, y + h]);
    if (this.dc.brush.none) return;
    this.add(`<rect x="${n2(Math.min(a[0], c[0]))}" y="${n2(Math.min(a[1], c[1]))}" width="${n2(Math.abs(c[0] - a[0]))}" height="${n2(Math.abs(c[1] - a[1]))}" fill="${this.dc.brush.color}"/>`);
  }
}

const STOCK = (idx: number): Obj | null => {
  const brushes = ["#ffffff", "#c0c0c0", "#808080", "#404040", "#000000"];
  if (idx <= 4) return { k: "brush", v: { color: brushes[idx], none: false } };
  if (idx === 5) return { k: "brush", v: { color: "#000", none: true } };
  if (idx === 6) return { k: "pen", v: { color: "#ffffff", width: 1, none: false } };
  if (idx === 7) return { k: "pen", v: { color: "#000000", width: 1, none: false } };
  if (idx === 8) return { k: "pen", v: { color: "#000", width: 1, none: true } };
  if (idx >= 10 && idx <= 17) return { k: "font", v: { ...DEFAULT_FONT } };
  if (idx === 18) return { k: "brush", v: { color: "#ffffff", none: false } };
  if (idx === 19) return { k: "pen", v: { color: "#000000", width: 1, none: false } };
  return null;
};

function select(p: Painter, o: Obj | null | undefined) {
  if (!o) return;
  if (o.k === "pen") p.dc.pen = o.v;
  else if (o.k === "brush") p.dc.brush = o.v;
  else if (o.k === "font") p.dc.font = o.v;
}

function wrap(p: Painter, x: number, y: number, w: number, h: number): VectorResult | null {
  if (p.over || p.timeUp()) return null;
  if (!(w > 0 && h > 0) || w > 1e7 || h > 1e7) return null;
  if (!p.els.length) return null;
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="${n2(x)} ${n2(y)} ${n2(w)} ${n2(h)}" width="${n2(w)}" height="${n2(h)}" preserveAspectRatio="none" overflow="hidden">${p.els.join("")}</svg>`;
  return { svg, width: w, height: h, skipped: p.skipped };
}

/* ------------------------------------- EMF ------------------------------------- */

export function emfToSvg(bytes: Uint8Array, budget: VectorBudget = DEFAULT_VECTOR_BUDGET): VectorResult | null {
  if (bytes.length < 88 || bytes.length > budget.maxBytes) return null;
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (dv.getUint32(0, true) !== 1 || dv.getUint32(40, true) !== 0x464d4520) return null;
  const p = new Painter(budget);
  const objs = new Map<number, Obj>();
  const bl = dv.getInt32(8, true);
  const bt = dv.getInt32(12, true);
  const br = dv.getInt32(16, true);
  const bb = dv.getInt32(20, true);
  const i32 = (o: number) => dv.getInt32(o, true);
  const u32 = (o: number) => dv.getUint32(o, true);
  const pts32 = (o: number, n: number): Pt[] => (p.takePoints(n) ? Array.from({ length: n }, (_, k) => [i32(o + k * 8), i32(o + k * 8 + 4)] as Pt) : []);
  const pts16 = (o: number, n: number): Pt[] => (p.takePoints(n) ? Array.from({ length: n }, (_, k) => [dv.getInt16(o + k * 4, true), dv.getInt16(o + k * 4 + 2, true)] as Pt) : []);
  let off = 0;
  let recs = 0;
  while (off + 8 <= bytes.length) {
    const type = u32(off);
    const size = u32(off + 4);
    if (size < 8 || size % 4 || off + size > bytes.length) break;
    if (++recs > budget.maxRecords || ((recs & 15) === 0 && p.timeUp()) || p.over) return null;
    if (p.full()) break;
    const o = off;
    const need = (n: number) => size >= n;
    try {
      switch (type) {
        case 14: // EOF
          off = bytes.length;
          continue;
        case 2:
        case 3:
        case 4:
        case 5:
        case 6: {
          const n = u32(o + 24);
          if (!need(28 + n * 8)) break;
          const ps = pts32(o + 28, n);
          if (type === 2) p.bezier(ps, false);
          else if (type === 5) p.bezier(ps, true);
          else if (type === 6) {
            for (const q of ps) p.lineTo(q);
          } else p.poly(ps, type === 3);
          break;
        }
        case 85:
        case 86:
        case 87:
        case 88:
        case 89: {
          const n = u32(o + 24);
          if (!need(28 + n * 4)) break;
          const ps = pts16(o + 28, n);
          if (type === 85) p.bezier(ps, false);
          else if (type === 88) p.bezier(ps, true);
          else if (type === 89) {
            for (const q of ps) p.lineTo(q);
          } else p.poly(ps, type === 86);
          break;
        }
        case 7:
        case 8:
        case 90:
        case 91: {
          const np = u32(o + 24);
          const total = u32(o + 28);
          const wide = type === 7 || type === 8;
          const cOff = o + 32;
          const ptOff = cOff + np * 4;
          if (!need(32 + np * 4 + total * (wide ? 8 : 4)) || np > 100000) break;
          const all = wide ? pts32(ptOff, total) : pts16(ptOff, total);
          const polys: Pt[][] = [];
          let k = 0;
          for (let i = 0; i < np; i++) {
            const c = u32(cOff + i * 4);
            polys.push(all.slice(k, k + c));
            k += c;
          }
          p.polyPoly(polys, type === 8 || type === 91);
          break;
        }
        case 9:
          p.dc.winExt = [i32(o + 8), i32(o + 12)];
          break;
        case 10:
          p.dc.winOrg = [i32(o + 8), i32(o + 12)];
          break;
        case 11:
          p.dc.vpExt = [i32(o + 8), i32(o + 12)];
          break;
        case 12:
          p.dc.vpOrg = [i32(o + 8), i32(o + 12)];
          break;
        case 17:
          p.dc.mapMode = u32(o + 8);
          break;
        case 19:
          p.dc.fillRule = u32(o + 8) === 2 ? "nonzero" : "evenodd";
          break;
        case 22:
          p.dc.textAlign = u32(o + 8);
          break;
        case 24:
          p.dc.textColor = colorref(u32(o + 8));
          break;
        case 27:
          p.moveTo([i32(o + 8), i32(o + 12)]);
          break;
        case 54:
          p.lineTo([i32(o + 8), i32(o + 12)]);
          break;
        case 33:
          p.save();
          break;
        case 34:
          p.restore(i32(o + 8));
          break;
        case 35:
        case 36: {
          const m = [0, 1, 2, 3, 4, 5].map((k) => dv.getFloat32(o + 8 + k * 4, true)) as DC["xf"];
          const mode = type === 35 ? 4 : u32(o + 32);
          const [a, b, c, d, e, f] = p.dc.xf;
          if (mode === 1) p.dc.xf = [1, 0, 0, 1, 0, 0];
          else if (mode === 4) p.dc.xf = m;
          else if (mode === 2)
            // m × cur
            p.dc.xf = [m[0] * a + m[1] * c, m[0] * b + m[1] * d, m[2] * a + m[3] * c, m[2] * b + m[3] * d, m[4] * a + m[5] * c + e, m[4] * b + m[5] * d + f];
          else if (mode === 3) p.dc.xf = [a * m[0] + b * m[2], a * m[1] + b * m[3], c * m[0] + d * m[2], c * m[1] + d * m[3], e * m[0] + f * m[2] + m[4], e * m[1] + f * m[3] + m[5]];
          if (!p.dc.xf.every(Number.isFinite)) p.dc.xf = [1, 0, 0, 1, 0, 0];
          break;
        }
        case 37: {
          const h = u32(o + 8);
          select(p, h & 0x80000000 ? STOCK(h & 0x7fffffff) : objs.get(h));
          break;
        }
        case 38: {
          const style = u32(o + 12);
          objs.set(u32(o + 8), { k: "pen", v: { none: (style & 0xf) === 5, width: i32(o + 16), color: colorref(u32(o + 24)) } });
          break;
        }
        case 95: {
          const style = u32(o + 28);
          objs.set(u32(o + 8), { k: "pen", v: { none: (style & 0xf) === 5, width: u32(o + 32), color: colorref(u32(o + 40)) } });
          break;
        }
        case 39: {
          const style = u32(o + 12);
          objs.set(u32(o + 8), { k: "brush", v: { none: style === 1, color: colorref(u32(o + 16)) } });
          break;
        }
        case 82: {
          let face = "";
          for (let k = 0; k < 32 && need(o + 40 + k * 2 + 2 - o); k++) {
            const ch = dv.getUint16(o + 40 + k * 2, true);
            if (!ch) break;
            face += String.fromCharCode(ch);
          }
          objs.set(u32(o + 8), { k: "font", v: { height: i32(o + 12), escapement: i32(o + 20), weight: i32(o + 28), italic: bytes[o + 32] !== 0, underline: bytes[o + 33] !== 0, face } });
          break;
        }
        case 40:
          objs.delete(u32(o + 8));
          break;
        case 42:
          p.ellipse(i32(o + 8), i32(o + 12), i32(o + 16), i32(o + 20));
          break;
        case 43:
          p.rect(i32(o + 8), i32(o + 12), i32(o + 16), i32(o + 20));
          break;
        case 44:
          p.rect(i32(o + 8), i32(o + 12), i32(o + 16), i32(o + 20), i32(o + 24), i32(o + 28));
          break;
        case 59:
          p.path = "";
          break;
        case 60:
          break;
        case 61:
          if (p.path !== null) p.path += "Z";
          break;
        case 62:
          p.endPath("fill");
          break;
        case 63:
          p.endPath("both");
          break;
        case 64:
          p.endPath("stroke");
          break;
        case 83:
        case 84: {
          const ref: Pt = [i32(o + 36), i32(o + 40)];
          const n = u32(o + 44);
          const so = u32(o + 48);
          const dxo = u32(o + 68);
          if (n > 10000 || so + n * (type === 84 ? 2 : 1) > size) break;
          let s = "";
          if (type === 84) for (let k = 0; k < n; k++) s += String.fromCharCode(dv.getUint16(o + so + k * 2, true));
          else s = new TextDecoder("windows-1252").decode(bytes.subarray(o + so, o + so + n));
          const dxs = dxo && dxo + n * 4 <= size ? Array.from({ length: n }, (_, k) => i32(o + dxo + k * 4)) : undefined;
          p.text(ref, s, dxs);
          break;
        }
        case 76: {
          // BitBlt: ảnh nguồn hoặc tô mẫu (không ảnh).
          const x = i32(o + 24);
          const y = i32(o + 28);
          const w = i32(o + 32);
          const h = i32(o + 36);
          const offBmi = u32(o + 84);
          const cbBmi = u32(o + 88);
          const offBits = u32(o + 92);
          const cbBits = u32(o + 96);
          if (!cbBmi) p.fillRect(x, y, w, h);
          else if (offBmi + cbBmi <= size && offBits + cbBits <= size) p.image(x, y, w, h, dibToBmp(bytes.subarray(o + offBmi, o + offBmi + cbBmi), bytes.subarray(o + offBits, o + offBits + cbBits)));
          else p.skipped++;
          break;
        }
        case 81: {
          const offBmi = u32(o + 48);
          const cbBmi = u32(o + 52);
          const offBits = u32(o + 56);
          const cbBits = u32(o + 60);
          if (offBmi + cbBmi <= size && offBits + cbBits <= size && cbBmi) p.image(i32(o + 24), i32(o + 28), i32(o + 72), i32(o + 76), dibToBmp(bytes.subarray(o + offBmi, o + offBmi + cbBmi), bytes.subarray(o + offBits, o + offBits + cbBits)));
          else p.skipped++;
          break;
        }
        case 80: {
          // SetDIBitsToDevice: xDest, yDest, xSrc, ySrc, cxSrc, cySrc, offBmi, cbBmi, offBits, cbBits.
          const offBmi = u32(o + 48);
          const cbBmi = u32(o + 52);
          const offBits = u32(o + 56);
          const cbBits = u32(o + 60);
          if (offBmi + cbBmi <= size && offBits + cbBits <= size && cbBmi) p.image(i32(o + 24), i32(o + 28), i32(o + 40), i32(o + 44), dibToBmp(bytes.subarray(o + offBmi, o + offBmi + cbBmi), bytes.subarray(o + offBits, o + offBits + cbBits)));
          else p.skipped++;
          break;
        }
        case 1:
        case 18:
        case 25:
        case 70:
        case 30:
        case 26:
        case 75:
        case 67:
        case 68:
        case 98:
        case 115:
        case 16:
        case 20:
        case 21:
        case 58:
        case 120:
          break; // bản ghi trạng thái/không vẽ
        default:
          p.skipped++;
      }
    } catch {
      p.skipped++;
    }
    off += size;
  }
  return wrap(p, bl, bt, br - bl || 1, bb - bt || 1);
}

/* ------------------------------------- WMF ------------------------------------- */

export function wmfToSvg(bytes: Uint8Array, budget: VectorBudget = DEFAULT_VECTOR_BUDGET): VectorResult | null {
  if (bytes.length < 18 || bytes.length > budget.maxBytes) return null;
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let off = 0;
  let bbox: [number, number, number, number] | null = null;
  if (dv.getUint32(0, true) === 0x9ac6cdd7) {
    bbox = [dv.getInt16(6, true), dv.getInt16(8, true), dv.getInt16(10, true), dv.getInt16(12, true)];
    off = 22;
  }
  const hdrSize = dv.getUint16(off + 2, true);
  if (hdrSize !== 9 || (dv.getUint16(off, true) !== 1 && dv.getUint16(off, true) !== 2)) return null;
  off += 18;
  const p = new Painter(budget);
  // WMF: mặc định MM_TEXT; dùng window org/ext làm khung nhìn (tọa độ logic giữ nguyên).
  const objs: (Obj | null)[] = [];
  const i16 = (o: number) => dv.getInt16(o, true);
  const u16 = (o: number) => dv.getUint16(o, true);
  const u32 = (o: number) => dv.getUint32(o, true);
  let winOrg: Pt | null = null;
  let winExt: Pt | null = null;
  const addObj = (o: Obj) => {
    const i = objs.indexOf(null);
    if (i >= 0) objs[i] = o;
    else objs.push(o);
  };
  const dibAt = (o: number, end: number): string | null => {
    if (o + 40 > end) return null;
    const hs = u32(o);
    if (hs < 12 || o + hs > end) return null;
    const bits = hs === 12 ? u16(o + 10) : u16(o + 14);
    const clr = hs === 12 ? 0 : u32(o + 32);
    const comp = hs === 12 ? 0 : u32(o + 16);
    const pal = bits <= 8 ? (clr || 1 << bits) * (hs === 12 ? 3 : 4) : comp === 3 ? 12 : 0;
    const infoEnd = Math.min(end, o + hs + pal);
    return dibToBmp(bytes.subarray(o, infoEnd), bytes.subarray(infoEnd, end));
  };
  const decode = (b: Uint8Array) => new TextDecoder("windows-1252").decode(b);
  let recs = 0;
  while (off + 6 <= bytes.length) {
    const size = u32(off) * 2;
    const fn = u16(off + 4);
    if (size < 6 || off + size > bytes.length) break;
    if (++recs > budget.maxRecords || ((recs & 15) === 0 && p.timeUp()) || p.over) return null;
    if (p.full()) break;
    const o = off + 6;
    const end = off + size;
    try {
      switch (fn) {
        case 0x0000:
          off = bytes.length;
          continue;
        case 0x020b:
          winOrg = [i16(o + 2), i16(o)];
          break;
        case 0x020c:
          winExt = [i16(o + 2), i16(o)];
          break;
        case 0x0325:
        case 0x0324: {
          const n = i16(o);
          if (n < 0 || o + 2 + n * 4 > end || !p.takePoints(n)) break;
          const ps: Pt[] = Array.from({ length: n }, (_, k) => [i16(o + 2 + k * 4), i16(o + 4 + k * 4)]);
          p.poly(ps, fn === 0x0324);
          break;
        }
        case 0x0538: {
          const np = u16(o);
          // Số đa giác phải nằm trong bản ghi (trước đây đọc tràn ra ngoài bản ghi → rất chậm).
          if (o + 2 + np * 2 > end) break;
          const counts = Array.from({ length: np }, (_, k) => u16(o + 2 + k * 2));
          let q = o + 2 + np * 2;
          const polys: Pt[][] = [];
          for (const c of counts) {
            if (q + c * 4 > end || !p.takePoints(c)) break;
            polys.push(Array.from({ length: c }, (_, k) => [i16(q + k * 4), i16(q + 2 + k * 4)] as Pt));
            q += c * 4;
          }
          p.polyPoly(polys, true);
          break;
        }
        case 0x0418:
          p.ellipse(i16(o + 6), i16(o + 4), i16(o + 2), i16(o));
          break;
        case 0x041b:
          p.rect(i16(o + 6), i16(o + 4), i16(o + 2), i16(o));
          break;
        case 0x061c:
          p.rect(i16(o + 10), i16(o + 8), i16(o + 6), i16(o + 4), i16(o + 2), i16(o));
          break;
        case 0x0214:
          p.moveTo([i16(o + 2), i16(o)]);
          break;
        case 0x0213:
          p.lineTo([i16(o + 2), i16(o)]);
          break;
        case 0x02fa:
          addObj({ k: "pen", v: { none: (u16(o) & 0xf) === 5, width: i16(o + 2), color: colorref(u32(o + 6)) } });
          break;
        case 0x02fc:
          addObj({ k: "brush", v: { none: u16(o) === 1, color: colorref(u32(o + 2)) } });
          break;
        case 0x02fb: {
          let face = "";
          for (let k = 0; k < 32 && o + 18 + k < end; k++) {
            const c = bytes[o + 18 + k];
            if (!c) break;
            face += String.fromCharCode(c);
          }
          addObj({ k: "font", v: { height: i16(o), escapement: i16(o + 4), weight: i16(o + 8), italic: bytes[o + 10] !== 0, underline: bytes[o + 11] !== 0, face } });
          break;
        }
        case 0x00f7: // CREATEPALETTE
        case 0x0142: // DIBCREATEPATTERNBRUSH
        case 0x01f9: // CREATEPATTERNBRUSH
        case 0x06ff: // CREATEREGION
          addObj({ k: "other" });
          break;
        case 0x012d:
          select(p, objs[u16(o)]);
          break;
        case 0x01f0:
          if (u16(o) < objs.length) objs[u16(o)] = null;
          break;
        case 0x0209:
          p.dc.textColor = colorref(u32(o));
          break;
        case 0x012e:
          p.dc.textAlign = u16(o);
          break;
        case 0x0106:
          p.dc.fillRule = u16(o) === 2 ? "nonzero" : "evenodd";
          break;
        case 0x001e:
          p.save();
          break;
        case 0x0127:
          p.restore(i16(o));
          break;
        case 0x0521: {
          const n = i16(o);
          const sb = o + 2 + n + (n & 1);
          if (sb + 4 > end) break;
          p.text([i16(sb + 2), i16(sb)], decode(bytes.subarray(o + 2, o + 2 + n)));
          break;
        }
        case 0x0a32: {
          const y = i16(o);
          const x = i16(o + 2);
          const n = i16(o + 4);
          const opts = u16(o + 6);
          const so = o + 8 + (opts & 0x6 ? 8 : 0);
          if (so + n > end) break;
          const dxo = so + n + (n & 1);
          const dxs = dxo + n * 2 <= end ? Array.from({ length: n }, (_, k) => i16(dxo + k * 2)) : undefined;
          p.text([x, y], decode(bytes.subarray(so, so + n)), dxs);
          break;
        }
        case 0x0f43: // STRETCHDIB: rop(4) usage(2) srcH srcW ySrc xSrc destH destW yDest xDest DIB
          p.image(i16(o + 20), i16(o + 18), i16(o + 16), i16(o + 14), dibAt(o + 22, end));
          break;
        case 0x0b41: // DIBSTRETCHBLT: rop(4) srcH srcW ySrc xSrc destH destW yDest xDest DIB
          p.image(i16(o + 18), i16(o + 16), i16(o + 14), i16(o + 12), size > 6 + 20 + 40 ? dibAt(o + 20, end) : null);
          break;
        case 0x0940: // DIBBITBLT: rop(4) ySrc xSrc height width yDest xDest DIB
          p.image(i16(o + 14), i16(o + 12), i16(o + 10), i16(o + 8), size > 6 + 16 + 40 ? dibAt(o + 16, end) : null);
          break;
        case 0x0103:
        case 0x0201:
        case 0x0102:
        case 0x0104:
        case 0x0107:
        case 0x0108:
        case 0x0626:
        case 0x0416:
        case 0x0415:
        case 0x0220:
        case 0x020d:
        case 0x020e:
        case 0x0211:
        case 0x0212:
        case 0x0234:
        case 0x0035:
        case 0x0037:
          break;
        default:
          p.skipped++;
      }
    } catch {
      p.skipped++;
    }
    off += size;
  }
  if (winOrg && winExt && winExt[0] && winExt[1]) {
    const x = winExt[0] < 0 ? winOrg[0] + winExt[0] : winOrg[0];
    const y = winExt[1] < 0 ? winOrg[1] + winExt[1] : winOrg[1];
    return wrap(p, x, y, Math.abs(winExt[0]), Math.abs(winExt[1]));
  }
  if (bbox) return wrap(p, bbox[0], bbox[1], bbox[2] - bbox[0], bbox[3] - bbox[1]);
  return null;
}

/** Ảnh vector Windows (theo đuôi/kiểu) → data URI SVG, hoặc null (không hỗ trợ/vượt ngân sách). */
export function vectorToSvgUri(bytes: Uint8Array, kind: "emf" | "wmf", budget?: VectorBudget): string | null {
  const r = kind === "emf" ? emfToSvg(bytes, budget) : wmfToSvg(bytes, budget);
  if (!r) return null;
  return `data:image/svg+xml;base64,${b64(new TextEncoder().encode(r.svg))}`;
}

/**
 * Phiên chuyển ảnh vector cho MỘT tài liệu: hạn chót chung cho mọi ảnh (mặc định 4 s) và bộ nhớ đệm theo nội dung
 * (cùng một tệp media được tham chiếu nhiều lần chỉ chuyển một lần). Hết hạn → các ảnh còn lại thành ô thay thế.
 */
export class VectorSession {
  private cache = new Map<string, string | null>();
  readonly deadline: number;
  constructor(totalMs = 4000) {
    this.deadline = Date.now() + totalMs;
  }
  uri(bytes: Uint8Array, kind: "emf" | "wmf"): string | null {
    const key = `${kind}:${bytes.length}:${contentHash(bytes)}`;
    if (this.cache.has(key)) return this.cache.get(key)!;
    const r = Date.now() > this.deadline ? null : vectorToSvgUri(bytes, kind, { ...DEFAULT_VECTOR_BUDGET, deadline: this.deadline });
    this.cache.set(key, r);
    return r;
  }
}

/** Băm nội dung (FNV-1a 32 bit, hai chiều) cho bộ nhớ đệm. */
function contentHash(b: Uint8Array): string {
  let h1 = 0x811c9dc5;
  let h2 = 0x01000193;
  for (let i = 0; i < b.length; i++) {
    h1 = Math.imul(h1 ^ b[i], 0x01000193);
    h2 = Math.imul(h2 ^ b[b.length - 1 - i], 0x811c9dc5);
  }
  return `${(h1 >>> 0).toString(16)}${(h2 >>> 0).toString(16)}`;
}

/** Ô thay thế (SVG) cho ảnh vector không vẽ được. */
export function vectorPlaceholderUri(note = "Ảnh EMF/WMF không hiển thị được"): string {
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 240 80" width="240" height="80"><rect x="0.5" y="0.5" width="239" height="79" fill="#f4f4f2" stroke="#b0b0aa" stroke-dasharray="4 3"/><text x="120" y="45" font-family="Arial, sans-serif" font-size="11" fill="#666" text-anchor="middle">${esc(note)}</text></svg>`;
  return `data:image/svg+xml;base64,${b64(new TextEncoder().encode(svg))}`;
}

/* ------------------------------- chuyển trong Web Worker ------------------------------- */

export type VectorKind = "emf" | "wmf";

/**
 * Một ảnh vector cần chuyển; `key` = khóa bộ nhớ đệm theo nội dung (`vectorKey`, hoặc chính chuỗi data URI của ảnh
 * trong thân). Dữ liệu là `bytes`, hoặc `b64` (base64 — giải mã trong worker, không tốn thời gian luồng chính).
 */
export interface VectorJob {
  key: string;
  kind: VectorKind;
  bytes?: Uint8Array;
  b64?: string;
}

/** Khóa bộ nhớ đệm theo nội dung của một ảnh vector. */
export function vectorKey(bytes: Uint8Array, kind: VectorKind): string {
  return `${kind}:${bytes.length}:${contentHash(bytes)}`;
}

/** Thông điệp luồng chính → worker: một ảnh, kèm hạn chót tuyệt đối (Date.now()). */
export interface VectorRequest {
  id: number;
  kind: VectorKind;
  bytes?: Uint8Array;
  b64?: string;
  deadline: number;
}
/** Thông điệp worker → luồng chính: data URI SVG hoặc null (không vẽ được / vượt ngân sách). */
export interface VectorReply {
  id: number;
  uri: string | null;
}

/** Xử lý một yêu cầu (chạy BÊN TRONG worker): ngân sách như cũ, hạn chót do luồng chính đặt. */
export function handleVectorRequest(req: VectorRequest): VectorReply {
  let uri: string | null = null;
  try {
    const bytes = req.bytes instanceof Uint8Array ? req.bytes : typeof req.b64 === "string" && req.b64.length <= DEFAULT_VECTOR_BUDGET.maxBytes * 1.4 ? b64ToBytes(req.b64) : null;
    if ((req.kind === "emf" || req.kind === "wmf") && bytes && Date.now() <= req.deadline)
      uri = vectorToSvgUri(bytes, req.kind, { ...DEFAULT_VECTOR_BUDGET, deadline: req.deadline });
  } catch {
    uri = null;
  }
  return { id: req.id, uri };
}

/** Tối thiểu của Worker mà bộ chạy cần (thay được bằng bản giả trong test). */
export interface VectorWorkerLike {
  postMessage(m: VectorRequest): void;
  terminate(): void;
  onmessage: ((e: { data: VectorReply }) => void) | null;
  onerror: ((e: unknown) => void) | null;
}

export interface VectorRunOptions {
  /** Hạn chót chung cho cả lô (một tài liệu), ms. Mặc định 4000. */
  totalMs?: number;
  /** Ngân sách mỗi ảnh, ms. Mặc định 1500 (= DEFAULT_VECTOR_BUDGET.maxMs). */
  perImageMs?: number;
  /** Thời gian chờ thêm trước khi hủy cứng worker (ms). Mặc định 300. */
  graceMs?: number;
  /** Tổng dung lượng ảnh vector tối đa của lô. Mặc định 60 MB. */
  maxTotalBytes?: number;
  /** Gọi ngay khi có kết quả của từng ảnh (để thay ảnh dần dần). */
  onResult?: (key: string, uri: string | null) => void;
  /**
   * Ảnh CHƯA ĐƯỢC THỬ vì lô hết hạn chót / hết dung lượng — không phải lỗi của ảnh: người gọi nên chạy lại trong lô
   * sau (không lưu là "hỏng"). Không có hàm này thì ảnh đó thành null như trước.
   */
  onSkip?: (key: string) => void;
}

/** Kết quả hợp lệ của worker: đúng một data URI SVG base64, không ký tự nào khác (chặn chèn thuộc tính). */
export const SVG_DATA_URI = /^data:image\/svg\+xml;base64,[A-Za-z0-9+/]+={0,2}$/;
export function isSvgDataUri(u: unknown): u is string {
  return typeof u === "string" && u.length < 64 * 1024 * 1024 && SVG_DATA_URI.test(u);
}

/**
 * Chuyển một lô ảnh vector trong Web Worker riêng, từng ảnh một. Ảnh nào quá `perImageMs + graceMs`, hoặc cả lô
 * quá `totalMs + graceMs`, thì worker bị `terminate()` (dừng cứng cả vòng lặp bản ghi chạy mãi) và ảnh đó thành
 * null (ô thay thế); ảnh còn lại chạy tiếp trong worker mới nếu lô còn hạn. Ảnh trùng khóa chỉ chuyển một lần.
 */
export async function convertVectorJobs(jobs: VectorJob[], spawn: () => VectorWorkerLike, opts: VectorRunOptions = {}): Promise<Map<string, string | null>> {
  const totalMs = opts.totalMs ?? 4000;
  const perImageMs = opts.perImageMs ?? DEFAULT_VECTOR_BUDGET.maxMs;
  const grace = opts.graceMs ?? 300;
  let bytesLeft = opts.maxTotalBytes ?? 60 * 1024 * 1024;
  const b64Max = DEFAULT_VECTOR_BUDGET.maxBytes * 1.4;
  const docDeadline = Date.now() + totalMs;
  const out = new Map<string, string | null>();
  const done = (key: string, uri: string | null) => {
    out.set(key, uri);
    try {
      opts.onResult?.(key, uri);
    } catch {
      /* lỗi của người nghe không được làm hỏng cả lô */
    }
  };
  const maxTotal = opts.maxTotalBytes ?? 60 * 1024 * 1024;
  const skip = (key: string) => {
    if (!opts.onSkip) return done(key, null);
    out.set(key, null);
    try {
      opts.onSkip(key);
    } catch {
      /* như trên */
    }
  };
  const skipped = new Set<string>();
  let worker: VectorWorkerLike | null = null;
  let spawnFailed = false;
  let id = 0;
  const kill = () => {
    try {
      worker?.terminate();
    } catch {
      /* đã dừng */
    }
    worker = null;
  };
  try {
    for (const job of jobs) {
      if (out.has(job.key) || skipped.has(job.key)) continue;
      const size = job.bytes?.length ?? Math.floor(((job.b64?.length ?? 0) * 3) / 4);
      // Quá lớn tự thân (vượt trần mỗi ảnh / trần cả lô) → hỏng vĩnh viễn, không gửi qua postMessage.
      if (size > maxTotal || size > DEFAULT_VECTOR_BUDGET.maxBytes || (job.b64?.length ?? 0) > b64Max || spawnFailed) {
        done(job.key, null);
        continue;
      }
      const left = docDeadline - Date.now();
      if (bytesLeft - size < 0 || left <= 0) {
        // Lô hết hạn / hết dung lượng: ảnh chưa được thử → để lô sau.
        skipped.add(job.key);
        skip(job.key);
        continue;
      }
      bytesLeft -= size;
      if (!worker) {
        try {
          worker = spawn();
        } catch {
          spawnFailed = true;
          done(job.key, null);
          continue;
        }
      }
      const w: VectorWorkerLike = worker;
      const myId = ++id;
      const res = await new Promise<string | null | "kill">((resolve) => {
        const timer = setTimeout(() => resolve("kill"), Math.min(perImageMs, left) + grace);
        w.onmessage = (e) => {
          if (e.data?.id !== myId) return;
          clearTimeout(timer);
          resolve(isSvgDataUri(e.data.uri) ? e.data.uri : null);
        };
        w.onerror = () => {
          clearTimeout(timer);
          resolve("kill");
        };
        try {
          w.postMessage({ id: myId, kind: job.kind, ...(job.bytes ? { bytes: job.bytes } : { b64: job.b64 ?? "" }), deadline: Math.min(docDeadline, Date.now() + perImageMs) });
        } catch {
          clearTimeout(timer);
          resolve("kill");
        }
      });
      if (res === "kill") {
        kill();
        done(job.key, null);
      } else done(job.key, res);
    }
  } finally {
    kill();
  }
  return out;
}

/**
 * Thay ảnh đang chờ trong HTML hiển thị (đầu/chân trang, chú thích) bằng kết quả: `src="…" data-tk-vkey="KHÓA"`.
 * `lookup` trả undefined khi ảnh còn đang chuyển (giữ nguyên), null khi không vẽ được (ô thay thế).
 */
export function applyVectorResults(html: string, lookup: (key: string) => string | null | undefined): string {
  if (!html.includes("data-tk-vkey")) return html;
  return html.replace(/src="[^"]*" data-tk-vkey="([^"]+)"/g, (m, key: string) => {
    const r = lookup(key);
    if (r === undefined) return m;
    const safeKey = key.replace(/[^A-Za-z0-9:_.\-]/g, "");
    return `src="${isSvgDataUri(r) ? r : vectorPlaceholderUri()}" data-tk-vkey="${safeKey}"`;
  });
}

/** Kích thước tự nhiên (px, 96 dpi) theo khung trong tiêu đề EMF (rclFrame, 0,01 mm) / WMF placeable. */
export function vectorSizePx(bytes: Uint8Array, kind: VectorKind): { width: number; height: number } | null {
  try {
    const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    let w = 0;
    let h = 0;
    if (kind === "emf") {
      if (bytes.length < 40 || dv.getUint32(0, true) !== 1) return null;
      w = ((dv.getInt32(32, true) - dv.getInt32(24, true)) / 2540) * 96;
      h = ((dv.getInt32(36, true) - dv.getInt32(28, true)) / 2540) * 96;
    } else {
      if (bytes.length < 22 || dv.getUint32(0, true) !== 0x9ac6cdd7) return null;
      const inch = dv.getUint16(14, true) || 1440;
      w = ((dv.getInt16(10, true) - dv.getInt16(6, true)) / inch) * 96;
      h = ((dv.getInt16(12, true) - dv.getInt16(8, true)) / inch) * 96;
    }
    w = Math.abs(w);
    h = Math.abs(h);
    if (!(w >= 1 && h >= 1) || w > 20000 || h > 20000) return null;
    return { width: Math.round(w), height: Math.round(h) };
  } catch {
    return null;
  }
}
