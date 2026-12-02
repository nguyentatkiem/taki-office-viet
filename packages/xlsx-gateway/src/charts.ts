import JSZip from "jszip";
import { formatValue } from "./format";
import { colName, key, parseRangeA1, quoteSheet, type CellModel, type ChartModel, type ChartSrcPart, type ChartSeriesCache, type ChartType, type Range, type SheetModel, type WorkbookModel } from "./model";

/* =====================================================================
 * Biểu đồ (XLS-07): dữ liệu từ vùng nguồn, vẽ SVG, đọc/ghi DrawingML.
 * ===================================================================== */

export const CHART_COLORS = ["#1A64E8", "#F08C00", "#2B9348", "#D6336C", "#7048E8", "#0C8599", "#E67700", "#5C940D", "#868E96", "#C2255C"];

export const CHART_TYPE_LABEL: Record<ChartType, string> = {
  col: "Cột",
  bar: "Thanh",
  line: "Đường",
  pie: "Tròn",
  area: "Vùng",
  combo: "Kết hợp",
  scatter: "Phân tán",
};

let seq = 0;
export function newChartId(): string {
  seq += 1;
  return `ch${Date.now().toString(36)}${seq}`;
}

/* ---------- Vùng nguồn ---------- */


/** "'Doanh thu'!$A$1:$D$5" → { sheet, range }. Không có tên sheet → sheet mặc định. */
export function parseSourceRef(source: string, defaultSheet: string): { sheet: string; range: Range } | null {
  const s = source.trim();
  if (!s) return null;
  const m = /^(?:('(?:[^']|'')+'|[^!]+)!)?(.+)$/.exec(s);
  if (!m) return null;
  const sheet = m[1] ? m[1].replace(/^'|'$/g, "").replace(/''/g, "'") : defaultSheet;
  const range = parseRangeA1(m[2].replace(/\$/g, ""));
  return range ? { sheet, range } : null;
}

export function sourceRef(sheet: string, r: Range, abs = true): string {
  const d = abs ? "$" : "";
  const a = `${d}${colName(r.c1)}${d}${r.r1 + 1}`;
  const b = `${d}${colName(r.c2)}${d}${r.r2 + 1}`;
  return `${quoteSheet(sheet)}!${a === b ? a : `${a}:${b}`}`;
}

function cellNum(c: CellModel | undefined): number | null {
  if (!c) return null;
  if (typeof c.v === "number") return c.v;
  if (c.v instanceof Date) return c.v.getTime() / 86400000 + 25569;
  return null;
}
function cellText(c: CellModel | undefined): string {
  return c ? formatValue(c) : "";
}

export interface SourceLayout {
  sheet: string;
  range: Range;
  hasHeader: boolean;
  hasCats: boolean;
  /** Ô tiêu đề và vùng giá trị của từng chuỗi. */
  series: { name: string; nameCell?: { r: number; c: number }; vals: Range }[];
  cats?: Range;
}

/** Suy ra tiêu đề/danh mục/chuỗi như Excel: hàng đầu là tên nếu có chữ; cột đầu là danh mục nếu không phải số. */
export function layoutSource(sheet: SheetModel, range: Range, seriesByCol: boolean, scatter = false): SourceLayout {
  const g = (r: number, c: number) => sheet.cells.get(key(r, c));
  const isText = (c: CellModel | undefined) => !!c && c.v !== null && c.v !== "" && (c.t === "s" || c.t === "e");
  const { r1, c1, r2, c2 } = range;
  const out: SourceLayout = { sheet: sheet.name, range, hasHeader: false, hasCats: false, series: [] };
  if (seriesByCol) {
    let header = false;
    for (let c = c1; c <= c2; c++) if (isText(g(r1, c)) && (c > c1 || c1 === c2)) header = true;
    if (r1 === r2) header = false;
    const d1 = header ? r1 + 1 : r1;
    let catCol = false;
    if (c2 > c1) {
      if (scatter) catCol = true;
      else for (let r = d1; r <= r2; r++) if (isText(g(r, c1)) || g(r, c1)?.t === "d") catCol = true;
      if (!catCol && header && (g(r1, c1)?.v === null || g(r1, c1) === undefined || g(r1, c1)?.v === "")) catCol = true;
    }
    out.hasHeader = header;
    out.hasCats = catCol;
    if (catCol) out.cats = { r1: d1, c1, r2, c2: c1 };
    for (let c = catCol ? c1 + 1 : c1; c <= c2; c++) {
      out.series.push({ name: header ? cellText(g(r1, c)) || `Chuỗi ${c - c1}` : `Chuỗi ${out.series.length + 1}`, nameCell: header ? { r: r1, c } : undefined, vals: { r1: d1, c1: c, r2, c2: c } });
    }
  } else {
    let header = false;
    for (let r = r1; r <= r2; r++) if (isText(g(r, c1)) && (r > r1 || r1 === r2)) header = true;
    if (c1 === c2) header = false;
    const d1 = header ? c1 + 1 : c1;
    let catRow = false;
    if (r2 > r1) for (let c = d1; c <= c2; c++) if (isText(g(r1, c)) || g(r1, c)?.t === "d") catRow = true;
    out.hasHeader = header;
    out.hasCats = catRow;
    if (catRow) out.cats = { r1, c1: d1, r2: r1, c2 };
    for (let r = catRow ? r1 + 1 : r1; r <= r2; r++) {
      out.series.push({ name: header ? cellText(g(r, c1)) || `Chuỗi ${r - r1}` : `Chuỗi ${out.series.length + 1}`, nameCell: header ? { r, c: c1 } : undefined, vals: { r1: r, c1: d1, r2: r, c2 } });
    }
  }
  // Bỏ chuỗi toàn chữ (ví dụ cột "Kênh") — vẽ ra chỉ là 0; giữ lại nếu không còn chuỗi nào.
  const numeric = out.series.filter((se) => rangeCells(se.vals).some(({ r, c }) => { const v = g(r, c); return !!v && (typeof v.v === "number" || v.t === "d" || !!v.f); }));
  if (numeric.length && numeric.length < out.series.length) out.series = numeric;
  return out;
}

function rangeCells(r: Range): { r: number; c: number }[] {
  const out: { r: number; c: number }[] = [];
  for (let rr = r.r1; rr <= r.r2; rr++) for (let cc = r.c1; cc <= r.c2; cc++) out.push({ r: rr, c: cc });
  return out;
}

export interface ChartData {
  series: ChartSeriesCache[];
  layout?: SourceLayout;
  /** Số điểm bị bỏ do hàng đang bị lọc ẩn. */
  hiddenPoints?: number;
}

/**
 * Dữ liệu vẽ biểu đồ. `hiddenRows` (đang lọc) bị bỏ như Excel ("chỉ hiển thị ô hiển thị").
 */
export function chartData(model: WorkbookModel, owner: SheetModel, chart: ChartModel, hiddenRows?: (sheet: string, r: number) => boolean): ChartData {
  const src = parseSourceRef(chart.source, owner.name);
  const sheet = src ? model.sheets.find((s) => s.name.toLowerCase() === src.sheet.toLowerCase()) : undefined;
  if (!src || !sheet) return { series: chart.cache ?? [] };
  const lay = layoutSource(sheet, src.range, chart.seriesByCol, chart.type === "scatter");
  const catCells = lay.cats ? rangeCells(lay.cats) : null;
  let hidden = 0;
  const keep = (i: number, pos: { r: number }) => {
    const h = chart.seriesByCol && hiddenRows?.(sheet.name, pos.r);
    if (h && i >= 0) hidden++;
    return !h;
  };
  const series: ChartSeriesCache[] = lay.series.map((s) => {
    const cells = rangeCells(s.vals);
    const cats: (string | number)[] = [];
    const vals: (number | null)[] = [];
    cells.forEach((p, i) => {
      if (!keep(i, p)) return;
      const cp = catCells?.[i];
      if (cp) {
        const cc = sheet.cells.get(key(cp.r, cp.c));
        cats.push(chart.type === "scatter" ? cellNum(cc) ?? i + 1 : cellText(cc));
      } else cats.push(i + 1);
      vals.push(cellNum(sheet.cells.get(key(p.r, p.c))));
    });
    return { name: s.name, cats, vals };
  });
  return { series, layout: lay, hiddenPoints: hidden };
}

/* ---------- Vẽ SVG ---------- */

function esc(s: string): string {
  return s.replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]!);
}
const nf = new Intl.NumberFormat("vi-VN", { maximumFractionDigits: 2 });
export function fmtNum(n: number): string {
  return nf.format(n);
}

/** Thang chia "đẹp" cho trục giá trị. */
export function niceScale(min: number, max: number, ticks = 5): { lo: number; hi: number; step: number } {
  if (!Number.isFinite(min) || !Number.isFinite(max)) return { lo: 0, hi: 1, step: 0.2 };
  if (min === max) {
    if (min === 0) return { lo: 0, hi: 1, step: 0.2 };
    min = Math.min(0, min);
    max = Math.max(0, max);
  }
  const span = max - min;
  const raw = span / ticks;
  const mag = Math.pow(10, Math.floor(Math.log10(raw)));
  const norm = raw / mag;
  const step = (norm <= 1 ? 1 : norm <= 2 ? 2 : norm <= 2.5 ? 2.5 : norm <= 5 ? 5 : 10) * mag;
  return { lo: Math.floor(min / step) * step, hi: Math.ceil(max / step) * step, step };
}

function shortLabel(s: string, max: number): string {
  return s.length > max ? s.slice(0, Math.max(1, max - 1)) + "…" : s;
}

/**
 * SVG tự chứa (không script, không tài nguyên ngoài) cho một biểu đồ.
 * Văn bản luôn được escape — có thể chèn bằng innerHTML.
 */
export function chartSvg(chart: ChartModel, data: ChartData, w: number, h: number, opts: { dark?: boolean } = {}): string {
  const W = Math.max(120, Math.round(w));
  const H = Math.max(90, Math.round(h));
  const fg = opts.dark ? "#E8E8E6" : "#1D2433";
  const muted = opts.dark ? "#A8A8A2" : "#5F6573";
  const gridc = opts.dark ? "#3A3A38" : "#E3E6EC";
  const bg = opts.dark ? "#242423" : "#FFFFFF";
  const font = `font-family="Segoe UI, Inter, Arial, sans-serif"`;
  const parts: string[] = [`<rect x="0" y="0" width="${W}" height="${H}" fill="${bg}"/>`];
  let top = 10;
  if (chart.title) {
    parts.push(`<text x="${W / 2}" y="${top + 16}" text-anchor="middle" font-size="15" font-weight="700" fill="${fg}" ${font}>${esc(shortLabel(chart.title, Math.floor(W / 8)))}</text>`);
    top += 30;
  }
  const series = data.series.filter((s) => s.vals.length);
  if (!series.length) {
    parts.push(`<text x="${W / 2}" y="${H / 2}" text-anchor="middle" font-size="12" fill="${muted}" ${font}>Chưa có dữ liệu số trong vùng nguồn</text>`);
    return wrapSvg(W, H, parts);
  }
  const legend = chart.showLegend && (series.length > 1 || chart.type === "pie");
  const legendH = legend ? 26 : 0;
  const bottom = H - 8 - legendH;
  if (legend) {
    const items = chart.type === "pie" ? series[0].cats.map((c) => String(c)) : series.map((s) => s.name);
    let x = 10;
    const y = H - 14;
    const out: string[] = [];
    items.forEach((name, i) => {
      const label = shortLabel(name, 18);
      const wItem = 18 + label.length * 6.5 + 12;
      if (x + wItem > W) return;
      out.push(`<rect x="${x}" y="${y - 8}" width="10" height="10" rx="2" fill="${CHART_COLORS[i % CHART_COLORS.length]}"/><text x="${x + 14}" y="${y + 1}" font-size="11" fill="${muted}" ${font}>${esc(label)}</text>`);
      x += wItem;
    });
    const total = x - 10;
    parts.push(`<g transform="translate(${Math.max(0, (W - total) / 2 - 10)} 0)">${out.join("")}</g>`);
  }

  if (chart.type === "pie") {
    const s = series[0];
    const vals = s.vals.map((v) => (v && v > 0 ? v : 0));
    const sum = vals.reduce((a, b) => a + b, 0);
    const cx = W / 2;
    const cy = (top + bottom) / 2;
    const r = Math.max(10, Math.min(W / 2 - 20, (bottom - top) / 2 - 6));
    if (!sum) parts.push(`<circle cx="${cx}" cy="${cy}" r="${r}" fill="none" stroke="${gridc}"/>`);
    let a0 = -Math.PI / 2;
    vals.forEach((v, i) => {
      if (!v) return;
      const a1 = a0 + (v / sum) * Math.PI * 2;
      const large = a1 - a0 > Math.PI ? 1 : 0;
      const p0 = [cx + r * Math.cos(a0), cy + r * Math.sin(a0)];
      const p1 = [cx + r * Math.cos(a1), cy + r * Math.sin(a1)];
      const color = CHART_COLORS[i % CHART_COLORS.length];
      const d = vals.filter(Boolean).length === 1 ? `M${cx - r} ${cy}a${r} ${r} 0 1 0 ${2 * r} 0a${r} ${r} 0 1 0 ${-2 * r} 0` : `M${cx} ${cy}L${p0[0].toFixed(1)} ${p0[1].toFixed(1)}A${r} ${r} 0 ${large} 1 ${p1[0].toFixed(1)} ${p1[1].toFixed(1)}Z`;
      parts.push(`<path d="${d}" fill="${color}" stroke="${bg}" stroke-width="1.5"><title>${esc(`${s.cats[i]}: ${fmtNum(v)} (${((v / sum) * 100).toFixed(1).replace(".", ",")}%)`)}</title></path>`);
      if (chart.showLabels) {
        const am = (a0 + a1) / 2;
        const lx = cx + r * 0.62 * Math.cos(am);
        const ly = cy + r * 0.62 * Math.sin(am);
        parts.push(`<text x="${lx.toFixed(1)}" y="${(ly + 4).toFixed(1)}" text-anchor="middle" font-size="11" font-weight="600" fill="#fff" ${font}>${((v / sum) * 100).toFixed(0)}%</text>`);
      }
      a0 = a1;
    });
    return wrapSvg(W, H, parts);
  }

  const horizontal = chart.type === "bar";
  const scatter = chart.type === "scatter";
  const all = series.flatMap((s) => s.vals.filter((v): v is number => v !== null));
  const sc = niceScale(Math.min(0, ...all), Math.max(0, ...all));
  const nCats = Math.max(...series.map((s) => s.vals.length));
  const cats = series[0].cats;
  const labelW = horizontal ? Math.min(110, 12 + Math.max(...cats.map((c) => String(c).length)) * 6.2) : Math.max(...[sc.lo, sc.hi].map((v) => fmtNum(v).length)) * 6.5 + 14;
  const left = 10 + labelW;
  const right = W - 14;
  const plotTop = top + 6;
  const plotBottom = bottom - (horizontal ? 18 : 24);
  const pw = Math.max(10, right - left);
  const ph = Math.max(10, plotBottom - plotTop);
  const vpos = (v: number) => (horizontal ? left + ((v - sc.lo) / (sc.hi - sc.lo)) * pw : plotBottom - ((v - sc.lo) / (sc.hi - sc.lo)) * ph);

  // Lưới + nhãn trục giá trị
  for (let t = sc.lo; t <= sc.hi + sc.step / 2; t += sc.step) {
    const p = vpos(t);
    if (horizontal) {
      if (chart.showGrid) parts.push(`<line x1="${p.toFixed(1)}" y1="${plotTop}" x2="${p.toFixed(1)}" y2="${plotBottom}" stroke="${gridc}"/>`);
      parts.push(`<text x="${p.toFixed(1)}" y="${plotBottom + 14}" text-anchor="middle" font-size="10" fill="${muted}" ${font}>${esc(fmtNum(t))}</text>`);
    } else {
      if (chart.showGrid) parts.push(`<line x1="${left}" y1="${p.toFixed(1)}" x2="${right}" y2="${p.toFixed(1)}" stroke="${gridc}"/>`);
      parts.push(`<text x="${left - 6}" y="${(p + 3.5).toFixed(1)}" text-anchor="end" font-size="10" fill="${muted}" ${font}>${esc(fmtNum(t))}</text>`);
    }
  }
  const zero = vpos(Math.max(sc.lo, Math.min(0, sc.hi)));
  parts.push(horizontal ? `<line x1="${zero}" y1="${plotTop}" x2="${zero}" y2="${plotBottom}" stroke="${muted}"/>` : `<line x1="${left}" y1="${zero}" x2="${right}" y2="${zero}" stroke="${muted}"/>`);

  if (scatter) {
    const xs = series.flatMap((s) => s.cats.map((c) => (typeof c === "number" ? c : Number(c))).filter((n) => Number.isFinite(n)));
    const xsc = niceScale(Math.min(...xs), Math.max(...xs));
    const xpos = (x: number) => left + ((x - xsc.lo) / (xsc.hi - xsc.lo || 1)) * pw;
    for (let t = xsc.lo; t <= xsc.hi + xsc.step / 2; t += xsc.step) parts.push(`<text x="${xpos(t).toFixed(1)}" y="${plotBottom + 14}" text-anchor="middle" font-size="10" fill="${muted}" ${font}>${esc(fmtNum(t))}</text>`);
    series.forEach((s, si) => {
      const color = CHART_COLORS[si % CHART_COLORS.length];
      s.vals.forEach((v, i) => {
        const x = Number(s.cats[i]);
        if (v === null || !Number.isFinite(x)) return;
        parts.push(`<circle cx="${xpos(x).toFixed(1)}" cy="${vpos(v).toFixed(1)}" r="3.5" fill="${color}"><title>${esc(`${s.name}: (${fmtNum(x)}; ${fmtNum(v)})`)}</title></circle>`);
      });
    });
    return wrapSvg(W, H, parts);
  }

  const band = (horizontal ? ph : pw) / Math.max(1, nCats);
  // Nhãn danh mục
  const maxChars = Math.max(3, Math.floor(band / 6.2));
  for (let i = 0; i < nCats; i++) {
    const center = (horizontal ? plotTop : left) + band * (i + 0.5);
    const label = esc(shortLabel(String(cats[i] ?? ""), horizontal ? 18 : maxChars));
    if (horizontal) parts.push(`<text x="${left - 6}" y="${(center + 3.5).toFixed(1)}" text-anchor="end" font-size="10" fill="${muted}" ${font}>${label}</text>`);
    else if (nCats <= 40 || i % Math.ceil(nCats / 40) === 0) parts.push(`<text x="${center.toFixed(1)}" y="${plotBottom + 15}" text-anchor="middle" font-size="10" fill="${muted}" ${font}>${label}</text>`);
  }
  const barSeries = chart.type === "combo" ? series.slice(0, 1) : chart.type === "col" || chart.type === "bar" ? series : [];
  const lineSeries = chart.type === "combo" ? series.slice(1) : chart.type === "line" || chart.type === "area" ? series : [];
  // Cột / thanh
  if (barSeries.length) {
    const inner = band * 0.72;
    const bw = inner / barSeries.length;
    barSeries.forEach((s, si) => {
      const color = CHART_COLORS[si % CHART_COLORS.length];
      s.vals.forEach((v, i) => {
        if (v === null) return;
        const start = (horizontal ? plotTop : left) + band * i + (band - inner) / 2 + bw * si;
        const p = vpos(v);
        const a = Math.min(p, zero);
        const len = Math.abs(p - zero);
        const rect = horizontal ? `x="${a.toFixed(1)}" y="${start.toFixed(1)}" width="${len.toFixed(1)}" height="${Math.max(1, bw - 2).toFixed(1)}"` : `x="${(start + 1).toFixed(1)}" y="${a.toFixed(1)}" width="${Math.max(1, bw - 2).toFixed(1)}" height="${len.toFixed(1)}"`;
        parts.push(`<rect ${rect} fill="${color}" rx="1.5"><title>${esc(`${s.name} · ${s.cats[i]}: ${fmtNum(v)}`)}</title></rect>`);
        if (chart.showLabels) {
          if (horizontal) parts.push(`<text x="${(Math.max(p, zero) + 4).toFixed(1)}" y="${(start + bw / 2 + 3.5).toFixed(1)}" font-size="10" fill="${fg}" ${font}>${esc(fmtNum(v))}</text>`);
          else parts.push(`<text x="${(start + bw / 2).toFixed(1)}" y="${(v >= 0 ? a - 4 : a + len + 12).toFixed(1)}" text-anchor="middle" font-size="10" fill="${fg}" ${font}>${esc(fmtNum(v))}</text>`);
        }
      });
    });
  }
  // Đường / vùng
  lineSeries.forEach((s, j) => {
    const si = chart.type === "combo" ? j + 1 : j;
    const color = CHART_COLORS[si % CHART_COLORS.length];
    const pts = s.vals.map((v, i) => (v === null ? null : [left + band * (i + 0.5), vpos(v)] as const));
    const segs: string[] = [];
    let cur = "";
    pts.forEach((p) => {
      if (!p) {
        if (cur) segs.push(cur);
        cur = "";
        return;
      }
      cur += `${cur ? "L" : "M"}${p[0].toFixed(1)} ${p[1].toFixed(1)}`;
    });
    if (cur) segs.push(cur);
    if (chart.type === "area") {
      const valid = pts.filter(Boolean) as (readonly [number, number])[];
      if (valid.length) parts.push(`<path d="M${valid[0][0].toFixed(1)} ${zero}${valid.map((p) => `L${p[0].toFixed(1)} ${p[1].toFixed(1)}`).join("")}L${valid[valid.length - 1][0].toFixed(1)} ${zero}Z" fill="${color}" fill-opacity="0.35"/>`);
    }
    for (const d of segs) parts.push(`<path d="${d}" fill="none" stroke="${color}" stroke-width="2.2" stroke-linejoin="round"/>`);
    pts.forEach((p, i) => {
      if (!p) return;
      if (chart.type !== "area") parts.push(`<circle cx="${p[0].toFixed(1)}" cy="${p[1].toFixed(1)}" r="3" fill="${bg}" stroke="${color}" stroke-width="2"><title>${esc(`${s.name} · ${s.cats[i]}: ${fmtNum(s.vals[i]!)}`)}</title></circle>`);
      if (chart.showLabels) parts.push(`<text x="${p[0].toFixed(1)}" y="${(p[1] - 7).toFixed(1)}" text-anchor="middle" font-size="10" fill="${fg}" ${font}>${esc(fmtNum(s.vals[i]!))}</text>`);
    });
  });
  return wrapSvg(W, H, parts);
}

function wrapSvg(W: number, H: number, parts: string[]): string {
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" role="img">${parts.join("")}</svg>`;
}

/* ---------- Ghi DrawingML ---------- */

export function xmlEsc(s: string): string {
  return s.replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[c]!).replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, "");
}

function strCache(vals: string[]): string {
  return `<c:strCache><c:ptCount val="${vals.length}"/>${vals.map((v, i) => `<c:pt idx="${i}"><c:v>${xmlEsc(v)}</c:v></c:pt>`).join("")}</c:strCache>`;
}
function numCache(vals: (number | null)[]): string {
  return `<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${vals.length}"/>${vals.map((v, i) => (v === null ? "" : `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`)).join("")}</c:numCache>`;
}

interface SerXml {
  name: string;
  nameRef?: string;
  catRef?: string;
  cats: (string | number)[];
  valRef: string;
  vals: (number | null)[];
}

function serBlocks(chart: ChartModel, model: WorkbookModel, owner: SheetModel): SerXml[] {
  const src = parseSourceRef(chart.source, owner.name);
  const sheet = src ? model.sheets.find((s) => s.name.toLowerCase() === src.sheet.toLowerCase()) : undefined;
  if (!src || !sheet) {
    return (chart.cache ?? []).map((s) => ({ name: s.name, cats: s.cats, valRef: "", vals: s.vals }));
  }
  const lay = layoutSource(sheet, src.range, chart.seriesByCol, chart.type === "scatter");
  const data = chartData(model, owner, chart);
  return lay.series.map((s, i) => ({
    name: s.name,
    nameRef: s.nameCell ? sourceRef(sheet.name, { r1: s.nameCell.r, c1: s.nameCell.c, r2: s.nameCell.r, c2: s.nameCell.c }) : undefined,
    catRef: lay.cats ? sourceRef(sheet.name, lay.cats) : undefined,
    cats: data.series[i]?.cats ?? [],
    valRef: sourceRef(sheet.name, s.vals),
    vals: data.series[i]?.vals ?? [],
  }));
}

function serXml(s: SerXml, i: number, kind: "bar" | "line" | "area" | "pie" | "scatter", showLabels: boolean): string {
  const color = CHART_COLORS[i % CHART_COLORS.length].slice(1);
  const tx = s.nameRef ? `<c:tx><c:strRef><c:f>${xmlEsc(s.nameRef)}</c:f>${strCache([s.name])}</c:strRef></c:tx>` : `<c:tx><c:v>${xmlEsc(s.name)}</c:v></c:tx>`;
  const spPr =
    kind === "scatter"
      ? `<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr>`
      : kind === "line"
      ? `<c:spPr><a:ln w="28575" cap="rnd"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill><a:round/></a:ln></c:spPr>`
      : kind === "pie"
        ? ""
        : `<c:spPr><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></c:spPr>`;
  const isNumCats = s.cats.length > 0 && s.cats.every((c) => typeof c === "number");
  const catInner = s.catRef
    ? isNumCats
      ? `<c:numRef><c:f>${xmlEsc(s.catRef)}</c:f>${numCache(s.cats as number[])}</c:numRef>`
      : `<c:strRef><c:f>${xmlEsc(s.catRef)}</c:f>${strCache(s.cats.map(String))}</c:strRef>`
    : isNumCats
      ? `<c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="${s.cats.length}"/>${s.cats.map((v, j) => `<c:pt idx="${j}"><c:v>${v}</c:v></c:pt>`).join("")}</c:numLit>`
      : `<c:strLit><c:ptCount val="${s.cats.length}"/>${s.cats.map((v, j) => `<c:pt idx="${j}"><c:v>${xmlEsc(String(v))}</c:v></c:pt>`).join("")}</c:strLit>`;
  const valInner = s.valRef ? `<c:numRef><c:f>${xmlEsc(s.valRef)}</c:f>${numCache(s.vals)}</c:numRef>` : `<c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="${s.vals.length}"/>${s.vals.map((v, j) => (v === null ? "" : `<c:pt idx="${j}"><c:v>${v}</c:v></c:pt>`)).join("")}</c:numLit>`;
  const dl = showLabels ? dLbls(true, kind === "pie") : "";
  const head = `<c:idx val="${i}"/><c:order val="${i}"/>${tx}${spPr}`;
  switch (kind) {
    case "bar":
      return `<c:ser>${head}<c:invertIfNegative val="0"/>${dl}<c:cat>${catInner}</c:cat><c:val>${valInner}</c:val></c:ser>`;
    case "line":
      return `<c:ser>${head}<c:marker><c:symbol val="circle"/><c:size val="5"/></c:marker>${dl}<c:cat>${catInner}</c:cat><c:val>${valInner}</c:val><c:smooth val="0"/></c:ser>`;
    case "area":
      return `<c:ser>${head}${dl}<c:cat>${catInner}</c:cat><c:val>${valInner}</c:val></c:ser>`;
    case "pie":
      return `<c:ser>${head}${dl}<c:cat>${catInner}</c:cat><c:val>${valInner}</c:val></c:ser>`;
    case "scatter":
      return `<c:ser>${head}<c:marker><c:symbol val="circle"/><c:size val="6"/><c:spPr><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></c:spPr></c:marker>${dl}<c:xVal>${catInner}</c:xVal><c:yVal>${valInner}</c:yVal><c:smooth val="0"/></c:ser>`;
  }
}

function dLbls(show: boolean, percent = false): string {
  return `<c:dLbls><c:showLegendKey val="0"/><c:showVal val="${show && !percent ? 1 : 0}"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="${show && percent ? 1 : 0}"/><c:showBubbleSize val="0"/></c:dLbls>`;
}

const AX1 = 500100;
const AX2 = 500200;

function axes(chart: ChartModel, horizontal: boolean): string {
  const grid = chart.showGrid ? "<c:majorGridlines/>" : "";
  const txPr = `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900"/></a:pPr><a:endParaRPr lang="vi-VN"/></a:p></c:txPr>`;
  if (chart.type === "scatter") {
    return `<c:valAx><c:axId val="${AX1}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:numFmt formatCode="General" sourceLinked="1"/><c:tickLblPos val="nextTo"/>${txPr}<c:crossAx val="${AX2}"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/></c:valAx><c:valAx><c:axId val="${AX2}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/>${grid}<c:numFmt formatCode="General" sourceLinked="1"/><c:tickLblPos val="nextTo"/>${txPr}<c:crossAx val="${AX1}"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/></c:valAx>`;
  }
  return `<c:catAx><c:axId val="${AX1}"/><c:scaling><c:orientation val="${horizontal ? "maxMin" : "minMax"}"/></c:scaling><c:delete val="0"/><c:axPos val="${horizontal ? "l" : "b"}"/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>${txPr}<c:crossAx val="${AX2}"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx><c:valAx><c:axId val="${AX2}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${horizontal ? "b" : "l"}"/>${grid}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>${txPr}<c:crossAx val="${AX1}"/><c:crosses val="${horizontal ? "max" : "autoZero"}"/><c:crossBetween val="between"/></c:valAx>`;
}

/** XML phần biểu đồ (xl/charts/chartN.xml) có tham chiếu c:f VÀ giá trị đệm. */
export function chartXml(chart: ChartModel, model: WorkbookModel, owner: SheetModel): string {
  const sers = serBlocks(chart, model, owner);
  const L = chart.showLabels;
  let plot = "";
  const t = chart.type;
  if (t === "col" || t === "bar") {
    plot = `<c:barChart><c:barDir val="${t === "bar" ? "bar" : "col"}"/><c:grouping val="clustered"/><c:varyColors val="0"/>${sers.map((s, i) => serXml(s, i, "bar", L)).join("")}<c:gapWidth val="80"/><c:axId val="${AX1}"/><c:axId val="${AX2}"/></c:barChart>`;
  } else if (t === "line") {
    plot = `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${sers.map((s, i) => serXml(s, i, "line", L)).join("")}<c:marker val="1"/><c:axId val="${AX1}"/><c:axId val="${AX2}"/></c:lineChart>`;
  } else if (t === "area") {
    plot = `<c:areaChart><c:grouping val="standard"/><c:varyColors val="0"/>${sers.map((s, i) => serXml(s, i, "area", L)).join("")}<c:axId val="${AX1}"/><c:axId val="${AX2}"/></c:areaChart>`;
  } else if (t === "pie") {
    plot = `<c:pieChart><c:varyColors val="1"/>${sers.slice(0, 1).map((s, i) => serXml(s, i, "pie", L)).join("")}<c:firstSliceAng val="0"/></c:pieChart>`;
  } else if (t === "scatter") {
    plot = `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${sers.map((s, i) => serXml(s, i, "scatter", L)).join("")}<c:axId val="${AX1}"/><c:axId val="${AX2}"/></c:scatterChart>`;
  } else {
    plot = `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${sers.slice(0, 1).map((s, i) => serXml(s, i, "bar", L)).join("")}<c:gapWidth val="80"/><c:axId val="${AX1}"/><c:axId val="${AX2}"/></c:barChart>`;
    if (sers.length > 1) plot += `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${sers.slice(1).map((s, i) => serXml(s, i + 1, "line", L)).join("")}<c:marker val="1"/><c:axId val="${AX1}"/><c:axId val="${AX2}"/></c:lineChart>`;
  }
  const title = chart.title
    ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1400" b="1"/></a:pPr><a:r><a:rPr lang="vi-VN" sz="1400" b="1"/><a:t>${xmlEsc(chart.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>`
    : `<c:autoTitleDeleted val="1"/>`;
  const legend = chart.showLegend ? `<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>` : "";
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:roundedCorners val="0"/><c:chart>${title}<c:plotArea><c:layout/>${plot}${t === "pie" ? "" : axes(chart, t === "bar")}</c:plotArea>${legend}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart><c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr></c:chartSpace>`;
}

function anchorXml(chart: ChartModel, relId: string, shapeId: number, index: number): string {
  const f = chart.anchor.from;
  const t = chart.anchor.to;
  return `<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>${f.c}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${f.r}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>${t.c}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${t.r}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${shapeId}" name="${xmlEsc(`Biểu đồ ${index}`)}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="${relId}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`;
}

/* ---------- Đọc gói OOXML ---------- */

const REL_DRAWING = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing";
const REL_CHART = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";
const CT_DRAWING = "application/vnd.openxmlformats-officedocument.drawing+xml";
const CT_CHART = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";

export function unesc(s: string): string {
  return s.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(Number(n))).replace(/&#x([0-9a-f]+);/gi, (_, n) => String.fromCodePoint(parseInt(n, 16))).replace(/&amp;/g, "&");
}
export function attrOf(tag: string, name: string): string | undefined {
  const m = new RegExp(`\\s${name}="([^"]*)"`).exec(tag);
  return m ? unesc(m[1]) : undefined;
}

export interface Rel {
  id: string;
  type: string;
  target: string;
  mode?: string;
}
export function parseRels(xml: string | undefined): Rel[] {
  if (!xml) return [];
  const out: Rel[] = [];
  for (const m of xml.matchAll(/<Relationship\b[^>]*\/?>/g)) {
    const t = m[0];
    out.push({ id: attrOf(t, "Id") ?? "", type: attrOf(t, "Type") ?? "", target: attrOf(t, "Target") ?? "", mode: attrOf(t, "TargetMode") });
  }
  return out;
}
export function relsPath(part: string): string {
  const i = part.lastIndexOf("/");
  return `${part.slice(0, i)}/_rels/${part.slice(i + 1)}.rels`;
}
export function resolvePath(from: string, target: string): string {
  if (target.startsWith("/")) return target.slice(1);
  const base = from.slice(0, from.lastIndexOf("/")).split("/");
  for (const seg of target.split("/")) {
    if (seg === "..") base.pop();
    else if (seg !== ".") base.push(seg);
  }
  return base.join("/");
}

/** Bản đồ tên sheet → đường dẫn phần worksheet trong gói. */
export async function sheetPathsOf(zip: JSZip): Promise<Map<string, string>> {
  const wbXml = (await zip.file("xl/workbook.xml")?.async("string")) ?? "";
  const rels = parseRels(await zip.file("xl/_rels/workbook.xml.rels")?.async("string"));
  const map = new Map<string, string>();
  for (const m of wbXml.matchAll(/<(?:\w+:)?sheet\b[^>]*\/?>/g)) {
    const name = attrOf(m[0], "name");
    const rid = /\sr:id="([^"]+)"/.exec(m[0])?.[1] ?? /\s\w+:id="([^"]+)"/.exec(m[0])?.[1];
    const rel = rels.find((r) => r.id === rid);
    if (name && rel) map.set(name, resolvePath("xl/workbook.xml", rel.target));
  }
  return map;
}

function textOf(xml: string): string {
  return [...xml.matchAll(/<a:t>([\s\S]*?)<\/a:t>/g)].map((m) => unesc(m[1])).join("");
}
function cacheVals(xml: string | undefined): string[] {
  if (!xml) return [];
  const out: string[] = [];
  const cnt = Number(/<c:ptCount val="(\d+)"/.exec(xml)?.[1] ?? 0);
  for (let i = 0; i < cnt; i++) out.push("");
  for (const m of xml.matchAll(/<c:pt idx="(\d+)"[^>]*>\s*<c:v>([\s\S]*?)<\/c:v>/g)) out[Number(m[1])] = unesc(m[2]);
  return out;
}
function block(xml: string, tag: string): string | undefined {
  const m = new RegExp(`<c:${tag}>([\\s\\S]*?)<\\/c:${tag}>`).exec(xml);
  return m?.[1];
}
function refIn(xml: string | undefined): string | undefined {
  if (!xml) return undefined;
  const m = /<c:f>([\s\S]*?)<\/c:f>/.exec(xml);
  return m ? unesc(m[1]) : undefined;
}

interface ParsedSer {
  name: string;
  nameRef?: string;
  catRef?: string;
  valRef?: string;
  cats: string[];
  vals: (number | null)[];
}

export function parseChartXml(xml: string): { type: ChartType | null; title?: string; showLabels: boolean; showGrid: boolean; showLegend: boolean; series: ParsedSer[] } {
  const has = (t: string) => new RegExp(`<c:${t}[\\s>]`).test(xml);
  let type: ChartType | null = null;
  const bar = has("barChart") || has("bar3DChart");
  const line = has("lineChart") || has("line3DChart");
  if (bar && line) type = "combo";
  else if (bar) type = /<c:barDir val="bar"/.test(xml) ? "bar" : "col";
  else if (line) type = "line";
  else if (has("pieChart") || has("pie3DChart") || has("doughnutChart")) type = "pie";
  else if (has("areaChart") || has("area3DChart")) type = "area";
  else if (has("scatterChart")) type = "scatter";
  const titleBlock = /<c:title>([\s\S]*?)<\/c:title>/.exec(xml)?.[1];
  const deleted = /<c:autoTitleDeleted val="1"/.test(xml);
  let title: string | undefined;
  if (titleBlock && !deleted) title = textOf(titleBlock) || cacheVals(titleBlock)[0] || undefined;
  const series: ParsedSer[] = [];
  for (const m of xml.matchAll(/<c:ser>([\s\S]*?)<\/c:ser>/g)) {
    const s = m[1];
    const tx = block(s, "tx");
    const cat = block(s, "cat") ?? block(s, "xVal");
    const val = block(s, "val") ?? block(s, "yVal");
    const name = (tx && (cacheVals(tx)[0] ?? (/<c:v>([\s\S]*?)<\/c:v>/.exec(tx)?.[1] && unesc(/<c:v>([\s\S]*?)<\/c:v>/.exec(tx)![1])))) || `Chuỗi ${series.length + 1}`;
    series.push({
      name,
      nameRef: refIn(tx),
      catRef: refIn(cat),
      valRef: refIn(val),
      cats: cacheVals(cat),
      vals: cacheVals(val).map((v) => (v === "" ? null : Number.isFinite(Number(v)) ? Number(v) : null)),
    });
  }
  const plotArea = /<c:plotArea>([\s\S]*?)<\/c:plotArea>/.exec(xml)?.[1] ?? "";
  const showLabels = /<c:dLbls>[\s\S]*?<c:show(?:Val|Percent) val="1"/.test(plotArea);
  const showGrid = /<c:majorGridlines\b/.test(plotArea);
  const showLegend = /<c:legend>/.test(xml);
  return { type, title, showLabels, showGrid, showLegend, series };
}

/** Suy vùng nguồn liền mạch từ các tham chiếu chuỗi (để biểu đồ gốc sửa được). */
export function deriveSource(series: ParsedSer[]): { source: string; seriesByCol: boolean } | null {
  if (!series.length) return null;
  const parsed = series.map((s) => ({ val: s.valRef ? parseSourceRef(s.valRef, "") : null, cat: s.catRef ? parseSourceRef(s.catRef, "") : null, name: s.nameRef ? parseSourceRef(s.nameRef, "") : null }));
  if (parsed.some((p) => !p.val || !p.val.sheet)) return null;
  const sheet = parsed[0].val!.sheet;
  if (parsed.some((p) => p.val!.sheet !== sheet || (p.cat && p.cat.sheet !== sheet) || (p.name && p.name.sheet !== sheet))) return null;
  const v = parsed.map((p) => p.val!.range);
  const byCol = v.every((r) => r.c1 === r.c2) && v.every((r) => r.r1 === v[0].r1 && r.r2 === v[0].r2) && v.every((r, i) => i === 0 || r.c1 === v[i - 1].c1 + 1);
  const byRow = !byCol && v.every((r) => r.r1 === r.r2) && v.every((r) => r.c1 === v[0].c1 && r.c2 === v[0].c2) && v.every((r, i) => i === 0 || r.r1 === v[i - 1].r1 + 1);
  if (!byCol && !byRow) return null;
  const cat = parsed[0].cat?.range;
  const hasName = parsed.every((p) => !!p.name);
  if (byCol) {
    if (cat && !(cat.c1 === cat.c2 && cat.c1 === v[0].c1 - 1 && cat.r1 === v[0].r1 && cat.r2 === v[0].r2)) return null;
    if (hasName && parsed.some((p, i) => p.name!.range.r1 !== v[0].r1 - 1 || p.name!.range.c1 !== v[i].c1)) return null;
    const r = { r1: hasName ? v[0].r1 - 1 : v[0].r1, c1: cat ? cat.c1 : v[0].c1, r2: v[0].r2, c2: v[v.length - 1].c2 };
    return { source: sourceRef(sheet, r, false), seriesByCol: true };
  }
  if (cat && !(cat.r1 === cat.r2 && cat.r1 === v[0].r1 - 1 && cat.c1 === v[0].c1 && cat.c2 === v[0].c2)) return null;
  if (hasName && parsed.some((p, i) => p.name!.range.c1 !== v[0].c1 - 1 || p.name!.range.r1 !== v[i].r1)) return null;
  const r = { r1: cat ? cat.r1 : v[0].r1, c1: hasName ? v[0].c1 - 1 : v[0].c1, r2: v[v.length - 1].r2, c2: v[0].c2 };
  return { source: sourceRef(sheet, r, false), seriesByCol: false };
}

function anchorCells(a: string): { from: { r: number; c: number }; to: { r: number; c: number } } | null {
  const num = (blk: string | undefined, t: string) => Number(new RegExp(`<xdr:${t}>(\\d+)<\\/xdr:${t}>`).exec(blk ?? "")?.[1] ?? NaN);
  const from = /<xdr:from>([\s\S]*?)<\/xdr:from>/.exec(a)?.[1];
  const to = /<xdr:to>([\s\S]*?)<\/xdr:to>/.exec(a)?.[1];
  if (!from) return null;
  const f = { r: num(from, "row"), c: num(from, "col") };
  if (!Number.isFinite(f.r) || !Number.isFinite(f.c)) return null;
  if (to) {
    const t = { r: num(to, "row"), c: num(to, "col") };
    if (Number.isFinite(t.r) && Number.isFinite(t.c)) return { from: f, to: t };
  }
  // oneCellAnchor: ước lượng từ ext (EMU) — 1 cột ≈ 64px ≈ 609600 EMU, 1 hàng ≈ 190500 EMU.
  const cx = Number(/<xdr:ext cx="(\d+)"/.exec(a)?.[1] ?? 4572000);
  const cy = Number(/<xdr:ext[^>]*cy="(\d+)"/.exec(a)?.[1] ?? 2743200);
  return { from: f, to: { r: f.r + Math.max(2, Math.round(cy / 190500)), c: f.c + Math.max(2, Math.round(cx / 609600)) } };
}

/** Đọc mọi biểu đồ trong gói XLSX, theo tên sheet. */
export async function readCharts(bytes: Uint8Array): Promise<{ bySheet: Map<string, ChartModel[]>; externalLinks: string[] }> {
  const bySheet = new Map<string, ChartModel[]>();
  const externalLinks: string[] = [];
  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(bytes);
  } catch {
    return { bySheet, externalLinks };
  }
  const ct = (await zip.file("[Content_Types].xml")?.async("string")) ?? "";
  const ctOf = (p: string, xml = true) => {
    const m = new RegExp(`<Override[^>]*PartName="/${p.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}"[^>]*ContentType="([^"]+)"`).exec(ct) ?? new RegExp(`<Override[^>]*ContentType="([^"]+)"[^>]*PartName="/${p.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}"`).exec(ct);
    if (m) return m[1];
    const ext = p.slice(p.lastIndexOf(".") + 1).toLowerCase();
    const d = new RegExp(`<Default[^>]*Extension="${ext}"[^>]*ContentType="([^"]+)"`, "i").exec(ct) ?? new RegExp(`<Default[^>]*ContentType="([^"]+)"[^>]*Extension="${ext}"`, "i").exec(ct);
    return d?.[1] ?? (xml ? "application/xml" : "application/octet-stream");
  };
  // Liên kết ngoài
  for (const name of Object.keys(zip.files).filter((n) => /^xl\/externalLinks\/_rels\/.+\.rels$/.test(n))) {
    for (const r of parseRels(await zip.file(name)!.async("string"))) if (r.mode === "External" || /externalLinkPath/.test(r.type)) externalLinks.push(r.target);
  }
  const sheets = await sheetPathsOf(zip);
  for (const [sheetName, sheetPath] of sheets) {
    const rels = parseRels(await zip.file(relsPath(sheetPath))?.async("string"));
    const charts: ChartModel[] = [];
    for (const dr of rels.filter((r) => r.type === REL_DRAWING)) {
      const dPath = resolvePath(sheetPath, dr.target);
      const dXml = await zip.file(dPath)?.async("string");
      if (!dXml) continue;
      const dRels = parseRels(await zip.file(relsPath(dPath))?.async("string"));
      for (const am of dXml.matchAll(/<xdr:(twoCellAnchor|oneCellAnchor)\b[\s\S]*?<\/xdr:\1>/g)) {
        const a = am[0];
        const rid = /<(?:\w+:)?chart\b[^>]*\br:id="([^"]+)"/.exec(a)?.[1];
        if (!rid) continue;
        const rel = dRels.find((r) => r.id === rid && r.type === REL_CHART);
        if (!rel) continue;
        const cPath = resolvePath(dPath, rel.target);
        const cXml = await zip.file(cPath)?.async("string");
        const anchor = anchorCells(a);
        if (!cXml || !anchor) continue;
        const parsed = parseChartXml(cXml);
        const derived = deriveSource(parsed.series);
        const cRels = parseRels(await zip.file(relsPath(cPath))?.async("string"));
        const srcParts: NonNullable<ChartModel["srcParts"]> = [];
        let portable = true;
        const readPart = async (from: string, r: Rel, depth: number): Promise<ChartSrcPart | null> => {
          const p = resolvePath(from, r.target);
          const f = zip.file(p);
          if (!f) return null;
          const xml = /\.xml$/i.test(p);
          const part: ChartSrcPart = { rel: r.id, type: r.type, target: p.slice(p.lastIndexOf("/") + 1), data: await f.async(xml ? "string" : "base64"), b64: xml ? undefined : true, contentType: ctOf(p, xml) };
          // Quan hệ của phần phụ (userShapes → ảnh…): chép kèm một cấp; sâu hơn thì coi là không mang theo được.
          const sub = parseRels(await zip.file(relsPath(p))?.async("string")).filter((x) => x.mode !== "External");
          if (sub.length) {
            if (depth > 0) return null;
            const nested: ChartSrcPart[] = [];
            for (const x of sub) {
              const n = await readPart(p, x, depth + 1);
              if (!n) return null;
              nested.push(n);
            }
            part.nested = nested;
          }
          return part;
        };
        for (const cr of cRels) {
          if (cr.mode === "External") continue;
          const part = await readPart(cPath, cr, 0);
          if (!part) {
            portable = false;
            continue;
          }
          srcParts.push(part);
        }
        charts.push({
          id: newChartId(),
          type: parsed.type ?? "col",
          title: parsed.title,
          showLabels: parsed.showLabels,
          showGrid: parsed.showGrid,
          showLegend: parsed.showLegend,
          source: derived?.source ?? "",
          seriesByCol: derived?.seriesByCol ?? true,
          anchor,
          srcXml: portable ? cXml : undefined,
          srcParts: portable ? srcParts : undefined,
          srcAnchorXml: am[1] === "twoCellAnchor" ? a : undefined,
          cache: parsed.series.map((s) => ({ name: s.name, cats: s.cats, vals: s.vals })),
        });
      }
    }
    if (charts.length) bySheet.set(sheetName, charts);
  }
  return { bySheet, externalLinks };
}

/* ---------- Ghi biểu đồ vào gói do ExcelJS tạo ---------- */

export function addOverride(ct: string, part: string, type: string): string {
  if (ct.includes(`PartName="/${part}"`)) return ct;
  return ct.replace("</Types>", `<Override PartName="/${part}" ContentType="${type}"/></Types>`);
}
export function nextRid(rels: Rel[]): string {
  let n = 1;
  const ids = new Set(rels.map((r) => r.id));
  while (ids.has(`rId${n}`)) n++;
  return `rId${n}`;
}
export function relsXml(rels: Rel[]): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.map((r) => `<Relationship Id="${xmlEsc(r.id)}" Type="${xmlEsc(r.type)}" Target="${xmlEsc(r.target)}"${r.mode ? ` TargetMode="${xmlEsc(r.mode)}"` : ""}/>`).join("")}</Relationships>`;
}
function insertDrawingEl(sheetXml: string, rid: string): string {
  let xml = sheetXml;
  if (!/xmlns:r="/.test(xml.slice(0, 2000))) xml = xml.replace(/<worksheet\b/, '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"');
  const el = `<drawing r:id="${rid}"/>`;
  // Chỉ xét phần tử con trực tiếp của <worksheet> (extLst lồng trong conditionalFormatting/dataBar không tính).
  const after = new Set(["legacyDrawing", "legacyDrawingHF", "drawingHF", "picture", "oleObjects", "controls", "webPublishItems", "tableParts", "extLst"]);
  let depth = 0;
  for (const m of xml.matchAll(/<(\/?)([\w:]+)[^>]*?(\/?)>/g)) {
    if (m[2].startsWith("?") || m[0].startsWith("<?") || m[0].startsWith("<!")) continue;
    if (m[1]) {
      depth--;
      continue;
    }
    if (depth === 1 && after.has(m[2].replace(/^\w+:/, ""))) return xml.slice(0, m.index) + el + xml.slice(m.index);
    if (!m[3]) depth++;
  }
  return xml.replace("</worksheet>", `${el}</worksheet>`);
}

/**
 * Chèn biểu đồ của model vào gói XLSX (ExcelJS bỏ biểu đồ khi ghi).
 * Biểu đồ không sửa: XML phần biểu đồ được ghi nguyên văn (kèm phần phụ thuộc style/colors).
 */
export async function injectCharts(bytes: Uint8Array, model: WorkbookModel): Promise<Uint8Array> {
  const withCharts = model.sheets.filter((s) => s.charts?.length);
  if (!withCharts.length) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  // Bỏ phần biểu đồ còn sót (nếu có) để đánh số lại nhất quán.
  for (const n of Object.keys(zip.files)) if (/^xl\/charts\//.test(n)) zip.remove(n);
  let ct = (await zip.file("[Content_Types].xml")!.async("string")).replace(/<Override PartName="\/xl\/charts\/[^"]+"[^>]*\/>/g, "");
  const paths = await sheetPathsOf(zip);
  let chartNo = 0;
  let drawingNo = Object.keys(zip.files).filter((n) => /^xl\/drawings\/drawing\d+\.xml$/.test(n)).reduce((m, n) => Math.max(m, Number(/(\d+)\.xml$/.exec(n)![1])), 0);
  let partNo = 0;
  for (const sheet of withCharts) {
    const sPath = paths.get(sheet.name);
    if (!sPath) continue;
    const sRelsPath = relsPath(sPath);
    const sRels = parseRels(await zip.file(sRelsPath)?.async("string"));
    let sheetXml = await zip.file(sPath)!.async("string");
    // Drawing có sẵn (ảnh do ExcelJS giữ) → nối thêm neo; nếu chưa có thì tạo mới.
    const existing = sRels.find((r) => r.type === REL_DRAWING);
    let dPath: string;
    let dXml: string;
    if (existing && /<drawing\b/.test(sheetXml)) {
      dPath = resolvePath(sPath, existing.target);
      dXml = (await zip.file(dPath)?.async("string")) ?? "";
    } else {
      drawingNo += 1;
      dPath = `xl/drawings/drawing${drawingNo}.xml`;
      dXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"></xdr:wsDr>`;
      const rid = nextRid(sRels);
      sRels.push({ id: rid, type: REL_DRAWING, target: `../drawings/drawing${drawingNo}.xml` });
      sheetXml = insertDrawingEl(sheetXml, rid);
      ct = addOverride(ct, dPath, CT_DRAWING);
    }
    const dRelsPath = relsPath(dPath);
    const dRels = parseRels(await zip.file(dRelsPath)?.async("string"));
    let maxShape = Math.max(1, ...[...dXml.matchAll(/<xdr:cNvPr id="(\d+)"/g)].map((m) => Number(m[1])));
    const anchors: string[] = [];
    sheet.charts!.forEach((chart, i) => {
      chartNo += 1;
      const cPath = `xl/charts/chart${chartNo}.xml`;
      const keep = !!chart.srcXml && !chart.dirty;
      zip.file(cPath, keep ? refreshChartCaches(chart.srcXml!, model, sheet.name) : chartXml(chart, model, sheet));
      ct = addOverride(ct, cPath, CT_CHART);
      if (keep && chart.srcParts?.length) {
        // Mọi phần phụ đặt cạnh biểu đồ (xl/charts/) với tên mới; quan hệ lồng (userShapes → ảnh) ghi kèm.
        const writeParts = (owner: string, parts: ChartSrcPart[]) => {
          const rels: Rel[] = [];
          for (const p of parts) {
            partNo += 1;
            const ext = p.target.includes(".") ? p.target.slice(p.target.lastIndexOf(".")) : ".xml";
            const base = p.target.replace(/\d*\.[^.]+$/, "") || "part";
            const name = `${base}${chartNo}_${partNo}${ext}`;
            zip.file(`xl/charts/${name}`, p.data, p.b64 ? { base64: true } : undefined);
            ct = addOverride(ct, `xl/charts/${name}`, p.contentType || "application/xml");
            rels.push({ id: p.rel, type: p.type, target: name });
            if (p.nested?.length) writeParts(`xl/charts/${name}`, p.nested);
          }
          zip.file(relsPath(owner), relsXml(rels));
        };
        writeParts(cPath, chart.srcParts);
      }
      const rid = nextRid(dRels);
      dRels.push({ id: rid, type: REL_CHART, target: `../charts/chart${chartNo}.xml` });
      maxShape += 1;
      if (chart.srcAnchorXml && !chart.moved) {
        anchors.push(chart.srcAnchorXml.replace(/(<(?:\w+:)?chart\b[^>]*\br:id=")[^"]+(")/, `$1${rid}$2`).replace(/<xdr:cNvPr id="\d+"/, `<xdr:cNvPr id="${maxShape}"`));
      } else anchors.push(anchorXml(chart, rid, maxShape, i + 1));
    });
    dXml = dXml.replace(/<\/xdr:wsDr>\s*$/, `${anchors.join("")}</xdr:wsDr>`);
    if (!/xmlns:a=/.test(dXml.slice(0, 600))) dXml = dXml.replace("<xdr:wsDr ", '<xdr:wsDr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ');
    zip.file(dPath, dXml);
    zip.file(dRelsPath, relsXml(dRels));
    zip.file(sRelsPath, relsXml(sRels));
    zip.file(sPath, sheetXml);
  }
  zip.file("[Content_Types].xml", ct);
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

/**
 * Biểu đồ gốc không sửa nhưng ô nguồn đã đổi: cập nhật giá trị đệm (c:numCache/c:strCache) tại chỗ,
 * phần còn lại của XML giữ nguyên. Tham chiếu không giải được (đa vùng, sheet không có) → để nguyên.
 */
export function refreshChartCaches(xml: string, model: WorkbookModel, defaultSheet: string): string {
  return xml.replace(/<c:(numRef|strRef)>\s*<c:f>([\s\S]*?)<\/c:f>\s*<c:(numCache|strCache)>([\s\S]*?)<\/c:\3>/g, (whole, kind: string, fRaw: string, cacheTag: string, cache: string) => {
    const ref = parseSourceRef(unesc(fRaw).replace(/^\(|\)$/g, ""), defaultSheet);
    if (!ref) return whole;
    const sh = model.sheets.find((x) => x.name.toLowerCase() === ref.sheet.toLowerCase());
    if (!sh) return whole;
    const cells: (CellModel | undefined)[] = [];
    for (let r = ref.range.r1; r <= ref.range.r2; r++) for (let c = ref.range.c1; c <= ref.range.c2; c++) cells.push(sh.cells.get(key(r, c)));
    const old = new Map<number, string>();
    for (const m of cache.matchAll(/<c:pt idx="(\d+)"[^>]*>\s*<c:v>([\s\S]*?)<\/c:v>\s*<\/c:pt>/g)) old.set(Number(m[1]), unesc(m[2]));
    const next = new Map<number, string>();
    cells.forEach((cell, i) => {
      if (kind === "numRef") {
        const n = cellNum(cell);
        if (n !== null) next.set(i, String(n));
      } else {
        const t = cellText(cell);
        if (t !== "") next.set(i, t);
      }
    });
    const ptCount = Number(/<c:ptCount val="(\d+)"/.exec(cache)?.[1] ?? NaN);
    const same = ptCount === cells.length && old.size === next.size && [...next].every(([i, v]) => {
      const o = old.get(i);
      return o !== undefined && (kind === "numRef" ? Number(o) === Number(v) : o === v);
    });
    if (same) return whole;
    const fmt = /<c:formatCode>[\s\S]*?<\/c:formatCode>/.exec(cache)?.[0] ?? "";
    const ext = /<c:extLst>[\s\S]*<\/c:extLst>/.exec(cache)?.[0] ?? "";
    const pts = [...next].map(([i, v]) => `<c:pt idx="${i}"><c:v>${xmlEsc(v)}</c:v></c:pt>`).join("");
    const head = whole.slice(0, whole.indexOf(`<c:${cacheTag}>`));
    return `${head}<c:${cacheTag}>${fmt}<c:ptCount val="${cells.length}"/>${pts}${ext}</c:${cacheTag}>`;
  });
}

/** Áp phép biến đổi lên mọi tham chiếu c:f trong XML biểu đồ gốc (dời hàng/cột, đổi tên sheet). */
export function transformChartXmlRefs(xml: string, fn: (ref: string) => string): string {
  return xml.replace(/<c:f>([\s\S]*?)<\/c:f>/g, (_, ref: string) => `<c:f>${xmlEsc(fn(unesc(ref)))}</c:f>`);
}

/** Vị trí neo mặc định: bên phải vùng nguồn, 8 cột × 15 hàng. */
export function defaultAnchor(range: Range): ChartModel["anchor"] {
  const c = range.c2 + 2;
  return { from: { r: range.r1, c }, to: { r: range.r1 + 15, c: c + 7 } };
}

export function newChart(source: string, range: Range, type: ChartType = "col", title?: string): ChartModel {
  return { id: newChartId(), type, title, showLabels: true, showGrid: true, showLegend: true, source, seriesByCol: true, anchor: defaultAnchor(range), dirty: true };
}

export function cloneChart(c: ChartModel): ChartModel {
  return {
    ...c,
    anchor: { from: { ...c.anchor.from }, to: { ...c.anchor.to } },
    cache: c.cache?.map((s) => ({ name: s.name, cats: [...s.cats], vals: [...s.vals] })),
    srcParts: c.srcParts?.map((p) => ({ ...p })),
  };
}
