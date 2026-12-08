import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState, type CSSProperties, type ReactNode } from "react";
import { barBackground, iconSvg } from "./cfIcons";
import { colName, DEFAULT_COL_PX, formatValue, key, normRange, type CellModel, type CfStyle, type ChartModel, type Range, type SheetModel } from "@taki/xlsx-gateway";
import { Icon } from "@taki/ui";
import { bsearch, parseMerges, type Editing, type FilterState, type Layout, type Selection } from "./state";

export const ROW_HEADER_W = 46;
export const COL_HEADER_H = 24;

export interface GridProps {
  sheet: SheetModel;
  layout: Layout;
  ver: number;
  showGrid: boolean;
  sel: Selection;
  editing: Editing | null;
  filter?: FilterState;
  /** Điểm cuộn tới khi đổi (nonce để kích hoạt lại). */
  scrollTarget: { r: number; c: number; n: number } | null;
  sinkRef: React.RefObject<HTMLTextAreaElement>;
  sinkProps: React.TextareaHTMLAttributes<HTMLTextAreaElement>;
  onSelect(sel: Selection): void;
  onCellDoubleClick(r: number, c: number): void;
  /** Đang sửa công thức: nhấp ô chèn tham chiếu. */
  onRefPick?(range: Range): boolean;
  onColResize(c: number, px: number): void;
  onFill(target: Range): void;
  onFilterButton(c: number, rect: DOMRect): void;
  onNeedMore(rows: boolean, cols: boolean): void;
  onContextMenu(e: React.MouseEvent): void;
  /** Kết thúc kéo chọn (dùng cho sao chép định dạng). */
  onDragEnd?(): void;
  formatPainter: boolean;
  /** Định dạng có điều kiện tính cho từng ô. */
  cf?: ((r: number, c: number, cell: CellModel | undefined) => CfStyle | null) | null;
  /** Ô hiện hành có danh sách xác thực → hiện nút ▾. */
  dvList?: boolean;
  onDvList?(rect: DOMRect): void;
  charts?: ChartModel[];
  chartSvg?(chart: ChartModel, w: number, h: number): string;
  selectedChart?: string | null;
  onChartSelect?(id: string | null): void;
  onChartAnchor?(id: string, anchor: ChartModel["anchor"]): void;
  chartsReadOnly?: boolean;
}

const BORDER_PX: Record<string, number> = { thin: 1, medium: 2, thick: 3, double: 3, dotted: 1, dashed: 1 };
const BORDER_STYLE: Record<string, string> = { thin: "solid", medium: "solid", thick: "solid", double: "double", dotted: "dotted", dashed: "dashed" };

interface Quad {
  x: number;
  y: number;
  w: number;
  h: number;
  v0: number;
  v1: number;
  c0: number;
  c1: number;
  effX: number;
  effY: number;
}

function quads(L: Layout, sx: number, sy: number, vw: number, vh: number): Quad[] {
  const nRows = L.rowMap.length;
  const fr = L.frozenRows;
  const fc = L.frozenCols;
  const rowsScroll = (): [number, number] => [Math.max(fr, bsearch(L.rowTops, L.frozenH + sy)), Math.min(nRows - 1, bsearch(L.rowTops, sy + vh))];
  const colsScroll = (): [number, number] => [Math.max(fc, bsearch(L.colLefts, L.frozenW + sx)), Math.min(L.colLefts.length - 2, bsearch(L.colLefts, sx + vw))];
  const out: Quad[] = [];
  const [rv0, rv1] = rowsScroll();
  const [cc0, cc1] = colsScroll();
  const fh = Math.min(L.frozenH, vh);
  const fw = Math.min(L.frozenW, vw);
  // Cuộn cả hai chiều
  out.push({ x: fw, y: fh, w: vw - fw, h: vh - fh, v0: rv0, v1: rv1, c0: cc0, c1: cc1, effX: sx, effY: sy });
  if (fr) out.push({ x: fw, y: 0, w: vw - fw, h: fh, v0: 0, v1: fr - 1, c0: cc0, c1: cc1, effX: sx, effY: 0 });
  if (fc) out.push({ x: 0, y: fh, w: fw, h: vh - fh, v0: rv0, v1: rv1, c0: 0, c1: fc - 1, effX: 0, effY: sy });
  if (fr && fc) out.push({ x: 0, y: 0, w: fw, h: fh, v0: 0, v1: fr - 1, c0: 0, c1: fc - 1, effX: 0, effY: 0 });
  return out;
}

/** Độ sáng tương đối (0–1) của màu #RGB, #RRGGBB, #RRGGBBAA hoặc rgb()/rgba(); không đọc được → null. */
export function fillLuminance(color: string): number | null {
  let rgb: number[] | null = null;
  const c = color.trim().toLowerCase();
  const hex = /^#([0-9a-f]{3}|[0-9a-f]{6}|[0-9a-f]{8})$/.exec(c);
  if (hex) {
    const h = hex[1].length === 3 ? [...hex[1]].map((x) => x + x).join("") : hex[1].slice(0, 6);
    rgb = [0, 2, 4].map((i) => parseInt(h.slice(i, i + 2), 16));
  } else {
    const m = /^rgba?\(\s*(\d+)[\s,]+(\d+)[\s,]+(\d+)/.exec(c);
    if (m) rgb = [m[1], m[2], m[3]].map(Number);
  }
  if (!rgb || rgb.some((v) => !(v >= 0 && v <= 255))) return null;
  const lin = rgb.map((v) => {
    const s = v / 255;
    return s <= 0.03928 ? s / 12.92 : ((s + 0.055) / 1.055) ** 2.4;
  });
  return 0.2126 * lin[0] + 0.7152 * lin[1] + 0.0722 * lin[2];
}

/** Chữ màu "tự động" (ô không đặt màu chữ) trên nền sáng: luôn tối như Excel — kể cả ở giao diện tối,
 *  nơi màu chữ mặc định của lưới là màu sáng và sẽ chìm vào nền. Nền tối hoặc không đọc được: giữ màu của giao diện. */
const AUTO_INK_ON_LIGHT = "#1d1d1b";
export function autoInk(fill: string | undefined): string | undefined {
  if (!fill) return undefined;
  const l = fillLuminance(fill);
  return l !== null && l > 0.4 ? AUTO_INK_ON_LIGHT : undefined;
}

export function cellStyle(cell: CellModel | undefined, zoom: number): CSSProperties {
  const st = cell?.style;
  const s: CSSProperties = {};
  if (!cell) return s;
  const isNum = cell.t === "n" || cell.t === "d";
  s.justifyContent = st?.align === "center" ? "center" : st?.align === "right" ? "flex-end" : st?.align === "left" ? "flex-start" : isNum ? "flex-end" : cell.t === "b" || cell.t === "e" ? "center" : "flex-start";
  s.textAlign = st?.align ?? (isNum ? "right" : cell.t === "b" || cell.t === "e" ? "center" : "left");
  if (st?.valign) s.alignItems = st.valign === "top" ? "flex-start" : st.valign === "middle" ? "center" : "flex-end";
  if (st?.bold) s.fontWeight = 700;
  if (st?.italic) s.fontStyle = "italic";
  if (st?.underline) s.textDecoration = "underline";
  if (st?.fill) s.background = st.fill;
  const ink = st?.color ?? autoInk(st?.fill);
  if (ink) s.color = ink;
  if (st?.font) s.fontFamily = `"${st.font}", var(--xs-font)`;
  if (st?.fontSize) s.fontSize = `${(st.fontSize * 4) / 3 * zoom * 0.92}px`;
  if (st?.wrap) {
    s.whiteSpace = "pre-wrap";
    s.wordBreak = "break-word";
  }
  const b = st?.border;
  if (b) {
    for (const side of ["top", "bottom", "left", "right"] as const) {
      const line = b[side];
      if (!line) continue;
      const prop = `border${side[0].toUpperCase()}${side.slice(1)}` as "borderTop";
      s[prop] = `${BORDER_PX[line] ?? 1}px ${BORDER_STYLE[line] ?? "solid"} var(--xs-border-ink)`;
    }
  }
  return s;
}

export function applyCf(style: CSSProperties, cf: CfStyle | null | undefined, cell?: CellModel): CSSProperties {
  if (!cf) return style;
  if (cf.fill) style.background = cf.fill;
  if (cf.color) style.color = cf.color;
  else if (cf.fill && !cell?.style?.color) {
    // Nền mới từ định dạng có điều kiện: chữ tự động tính lại theo nền này.
    const ink = autoInk(cf.fill);
    if (ink) style.color = ink;
    else delete style.color;
  }
  if (cf.bold) style.fontWeight = 700;
  return style;
}

export function Grid(p: GridProps) {
  const { sheet, layout: L, sel, editing } = p;
  const scroller = useRef<HTMLDivElement>(null);
  const [scroll, setScroll] = useState({ x: 0, y: 0 });
  const [view, setView] = useState({ w: 800, h: 500 });
  const raf = useRef(0);
  const drag = useRef<null | { kind: "cells" | "rows" | "cols" | "fill" | "pick"; anchor: { r: number; c: number }; fillTarget?: Range }>(null);
  const [fillPreview, setFillPreview] = useState<Range | null>(null);
  const merges = useMemo(() => parseMerges(sheet), [sheet, p.ver]);

  useLayoutEffect(() => {
    const el = scroller.current!;
    const ro = new ResizeObserver(() => setView({ w: el.clientWidth, h: el.clientHeight }));
    ro.observe(el);
    setView({ w: el.clientWidth, h: el.clientHeight });
    return () => ro.disconnect();
  }, []);

  const onScroll = () => {
    cancelAnimationFrame(raf.current);
    raf.current = requestAnimationFrame(() => {
      const el = scroller.current!;
      setScroll({ x: el.scrollLeft, y: el.scrollTop });
      p.onNeedMore(el.scrollTop + el.clientHeight > L.totalH - 300, el.scrollLeft + el.clientWidth > L.totalW - 300);
    });
  };

  // Cuộn tới ô khi được yêu cầu.
  useEffect(() => {
    const t = p.scrollTarget;
    const el = scroller.current;
    if (!t || !el) return;
    const v = L.rowVis[t.r] ?? -1;
    if (v >= L.frozenRows && v >= 0) {
      const y = L.rowTops[v];
      const h = L.rowTops[v + 1] - y;
      if (y - L.frozenH < el.scrollTop) el.scrollTop = y - L.frozenH;
      else if (y + h > el.scrollTop + el.clientHeight) el.scrollTop = y + h - el.clientHeight;
    }
    if (t.c >= L.frozenCols && t.c < L.colLefts.length - 1) {
      const x = L.colLefts[t.c];
      const w = L.colLefts[t.c + 1] - x;
      if (x - L.frozenW < el.scrollLeft) el.scrollLeft = x - L.frozenW;
      else if (x + w > el.scrollLeft + el.clientWidth) el.scrollLeft = x + w - el.clientWidth;
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [p.scrollTarget?.n]);

  /** Tọa độ viewport → ô (chỉ số thật). */
  const hit = useCallback(
    (x: number, y: number) => {
      const cx = x < L.frozenW ? x : x + scroll.x;
      const cy = y < L.frozenH ? y : y + scroll.y;
      const v = Math.min(L.rowMap.length - 1, bsearch(L.rowTops, Math.max(0, cy)));
      const c = Math.min(L.colLefts.length - 2, bsearch(L.colLefts, Math.max(0, cx)));
      return { r: L.rowMap[v] ?? 0, c };
    },
    [L, scroll],
  );

  const point = (e: { clientX: number; clientY: number }) => {
    const rect = scroller.current!.getBoundingClientRect();
    return { x: e.clientX - rect.left, y: e.clientY - rect.top };
  };

  const startDrag = (kind: "cells" | "rows" | "cols" | "fill" | "pick", anchor: { r: number; c: number }) => {
    drag.current = { kind, anchor };
    const move = (ev: MouseEvent) => {
      const d = drag.current;
      if (!d) return;
      const pt = point(ev);
      const h = hit(Math.max(0, Math.min(pt.x, view.w - 1)), Math.max(0, Math.min(pt.y, view.h - 1)));
      // Tự cuộn khi kéo ra mép.
      const el = scroller.current!;
      if (pt.y > view.h) el.scrollTop += 20;
      if (pt.y < 0) el.scrollTop -= 20;
      if (pt.x > view.w) el.scrollLeft += 20;
      if (pt.x < 0) el.scrollLeft -= 20;
      if (d.kind === "cells") p.onSelect({ r: d.anchor.r, c: d.anchor.c, range: normRange({ r1: d.anchor.r, c1: d.anchor.c, r2: h.r, c2: h.c }) });
      else if (d.kind === "rows") p.onSelect({ r: d.anchor.r, c: 0, range: normRange({ r1: d.anchor.r, c1: 0, r2: h.r, c2: sheet.colCount - 1 }) });
      else if (d.kind === "cols") p.onSelect({ r: 0, c: d.anchor.c, range: normRange({ r1: 0, c1: d.anchor.c, r2: sheet.rowCount - 1, c2: h.c }) });
      else if (d.kind === "pick") p.onRefPick?.(normRange({ r1: d.anchor.r, c1: d.anchor.c, r2: h.r, c2: h.c }));
      else if (d.kind === "fill") {
        const r = sel.range;
        const down = h.r - r.r2;
        const right = h.c - r.c2;
        let t: Range | null = null;
        if (down > 0 && down >= right) t = { r1: r.r1, c1: r.c1, r2: h.r, c2: r.c2 };
        else if (right > 0) t = { r1: r.r1, c1: r.c1, r2: r.r2, c2: h.c };
        d.fillTarget = t ?? undefined;
        setFillPreview(t);
      }
    };
    const up = () => {
      const d = drag.current;
      drag.current = null;
      window.removeEventListener("mousemove", move);
      window.removeEventListener("mouseup", up);
      if (d?.kind === "fill" && d.fillTarget) p.onFill(d.fillTarget);
      if (d?.kind === "cells") p.onDragEnd?.();
      setFillPreview(null);
      p.sinkRef.current?.focus();
    };
    window.addEventListener("mousemove", move);
    window.addEventListener("mouseup", up);
  };

  const onMouseDown = (e: React.MouseEvent) => {
    if (e.button === 2) return;
    const pt = point(e);
    if (pt.x >= view.w || pt.y >= view.h) return; // thanh cuộn
    e.preventDefault();
    const h = hit(pt.x, pt.y);
    if (editing && editing.text.startsWith("=") && p.onRefPick) {
      if (p.onRefPick({ r1: h.r, c1: h.c, r2: h.r, c2: h.c })) {
        startDrag("pick", h);
        return;
      }
    }
    if (e.shiftKey) p.onSelect({ r: sel.r, c: sel.c, range: normRange({ r1: sel.r, c1: sel.c, r2: h.r, c2: h.c }) });
    else p.onSelect({ r: h.r, c: h.c, range: { r1: h.r, c1: h.c, r2: h.r, c2: h.c } });
    p.sinkRef.current?.focus();
    startDrag("cells", e.shiftKey ? { r: sel.r, c: sel.c } : h);
  };

  const qs = quads(L, scroll.x, scroll.y, view.w, view.h);

  /* ---------- Ô ---------- */
  const renderCells = (q: Quad, qi: number) => {
    const out: ReactNode[] = [];
    for (let v = q.v0; v <= q.v1; v++) {
      const r = L.rowMap[v];
      const top = L.rowTops[v] - q.effY - q.y;
      const h = L.rowTops[v + 1] - L.rowTops[v];
      let skipUntil = -1;
      for (let c = q.c0; c <= q.c1; c++) {
        if (c <= skipUntil) continue;
        const k = key(r, c);
        if (merges.slaves.has(k)) continue;
        const cell = sheet.cells.get(k);
        const left = L.colLefts[c] - q.effX - q.x;
        let w = L.colLefts[c + 1] - L.colLefts[c];
        let hh = h;
        const m = merges.masters.get(k);
        if (m) {
          w = L.colLefts[Math.min(m.c2 + 1, L.colLefts.length - 1)] - L.colLefts[c];
          const vEnd = L.rowVis[m.r2] >= 0 ? L.rowVis[m.r2] : v;
          hh = L.rowTops[vEnd + 1] - L.rowTops[v];
        }
        const cfs = p.cf ? p.cf(r, c, cell) : null;
        if (!cell || (cell.v === null && !cell.style?.fill && !cell.style?.border && !cfs?.fill)) continue;
        const text = formatValue(cell);
        const style = applyCf(cellStyle(cell, L.zoom), cfs, cell);
        // Tràn chữ sang ô trống bên phải (như Excel) với chuỗi canh trái không ngắt dòng.
        if (!m && cell.t === "s" && !cell.style?.wrap && (!cell.style?.align || cell.style.align === "left") && text.length * 7 * L.zoom > w) {
          let c2 = c;
          while (c2 + 1 <= q.c1 && c2 - c < 12 && !sheet.cells.get(key(r, c2 + 1))?.v && sheet.cells.get(key(r, c2 + 1))?.v !== 0 && !merges.slaves.has(key(r, c2 + 1))) {
            c2++;
            if (L.colLefts[c2 + 1] - L.colLefts[c] > text.length * 7 * L.zoom) break;
          }
          if (c2 > c) {
            w = L.colLefts[c2 + 1] - L.colLefts[c];
            if (!cell.style?.fill && !cfs?.fill) style.background = "transparent";
          }
        }
        const bar = cfs?.bar;
        const icon = cfs?.icon ? iconSvg(cfs.icon.set, cfs.icon.index, Math.round(14 * L.zoom)) : "";
        out.push(
          <div key={`${qi}:${k}`} className={`xs-cell${cell.t === "e" ? " is-error" : ""}${m ? " is-merged" : ""}${bar || icon ? " has-cfvis" : ""}${icon ? " has-cficon" : ""}`} style={{ left, top, width: w, height: hh, ...style }}>
            {bar && (
              <span
                className="xs-databar"
                aria-hidden="true"
                style={{ left: `${bar.start * 100}%`, width: `${bar.width * 100}%`, background: barBackground(bar), ...(bar.border ? { boxShadow: `inset 0 0 0 1px ${bar.border}` } : {}) }}
              />
            )}
            {bar && bar.axis !== undefined && <span className="xs-databar-axis" aria-hidden="true" style={{ left: `${bar.axis * 100}%`, borderColor: bar.axisColor }} />}
            {icon && <span className="xs-cficon" aria-hidden="true" dangerouslySetInnerHTML={{ __html: icon }} />}
            <span className="xs-cell-text">{cell.v === null || cfs?.hideValue ? "" : text}</span>
            {cell.stale && <span className="xs-stale" />}
          </div>,
        );
      }
    }
    // Vùng gộp có ô chính đã cuộn ra ngoài khung nhìn nhưng phần còn lại vẫn hiện: vẫn vẽ cả khối
    // (ô chính nằm ngoài vùng → toạ độ âm, phần thừa bị khung cắt).
    for (const [k, m] of merges.masters) {
      const vS = L.rowVis[m.r1];
      if (vS === undefined || vS < 0) continue;
      const vE = L.rowVis[m.r2] >= 0 ? L.rowVis[m.r2] : vS;
      const masterDrawn = vS >= q.v0 && vS <= q.v1 && m.c1 >= q.c0 && m.c1 <= q.c1;
      if (masterDrawn || vE < q.v0 || vS > q.v1 || m.c2 < q.c0 || m.c1 > q.c1) continue;
      const cell = sheet.cells.get(k);
      if (!cell || (cell.v === null && !cell.style?.fill)) continue;
      const left = L.colLefts[m.c1] - q.effX - q.x;
      const top = L.rowTops[vS] - q.effY - q.y;
      const w = L.colLefts[Math.min(m.c2 + 1, L.colLefts.length - 1)] - L.colLefts[m.c1];
      const hh = L.rowTops[vE + 1] - L.rowTops[vS];
      out.push(
        <div key={`${qi}:m:${k}`} className={`xs-cell is-merged${cell.t === "e" ? " is-error" : ""}`} style={{ left, top, width: w, height: hh, ...cellStyle(cell, L.zoom) }}>
          <span className="xs-cell-text">{cell.v === null ? "" : formatValue(cell)}</span>
        </div>,
      );
    }
    return out;
  };

  const gridBg = (_q: Quad): CSSProperties =>
    p.showGrid
      ? {}
      : { backgroundImage: "none" };

  const rangeRect = (rg: Range, q: Quad) => {
    const v1 = firstVisible(rg.r1, rg.r2, 1);
    const v2 = firstVisible(rg.r2, rg.r1, -1);
    if (v1 < 0 || v2 < 0) return null;
    const c1 = Math.max(rg.c1, 0);
    const c2 = Math.min(rg.c2, L.colLefts.length - 2);
    // Bỏ phần nằm ngoài quadrant.
    const qv0 = q.v0, qv1 = q.v1;
    if (v2 < qv0 || v1 > qv1 || c2 < q.c0 || c1 > q.c1) {
      // Vẫn có thể giao nếu vùng trải dài qua quadrant — giới hạn theo quadrant.
      if (!(v1 <= qv1 && v2 >= qv0 && c1 <= q.c1 && c2 >= q.c0)) return null;
    }
    const left = L.colLefts[c1] - q.effX - q.x;
    const top = L.rowTops[v1] - q.effY - q.y;
    return { left, top, width: L.colLefts[c2 + 1] - L.colLefts[c1], height: L.rowTops[v2 + 1] - L.rowTops[v1] };
  };
  function firstVisible(from: number, to: number, step: 1 | -1): number {
    for (let r = from; step > 0 ? r <= to : r >= to; r += step) {
      if (r < 0 || r >= L.rowVis.length) continue;
      if (L.rowVis[r] >= 0) return L.rowVis[r];
      if (Math.abs(r - from) > 5000) break;
    }
    return -1;
  }

  const activeMerge = merges.masters.get(key(sel.r, sel.c));
  const activeRange = activeMerge ?? { r1: sel.r, c1: sel.c, r2: sel.r, c2: sel.c };
  const multi = sel.range.r1 !== sel.range.r2 || sel.range.c1 !== sel.range.c2;

  const renderOverlay = (q: Quad, qi: number) => {
    const items: ReactNode[] = [];
    if (multi) {
      const rr = rangeRect(sel.range, q);
      if (rr) items.push(<div key={`sel${qi}`} className="xs-selrange" style={rr} />);
    }
    const ar = rangeRect(activeRange, q);
    if (ar && !editing) items.push(<div key={`act${qi}`} className="xs-active" style={ar} />);
    if (ar && !editing && p.dvList && qi === qs.findIndex((qq) => rangeRect(activeRange, qq))) {
      items.push(
        <button
          key={`dv${qi}`}
          type="button"
          className="xs-dvbtn"
          style={{ left: ar.left + ar.width + 1, top: ar.top + Math.max(0, ar.height - 20) }}
          aria-label="Chọn từ danh sách"
          title="Chọn từ danh sách (Alt+↓)"
          onMouseDown={(e) => {
            e.preventDefault();
            e.stopPropagation();
            p.onDvList?.((e.currentTarget as HTMLElement).getBoundingClientRect());
          }}
        >
          ▾
        </button>,
      );
    }
    if (fillPreview) {
      const fr = rangeRect(fillPreview, q);
      if (fr) items.push(<div key={`fill${qi}`} className="xs-fillpreview" style={fr} />);
    }
    const sr = rangeRect(sel.range, q);
    if (sr && !editing && !p.formatPainter) {
      items.push(
        <div
          key={`h${qi}`}
          className="xs-fillhandle"
          style={{ left: sr.left + sr.width - 4, top: sr.top + sr.height - 4 }}
          title="Kéo để điền"
          onMouseDown={(e) => {
            e.preventDefault();
            e.stopPropagation();
            startDrag("fill", { r: sel.range.r2, c: sel.range.c2 });
          }}
        />,
      );
    }
    return items;
  };

  // Ô sửa (cũng là "phím chìm" nhận gõ/IME khi chưa sửa).
  const editorBox = (() => {
    const er = editing ? { r1: editing.r, c1: editing.c, r2: editing.r, c2: editing.c } : activeRange;
    const v = L.rowVis[er.r1];
    if (v === undefined || v < 0) return { left: -1000, top: 0, width: 10, height: 10 };
    const q = qs.find((qq) => v >= qq.v0 && v <= qq.v1 && er.c1 >= qq.c0 && er.c1 <= qq.c1) ?? qs[0];
    const m = merges.masters.get(key(er.r1, er.c1));
    const c2 = m ? m.c2 : er.c1;
    const vEnd = m && L.rowVis[m.r2] >= 0 ? L.rowVis[m.r2] : v;
    return {
      left: L.colLefts[er.c1] - q.effX,
      top: L.rowTops[v] - q.effY,
      width: L.colLefts[c2 + 1] - L.colLefts[er.c1],
      height: L.rowTops[vEnd + 1] - L.rowTops[v],
    };
  })();

  /* ---------- Tiêu đề hàng/cột ---------- */
  const selCols = (c: number) => c >= sel.range.c1 && c <= sel.range.c2;
  const selRows = (r: number) => r >= sel.range.r1 && r <= sel.range.r2;
  const fullCols = sel.range.r1 === 0 && sel.range.r2 >= sheet.rowCount - 1;
  const fullRows = sel.range.c1 === 0 && sel.range.c2 >= sheet.colCount - 1;

  const colHeaders = qs.filter((q) => q.y === 0 || q === qs[0]).filter((q, i, arr) => arr.findIndex((x) => x.c0 === q.c0 && x.effX === q.effX) === i);
  const rowHeaders = qs.filter((q, i, arr) => arr.findIndex((x) => x.v0 === q.v0 && x.effY === q.effY) === i);

  const resizeStart = (e: React.MouseEvent, c: number) => {
    e.preventDefault();
    e.stopPropagation();
    const startX = e.clientX;
    const startW = (sheet.colWidths[c] ?? DEFAULT_COL_PX);
    const guide = document.createElement("div");
    const move = (ev: MouseEvent) => {
      const w = Math.max(16, startW + (ev.clientX - startX) / L.zoom);
      guide.dataset.w = String(Math.round(w));
    };
    const up = (ev: MouseEvent) => {
      window.removeEventListener("mousemove", move);
      window.removeEventListener("mouseup", up);
      const w = Math.max(16, Math.round(startW + (ev.clientX - startX) / L.zoom));
      if (w !== startW) p.onColResize(c, w);
    };
    window.addEventListener("mousemove", move);
    window.addEventListener("mouseup", up);
  };

  const filterCols = p.filter ? (c: number) => c >= p.filter!.c1 && c <= p.filter!.c2 : () => false;

  return (
    <div className="xs-grid" style={{ ["--xs-zoom" as string]: L.zoom } as CSSProperties} onContextMenu={p.onContextMenu}>
      <div
        className="xs-corner"
        role="button"
        aria-label="Chọn tất cả"
        title="Chọn tất cả (Ctrl+A)"
        onMouseDown={(e) => {
          e.preventDefault();
          p.onSelect({ r: 0, c: 0, range: { r1: 0, c1: 0, r2: sheet.rowCount - 1, c2: sheet.colCount - 1 } });
          p.sinkRef.current?.focus();
        }}
      />
      <div className="xs-colheads" style={{ left: ROW_HEADER_W, height: COL_HEADER_H }}>
        {colHeaders.map((q, qi) => (
          <div key={qi} className="xs-hclip" style={{ left: q.x, width: q.w, height: COL_HEADER_H }}>
            {Array.from({ length: Math.max(0, q.c1 - q.c0 + 1) }, (_, i) => {
              const c = q.c0 + i;
              const left = L.colLefts[c] - q.effX - q.x;
              const w = L.colLefts[c + 1] - L.colLefts[c];
              const fc = p.filter?.cols[c];
              const activeF = !!fc && (fc.values !== null || fc.contains.trim() !== "");
              return (
                <div
                  key={c}
                  className={`xs-colhead${selCols(c) ? (fullCols ? " is-full" : " is-sel") : ""}`}
                  style={{ left, width: w }}
                  onMouseDown={(e) => {
                    e.preventDefault();
                    if (e.shiftKey) p.onSelect({ r: 0, c: sel.c, range: normRange({ r1: 0, c1: sel.c, r2: sheet.rowCount - 1, c2: c }) });
                    else p.onSelect({ r: 0, c, range: { r1: 0, c1: c, r2: sheet.rowCount - 1, c2: c } });
                    p.sinkRef.current?.focus();
                    startDrag("cols", { r: 0, c });
                  }}
                >
                  <span>{colName(c)}</span>
                  {filterCols(c) && (
                    <button
                      type="button"
                      className={`xs-filterbtn${activeF ? " is-on" : ""}`}
                      aria-label={`Lọc cột ${colName(c)}`}
                      title={activeF ? "Đang lọc — bấm để sửa" : "Lọc"}
                      onMouseDown={(e) => e.stopPropagation()}
                      onClick={(e) => p.onFilterButton(c, (e.currentTarget as HTMLElement).getBoundingClientRect())}
                    >
                      <Icon name={activeF ? "filter" : "down"} size={11} />
                    </button>
                  )}
                  <div className="xs-colresize" onMouseDown={(e) => resizeStart(e, c)} onDoubleClick={() => p.onColResize(c, DEFAULT_COL_PX)} />
                </div>
              );
            })}
          </div>
        ))}
      </div>
      <div className="xs-rowheads" style={{ top: COL_HEADER_H, width: ROW_HEADER_W }}>
        {rowHeaders.map((q, qi) => (
          <div key={qi} className="xs-hclip" style={{ top: q.y, height: q.h, width: ROW_HEADER_W }}>
            {Array.from({ length: Math.max(0, q.v1 - q.v0 + 1) }, (_, i) => {
              const v = q.v0 + i;
              const r = L.rowMap[v];
              const top = L.rowTops[v] - q.effY - q.y;
              const prevHidden = v > 0 && L.rowMap[v - 1] !== r - 1;
              return (
                <div
                  key={r}
                  className={`xs-rowhead${selRows(r) ? (fullRows ? " is-full" : " is-sel") : ""}${prevHidden ? " has-hidden-above" : ""}`}
                  style={{ top, height: L.rowTops[v + 1] - L.rowTops[v] }}
                  onMouseDown={(e) => {
                    e.preventDefault();
                    if (e.shiftKey) p.onSelect({ r: sel.r, c: 0, range: normRange({ r1: sel.r, c1: 0, r2: r, c2: sheet.colCount - 1 }) });
                    else p.onSelect({ r, c: 0, range: { r1: r, c1: 0, r2: r, c2: sheet.colCount - 1 } });
                    p.sinkRef.current?.focus();
                    startDrag("rows", { r, c: 0 });
                  }}
                >
                  {r + 1}
                </div>
              );
            })}
          </div>
        ))}
      </div>
      <div className="xs-body" style={{ left: ROW_HEADER_W, top: COL_HEADER_H }}>
        <div className={`xs-cells${p.showGrid ? " has-grid" : ""}`} style={{ width: view.w, height: view.h }}>
          {qs.map((q, qi) => (
            <div
              key={qi}
              className="xs-quad"
              style={{
                left: q.x,
                top: q.y,
                width: q.w,
                height: q.h,
                backgroundSize: `auto`,
                ...gridBg(q),
              }}
            >
              {p.showGrid && <GridLines q={q} L={L} />}
              {renderCells(q, qi)}
            </div>
          ))}
          {L.frozenRows > 0 && <div className="xs-freeze-h" style={{ top: Math.min(L.frozenH, view.h) - 1 }} />}
          {L.frozenCols > 0 && <div className="xs-freeze-v" style={{ left: Math.min(L.frozenW, view.w) - 1 }} />}
        </div>
        <div className={`xs-scroller${p.formatPainter ? " is-painter" : ""}`} ref={scroller} onScroll={onScroll} onMouseDown={onMouseDown} onDoubleClick={(e) => {
          const pt = point(e);
          if (pt.x >= view.w || pt.y >= view.h) return;
          const h = hit(pt.x, pt.y);
          p.onCellDoubleClick(h.r, h.c);
        }}>
          <div style={{ width: L.totalW + 40, height: L.totalH + 40 }} />
        </div>
        <div className="xs-overlay" style={{ width: view.w, height: view.h }}>
          {qs.map((q, qi) => (
            <div key={qi} className="xs-quad" style={{ left: q.x, top: q.y, width: q.w, height: q.h }}>
              {renderOverlay(q, qi)}
            </div>
          ))}
          <textarea
            ref={p.sinkRef}
            className={`xs-editor${editing && editing.source === "cell" ? " is-editing" : ""}`}
            style={{
              left: editorBox.left,
              top: editorBox.top,
              minWidth: editorBox.width,
              width: editing ? Math.max(editorBox.width, Math.min(480, (editing.text.length + 2) * 7.5 * L.zoom)) : editorBox.width,
              height: editorBox.height,
              fontSize: `${13 * L.zoom}px`,
            }}
            spellCheck={false}
            autoComplete="off"
            aria-label="Ô đang chọn"
            {...p.sinkProps}
          />
        </div>
        {p.charts && p.charts.length > 0 && p.chartSvg && (
          <ChartsLayer p={p} L={L} scroll={scroll} view={view} scroller={scroller} />
        )}
      </div>
    </div>
  );
}

/* ---------- Lớp biểu đồ ---------- */

type Box = { x1: number; y1: number; x2: number; y2: number };

function rowTopOf(L: Layout, r: number): number {
  if (r < L.rowVis.length) {
    for (let i = r; i < Math.min(L.rowVis.length, r + 2000); i++) if (L.rowVis[i] >= 0) return L.rowTops[L.rowVis[i]];
    return L.totalH;
  }
  return L.totalH + (r - L.rowVis.length) * 22 * L.zoom;
}
function colLeftOf(L: Layout, c: number): number {
  if (c < L.colLefts.length) return L.colLefts[c];
  return L.totalW + (c - (L.colLefts.length - 1)) * DEFAULT_COL_PX * L.zoom;
}
function cellAt(L: Layout, x: number, y: number): { r: number; c: number } {
  const c = Math.max(0, Math.min(L.colLefts.length - 2, bsearch(L.colLefts, Math.max(0, x))));
  const v = Math.max(0, Math.min(L.rowMap.length - 1, bsearch(L.rowTops, Math.max(0, y))));
  return { r: L.rowMap[v] ?? 0, c };
}

function ChartsLayer({ p, L, scroll, view, scroller }: { p: GridProps; L: Layout; scroll: { x: number; y: number }; view: { w: number; h: number }; scroller: React.RefObject<HTMLDivElement> }) {
  const [drag, setDrag] = useState<{ id: string; box: Box } | null>(null);
  const boxOf = (ch: ChartModel): Box => ({ x1: colLeftOf(L, ch.anchor.from.c), y1: rowTopOf(L, ch.anchor.from.r), x2: colLeftOf(L, ch.anchor.to.c), y2: rowTopOf(L, ch.anchor.to.r) });
  const start = (e: React.MouseEvent, ch: ChartModel, handle: string | null) => {
    e.preventDefault();
    e.stopPropagation();
    p.onChartSelect?.(ch.id);
    if (p.chartsReadOnly) return;
    const b0 = boxOf(ch);
    const sx = e.clientX;
    const sy = e.clientY;
    let cur = b0;
    const move = (ev: MouseEvent) => {
      const dx = ev.clientX - sx;
      const dy = ev.clientY - sy;
      const b = { ...b0 };
      if (!handle) {
        b.x1 += dx; b.x2 += dx; b.y1 += dy; b.y2 += dy;
      } else {
        if (handle.includes("w")) b.x1 = Math.min(b0.x2 - 40, b0.x1 + dx);
        if (handle.includes("e")) b.x2 = Math.max(b0.x1 + 40, b0.x2 + dx);
        if (handle.includes("n")) b.y1 = Math.min(b0.y2 - 30, b0.y1 + dy);
        if (handle.includes("s")) b.y2 = Math.max(b0.y1 + 30, b0.y2 + dy);
      }
      if (b.x1 < 0) { b.x2 -= b.x1; b.x1 = 0; }
      if (b.y1 < 0) { b.y2 -= b.y1; b.y1 = 0; }
      cur = b;
      setDrag({ id: ch.id, box: b });
    };
    const up = () => {
      window.removeEventListener("mousemove", move);
      window.removeEventListener("mouseup", up);
      setDrag(null);
      if (cur === b0) return;
      const from = cellAt(L, cur.x1 + 1, cur.y1 + 1);
      let to: { r: number; c: number };
      if (!handle) to = { r: from.r + (ch.anchor.to.r - ch.anchor.from.r), c: from.c + (ch.anchor.to.c - ch.anchor.from.c) };
      else {
        const t = cellAt(L, cur.x2 - 1, cur.y2 - 1);
        to = { r: Math.max(from.r + 1, t.r + 1), c: Math.max(from.c + 1, t.c + 1) };
      }
      if (from.r !== ch.anchor.from.r || from.c !== ch.anchor.from.c || to.r !== ch.anchor.to.r || to.c !== ch.anchor.to.c) p.onChartAnchor?.(ch.id, { from, to });
    };
    window.addEventListener("mousemove", move);
    window.addEventListener("mouseup", up);
  };
  return (
    <div className="xs-charts" style={{ width: view.w, height: view.h }}>
      {p.charts!.map((ch) => {
        const b = drag?.id === ch.id ? drag.box : boxOf(ch);
        const left = b.x1 - scroll.x;
        const top = b.y1 - scroll.y;
        const w = Math.max(40, b.x2 - b.x1);
        const h = Math.max(30, b.y2 - b.y1);
        if (left > view.w || top > view.h || left + w < 0 || top + h < 0) return null;
        const selected = p.selectedChart === ch.id;
        return (
          <div
            key={ch.id}
            className={`xs-chart${selected ? " is-selected" : ""}`}
            style={{ left, top, width: w, height: h }}
            role="img"
            aria-label={`Biểu đồ${ch.title ? `: ${ch.title}` : ""}`}
            tabIndex={0}
            onMouseDown={(e) => start(e, ch, null)}
            onWheel={(e) => scroller.current?.scrollBy({ left: e.deltaX, top: e.deltaY })}
            onKeyDown={(e) => {
              if (e.key === "Escape") p.onChartSelect?.(null);
            }}
          >
            <div className="xs-chart-svg" dangerouslySetInnerHTML={{ __html: p.chartSvg!(ch, w, h) }} />
            {selected && !p.chartsReadOnly &&
              ["nw", "n", "ne", "e", "se", "s", "sw", "w"].map((hd) => (
                <span key={hd} className={`xs-chandle is-${hd}`} onMouseDown={(e) => start(e, ch, hd)} />
              ))}
          </div>
        );
      })}
    </div>
  );
}

function GridLines({ q, L }: { q: Quad; L: Layout }) {
  // Vẽ đường lưới bằng một SVG nhẹ cho vùng hiển thị.
  const xs: number[] = [];
  for (let c = q.c0; c <= q.c1 + 1 && c < L.colLefts.length; c++) xs.push(L.colLefts[c] - q.effX - q.x - 0.5);
  const ys: number[] = [];
  for (let v = q.v0; v <= q.v1 + 1 && v < L.rowTops.length; v++) ys.push(L.rowTops[v] - q.effY - q.y - 0.5);
  const d = xs.map((x) => `M${x} 0V${q.h}`).join("") + ys.map((y) => `M0 ${y}H${q.w}`).join("");
  return (
    <svg className="xs-gridlines" width={q.w} height={q.h} aria-hidden="true">
      <path d={d} />
    </svg>
  );
}
