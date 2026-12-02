import { memo, useEffect, useRef, useState } from "react";
import { vnFindAll } from "@taki/vn-tools";
import type { Annotation, ExistingAnnotation } from "@taki/pdf-ops";
import { pdfjs, renderPage, type PDFDocumentProxy, type PageSize } from "./pdfjs";
import { ANNOT_COLORS, type Tool } from "./model";
import { EditLayer, type EditLayerProps } from "./EditLayer";

export interface PageViewProps {
  pdf: PDFDocumentProxy;
  version: number;
  index: number;
  size: PageSize;
  scale: number;
  tool: Tool;
  colorIdx: number;
  readOnly: boolean;
  query: string;
  /** Thứ tự kết quả hiện tại trên trang này (-1 nếu không ở trang này). */
  currentHit: number;
  existing: ExistingAnnotation[];
  selected: boolean;
  onAnnot: (a: Annotation[]) => void;
  onErase: (a: ExistingAnnotation) => void;
  onNoText: (index: number, noText: boolean) => void;
  registerEl: (index: number, el: HTMLDivElement | null) => void;
  /** Vùng che đang chờ áp dụng trên trang này (tọa độ PDF). */
  boxes?: { x: number; y: number; width: number; height: number }[];
  /** Khung trường biểu mẫu trên trang (tọa độ PDF) — hiện khi bảng Biểu mẫu mở. */
  fields?: { name: string; rect: [number, number, number, number] }[];
  onRegion?: (page: number, rect: { x: number; y: number; width: number; height: number }) => void;
  onPoint?: (page: number, pt: { x: number; y: number }) => void;
  onRemoveBox?: (page: number, i: number) => void;
  /** PDF-04: đối tượng của trang này khi đang ở công cụ “Sửa nội dung”. */
  edit?: Omit<EditLayerProps, "cssRect" | "toPdf" | "pageW" | "pageH">;
}

type Pt = { x: number; y: number };

export const PageView = memo(function PageView(p: PageViewProps) {
  const wrap = useRef<HTMLDivElement>(null);
  const canvas = useRef<HTMLCanvasElement>(null);
  const textLayerEl = useRef<HTMLDivElement>(null);
  const [visible, setVisible] = useState(false);
  const [textReady, setTextReady] = useState(0);
  const [noText, setNoText] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [drag, setDrag] = useState<{ a: Pt; b: Pt } | null>(null);
  const [stroke, setStroke] = useState<Pt[] | null>(null);
  const [noteDraft, setNoteDraft] = useState<{ x: number; y: number; text: string } | null>(null);
  const textDivs = useRef<HTMLElement[]>([]);
  const textStrs = useRef<string[]>([]);
  const vpRef = useRef<ReturnType<import("pdfjs-dist").PDFPageProxy["getViewport"]> | null>(null);

  const w = Math.floor(p.size.width * p.scale);
  const h = Math.floor(p.size.height * p.scale);

  useEffect(() => {
    p.registerEl(p.index, wrap.current);
    return () => p.registerEl(p.index, null);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [p.index]);

  // Chỉ dựng trang khi gần vùng nhìn thấy; giải phóng khi ra xa (không decode toàn bộ).
  useEffect(() => {
    const el = wrap.current;
    if (!el) return;
    // root = vùng cuộn gần nhất để rootMargin có hiệu lực (dựng trước các trang sắp hiện).
    const root = el.closest<HTMLElement>(".pf-scroll");
    const io = new IntersectionObserver((entries) => entries.forEach((e) => setVisible(e.isIntersecting)), { root, rootMargin: "800px 0px" });
    io.observe(el);
    return () => io.disconnect();
  }, []);

  useEffect(() => {
    if (!visible) {
      if (canvas.current) {
        canvas.current.width = 0;
        canvas.current.height = 0;
      }
      if (textLayerEl.current) textLayerEl.current.innerHTML = "";
      textDivs.current = [];
      return;
    }
    let cancelled = false;
    let cancelRender: (() => void) | null = null;
    let textLayer: InstanceType<typeof pdfjs.TextLayer> | null = null;
    (async () => {
      try {
        const page = await p.pdf.getPage(p.index + 1);
        if (cancelled) return;
        const vp = page.getViewport({ scale: p.scale });
        vpRef.current = vp;
        const r = renderPage(page, canvas.current!, p.scale);
        cancelRender = r.cancel;
        const tc = await page.getTextContent();
        if (cancelled) return;
        const hasText = tc.items.some((it) => "str" in it && it.str.trim().length > 0);
        setNoText(!hasText);
        p.onNoText(p.index, !hasText);
        const tl = textLayerEl.current!;
        tl.innerHTML = "";
        tl.style.setProperty("--scale-factor", String(p.scale));
        textLayer = new pdfjs.TextLayer({ textContentSource: tc, container: tl, viewport: vp });
        await textLayer.render();
        if (cancelled) return;
        textDivs.current = textLayer.textDivs as HTMLElement[];
        textStrs.current = textLayer.textContentItemsStr as string[];
        setTextReady((n) => n + 1);
        await r.promise;
        setError(null);
      } catch (e) {
        if (!cancelled) setError(String((e as Error)?.message ?? e));
      }
    })();
    return () => {
      cancelled = true;
      cancelRender?.();
      textLayer?.cancel();
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [visible, p.pdf, p.version, p.scale, p.index]);

  // Đánh dấu kết quả tìm kiếm trên lớp chữ.
  useEffect(() => {
    let ord = 0;
    textDivs.current.forEach((div, i) => {
      div.classList.remove("pf-hit", "pf-hit-cur");
      if (!p.query) return;
      const n = vnFindAll(textStrs.current[i] ?? "", p.query).length;
      if (!n) return;
      div.classList.add("pf-hit");
      if (p.currentHit >= ord && p.currentHit < ord + n) {
        div.classList.add("pf-hit-cur");
        div.scrollIntoView({ block: "center", inline: "nearest" });
      }
      ord += n;
    });
  }, [p.query, p.currentHit, textReady]);

  const local = (e: { clientX: number; clientY: number }): Pt => {
    const r = wrap.current!.getBoundingClientRect();
    return { x: e.clientX - r.left, y: e.clientY - r.top };
  };
  const toPdf = (pt: Pt): Pt => {
    const vp = vpRef.current;
    if (!vp) return pt;
    const [x, y] = vp.convertToPdfPoint(pt.x, pt.y) as [number, number];
    return { x, y };
  };
  const pdfRect = (a: Pt, b: Pt) => {
    const pa = toPdf(a), pb = toPdf(b);
    return { x: Math.min(pa.x, pb.x), y: Math.min(pa.y, pb.y), width: Math.abs(pa.x - pb.x), height: Math.abs(pa.y - pb.y) };
  };
  const color = ANNOT_COLORS[p.colorIdx]?.rgb;
  // Hình và nét bút dùng đỏ khi đang chọn màu tô sáng mặc định (vàng khó thấy trên giấy trắng).
  const strokeIdx = p.colorIdx === 0 ? 4 : p.colorIdx;
  const strokeColor = ANNOT_COLORS[strokeIdx].rgb;

  // Tô sáng / gạch chân từ vùng chọn văn bản.
  const onMouseUp = () => {
    if (p.readOnly || (p.tool !== "highlight" && p.tool !== "underline")) return;
    const sel = window.getSelection();
    if (!sel || sel.isCollapsed || !wrap.current) return;
    const pr = wrap.current.getBoundingClientRect();
    const rects: { x: number; y: number; width: number; height: number }[] = [];
    for (let i = 0; i < sel.rangeCount; i++) {
      for (const cr of sel.getRangeAt(i).getClientRects()) {
        if (cr.width < 1 || cr.height < 1) continue;
        if (cr.right < pr.left || cr.left > pr.right || cr.bottom < pr.top || cr.top > pr.bottom) continue;
        rects.push(pdfRect({ x: cr.left - pr.left, y: cr.top - pr.top }, { x: cr.right - pr.left, y: cr.bottom - pr.top }));
      }
    }
    sel.removeAllRanges();
    if (rects.length) p.onAnnot([{ type: p.tool, page: p.index, rects, color, opacity: p.tool === "highlight" ? 0.45 : 1 }]);
  };

  const overlayActive = !p.readOnly && (p.tool === "note" || p.tool === "rect" || p.tool === "ink" || p.tool === "eraser" || p.tool === "redact" || p.tool === "sign");
  /** Hình chữ nhật PDF → khung CSS trên trang (dùng viewport hiện tại, tính cả /Rotate). */
  const cssRect = (r: { x: number; y: number; width: number; height: number }) => {
    const vp = vpRef.current;
    if (!vp) return null;
    const [x1, y1, x2, y2] = vp.convertToViewportRectangle([r.x, r.y, r.x + r.width, r.y + r.height]) as number[];
    return { left: Math.min(x1, x2), top: Math.min(y1, y2), width: Math.abs(x2 - x1), height: Math.abs(y2 - y1) };
  };

  const onPointerDown = (e: React.PointerEvent) => {
    if (!overlayActive || e.button !== 0) return;
    const pt = local(e);
    if (p.tool === "note") {
      setNoteDraft({ ...pt, text: "" });
      return;
    }
    if (p.tool === "sign") {
      p.onPoint?.(p.index, toPdf(pt));
      return;
    }
    if (p.tool === "eraser") {
      const q = toPdf(pt);
      const hit = [...p.existing].reverse().find((a) => q.x >= a.rect[0] - 2 && q.x <= a.rect[2] + 2 && q.y >= a.rect[1] - 2 && q.y <= a.rect[3] + 2);
      if (hit) p.onErase(hit);
      return;
    }
    (e.target as HTMLElement).setPointerCapture(e.pointerId);
    if (p.tool === "rect" || p.tool === "redact") setDrag({ a: pt, b: pt });
    if (p.tool === "ink") setStroke([pt]);
  };
  const onPointerMove = (e: React.PointerEvent) => {
    if (drag) setDrag({ a: drag.a, b: local(e) });
    if (stroke) setStroke([...stroke, local(e)]);
  };
  const onPointerUp = () => {
    if (drag) {
      if (Math.abs(drag.a.x - drag.b.x) > 4 && Math.abs(drag.a.y - drag.b.y) > 4) {
        if (p.tool === "redact") p.onRegion?.(p.index, pdfRect(drag.a, drag.b));
        else p.onAnnot([{ type: "square", page: p.index, rect: pdfRect(drag.a, drag.b), color: strokeColor, borderWidth: 2 }]);
      }
      setDrag(null);
    }
    if (stroke) {
      if (stroke.length > 1) p.onAnnot([{ type: "ink", page: p.index, strokes: [stroke.map(toPdf)], color: strokeColor, borderWidth: 2 }]);
      setStroke(null);
    }
  };

  const saveNote = () => {
    if (!noteDraft) return;
    const text = noteDraft.text.trim();
    if (text) {
      const q = toPdf(noteDraft);
      p.onAnnot([{ type: "note", page: p.index, x: q.x, y: q.y, contents: text, color }]);
    }
    setNoteDraft(null);
  };

  return (
    <div
      ref={wrap}
      className={`pf-page ${p.selected ? "is-current" : ""} pf-tool-${p.tool}`}
      style={{ width: w, height: h }}
      data-page={p.index + 1}
      aria-label={`Trang ${p.index + 1}`}
      role="region"
      onMouseUp={onMouseUp}
    >
      <canvas ref={canvas} className="pf-canvas" aria-hidden="true" />
      <div ref={textLayerEl} className="textLayer pf-textlayer" />
      {noText && visible && (
        <div className="pf-notext" role="note">
          Trang {p.index + 1} không có lớp chữ (có thể là bản scan) — dùng “OCR” để nhận dạng chữ (chạy trên máy, không sửa tệp gốc).
        </div>
      )}
      {error && <div className="pf-page-error" role="alert">Không dựng được trang {p.index + 1}: {error}</div>}
      <div className={`pf-overlay ${overlayActive ? "is-active" : ""}`} onPointerDown={onPointerDown} onPointerMove={onPointerMove} onPointerUp={onPointerUp}>
        {drag && (
          <div className={`pf-drag ${p.tool === "redact" ? "is-redact" : ""}`} style={{ left: Math.min(drag.a.x, drag.b.x), top: Math.min(drag.a.y, drag.b.y), width: Math.abs(drag.a.x - drag.b.x), height: Math.abs(drag.a.y - drag.b.y), borderColor: p.tool === "redact" ? undefined : ANNOT_COLORS[strokeIdx].css }} />
        )}
        {stroke && (
          <svg className="pf-ink" width={w} height={h}>
            <polyline points={stroke.map((s) => `${s.x},${s.y}`).join(" ")} fill="none" stroke={ANNOT_COLORS[strokeIdx].css} strokeWidth={2 * p.scale} strokeLinecap="round" strokeLinejoin="round" />
          </svg>
        )}
      </div>
      {visible && textReady >= 0 &&
        p.boxes?.map((b, i) => {
          const c = cssRect(b);
          return c ? (
            <div key={`rd${i}`} className="pf-redbox" style={c} title="Vùng sẽ bị che (chưa áp dụng)">
              {!p.readOnly && (
                <button type="button" className="pf-redbox-x" aria-label="Bỏ vùng che" onPointerDown={(e) => e.stopPropagation()} onClick={() => p.onRemoveBox?.(p.index, i)}>
                  ×
                </button>
              )}
            </div>
          ) : null;
        })}
      {visible &&
        p.fields?.map((f, i) => {
          const c = cssRect({ x: f.rect[0], y: f.rect[1], width: f.rect[2] - f.rect[0], height: f.rect[3] - f.rect[1] });
          return c ? <div key={`fd${i}`} className="pf-fieldbox" style={c} title={`Trường: ${f.name}`} aria-hidden="true" /> : null;
        })}
      {visible && p.tool === "edit" && p.edit && (
        <EditLayer {...p.edit} cssRect={(b) => cssRect({ x: b.x0, y: b.y0, width: b.x1 - b.x0, height: b.y1 - b.y0 })} toPdf={toPdf} pageW={w} pageH={h} />
      )}
      {noteDraft && (
        <div className="pf-notepop" style={{ left: Math.min(noteDraft.x, w - 240), top: Math.min(noteDraft.y, h - 150) }} onPointerDown={(e) => e.stopPropagation()}>
          <textarea
            autoFocus
            aria-label="Nội dung ghi chú"
            placeholder="Nhập ghi chú…"
            value={noteDraft.text}
            onChange={(e) => setNoteDraft({ ...noteDraft, text: e.target.value })}
            onKeyDown={(e) => {
              if (e.key === "Escape") setNoteDraft(null);
              if (e.key === "Enter" && (e.ctrlKey || e.metaKey)) saveNote();
            }}
          />
          <div className="pf-notepop-actions">
            <button type="button" className="tk-btn" onClick={() => setNoteDraft(null)}>Hủy</button>
            <button type="button" className="tk-btn tk-btn-primary" onClick={saveNote}>Thêm ghi chú</button>
          </div>
        </div>
      )}
      <div className="pf-pageno" aria-hidden="true">{p.index + 1}</div>
    </div>
  );
});

/** Ảnh thu nhỏ trang, dựng lười khi xuất hiện. */
export const Thumb = memo(function Thumb({ pdf, version, index, size, width }: { pdf: PDFDocumentProxy; version: number; index: number; size: PageSize; width: number }) {
  const ref = useRef<HTMLCanvasElement>(null);
  const box = useRef<HTMLDivElement>(null);
  const [visible, setVisible] = useState(false);
  const scale = width / size.width;
  useEffect(() => {
    const el = box.current;
    if (!el) return;
    const root = el.closest<HTMLElement>(".pf-panel-body, .pf-org-grid");
    const io = new IntersectionObserver((es) => es.forEach((e) => setVisible(e.isIntersecting)), { root, rootMargin: "300px 0px" });
    io.observe(el);
    return () => io.disconnect();
  }, []);
  useEffect(() => {
    if (!visible) return;
    let cancel: (() => void) | null = null;
    let dead = false;
    pdf.getPage(index + 1).then((page) => {
      if (dead || !ref.current) return;
      const r = renderPage(page, ref.current, scale);
      cancel = r.cancel;
      r.promise.catch(() => undefined);
    }, () => undefined);
    return () => {
      dead = true;
      cancel?.();
    };
  }, [visible, pdf, version, index, scale]);
  return (
    <div ref={box} className="pf-thumbbox" style={{ width, height: Math.round(size.height * scale) }}>
      <canvas ref={ref} aria-hidden="true" />
    </div>
  );
});
