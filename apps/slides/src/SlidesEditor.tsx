import { forwardRef, memo, useCallback, useEffect, useImperativeHandle, useMemo, useRef, useState } from "react";
import { renderToStaticMarkup } from "react-dom/server";
import { EMU_PER_INCH, loadPptx, newDeck, newId, readPart, sampleChart, savePptx, themedShape, type ChartModel, type Deck, type Para, type PptxHandle, type PptxWarning, type Run, type Shape, type Slide } from "@taki/pptx-engine";
import { TakiError } from "@taki/core";
import { Banner, Icon, isComposing, printDocument, type EditorHandle, type EditorProps } from "@taki/ui";
import type { DesignState, FormatState, SlideActions } from "./actions";
import { ChartDialog } from "./ChartDialog";
import { Canvas } from "./Canvas";
import { FormatPanel } from "./FormatPanel";
import { alignShapes, allRuns, commonRunValue, distributeShapes, dropStaleRefs, duplicateSlide, mapParas, mapRuns, mapSlides, moveSlides, newSlide, overflowingShapes, reorderLayers, resizeDeck, SLIDE_SIZES, updateShapes, updateSlide, EMU_PER_CM } from "./ops";
import { Present, transitionStyle } from "./Present";
import { px, ScaledSlide, SlideView } from "./render";
import { domToParagraphs, sameParagraphs } from "./richtext";
import { Ribbon, SIZES } from "./Ribbon";

const WARN_TEXT: Record<PptxWarning, string> = {
  masterNotes: "Ghi chú dùng mẫu ghi chú riêng của tệp; vẫn sửa được ở khung ghi chú dưới slide.",
  media: "Video/âm thanh hiển thị khung giữ chỗ và phát được khi trình chiếu; được giữ nguyên khi lưu.",
  charts: "Biểu đồ cột/thanh/đường/tròn/vùng hiển thị và sửa dữ liệu được; loại biểu đồ khác chỉ xem, giữ nguyên khi lưu.",
  transitions: "Hiệu ứng chuyển trang chạy khi trình chiếu; loại chưa hỗ trợ được xem trước dạng mờ dần và giữ nguyên khi lưu.",
  animations: "Hoạt ảnh được giữ nguyên trong tệp (xem danh sách ở tab Hoạt ảnh) nhưng chưa chạy khi trình chiếu.",
  hiddenSlides: "Bản trình chiếu có slide ẩn (bỏ qua khi trình chiếu và khi xuất PDF).",
  smartArt: "SmartArt hiển thị dạng khung giữ chỗ, được giữ nguyên khi lưu.",
  customGeometry: "Có hình vẽ tùy biến chưa hỗ trợ sửa; được giữ nguyên khi lưu.",
  groups: "Nhóm đối tượng hiển thị đầy đủ nhưng chưa sửa được từng phần; được giữ nguyên khi lưu.",
  tables: "Bảng hiển thị và di chuyển được; nội dung ô chưa sửa được trong bản này.",
};

const ZOOMS = [0.25, 0.33, 0.5, 0.67, 0.75, 0.9, 1, 1.25, 1.5, 2, 3];

const Thumb = memo(function Thumb({ slide, deck, width }: { slide: Slide; deck: Deck; width: number }) {
  return <ScaledSlide slide={slide} deck={deck} width={width} />;
}, (a, b) => a.slide === b.slide && a.width === b.width && a.deck.size === b.deck.size);

export const SlidesEditor = forwardRef<EditorHandle, EditorProps>(function SlidesEditor({ doc, host, active }, ref) {
  const [deck, setDeckState] = useState<Deck | null>(null);
  const [warnings, setWarnings] = useState<PptxWarning[]>([]);
  const [error, setError] = useState<string | null>(null);
  const [cur, setCur] = useState(0);
  const [slideSel, setSlideSel] = useState<Set<string>>(new Set());
  const [selection, setSelection] = useState<Set<string>>(new Set());
  const [editingId, setEditingId] = useState<string | null>(null);
  const [zoom, setZoom] = useState<number | "fit">("fit");
  const [fitZoom, setFitZoom] = useState(0.6);
  const [panel, setPanel] = useState(true);
  const [presenting, setPresenting] = useState<{ start: number; presenter?: boolean } | null>(null);
  const [showWarn, setShowWarn] = useState(true);
  const [chartDlg, setChartDlg] = useState<{ id: string | null; model: ChartModel } | null>(null);
  const [trPreview, setTrPreview] = useState(0);
  const bgInput = useRef<HTMLInputElement>(null);
  const bgAllRef = useRef(false);
  const handleRef = useRef<PptxHandle | null>(null);
  const deckRef = useRef<Deck | null>(null);
  const undoStack = useRef<Deck[]>([]);
  const redoStack = useRef<Deck[]>([]);
  const clip = useRef<Shape[]>([]);
  const editorRef = useRef<HTMLDivElement | null>(null);
  const canvasWrap = useRef<HTMLDivElement>(null);
  const fileInput = useRef<HTMLInputElement>(null);
  const dragKey = useRef<string | null>(null);
  const readOnly = doc.readOnly;

  // ---------- nạp ----------
  useEffect(() => {
    let alive = true;
    (async () => {
      try {
        const bytes = doc.bytes ?? (await newDeck());
        const r = await loadPptx(bytes);
        if (!alive) return;
        handleRef.current = r.handle;
        deckRef.current = r.deck;
        setDeckState(r.deck);
        setWarnings(r.warnings);
        setSlideSel(new Set(r.deck.slides[0] ? [r.deck.slides[0].key] : []));
      } catch (e) {
        if (alive) setError((e as Error).message || "Không đọc được tệp PPTX");
      }
    })();
    return () => {
      alive = false;
    };
  }, [doc.bytes]);

  const commit = useCallback(
    (next: Deck) => {
      const prev = deckRef.current;
      if (!prev || next === prev) return;
      undoStack.current.push(prev);
      if (undoStack.current.length > 200) undoStack.current.shift();
      redoStack.current = [];
      deckRef.current = next;
      setDeckState(next);
      host.changed();
    },
    [host],
  );

  const restore = (d: Deck) => {
    deckRef.current = d;
    setDeckState(d);
    setCur((c) => Math.min(c, Math.max(0, d.slides.length - 1)));
    setSelection(new Set());
    host.changed();
  };
  const undo = () => {
    if (editingId) {
      document.execCommand("undo");
      return;
    }
    const prev = undoStack.current.pop();
    if (!prev || !deckRef.current) return;
    redoStack.current.push(deckRef.current);
    restore(prev);
  };
  const redo = () => {
    if (editingId) {
      document.execCommand("redo");
      return;
    }
    const next = redoStack.current.pop();
    if (!next || !deckRef.current) return;
    undoStack.current.push(deckRef.current);
    restore(next);
  };

  // ---------- thu phóng vừa khung ----------
  useEffect(() => {
    const el = canvasWrap.current;
    if (!el || !deck) return;
    const calc = () => {
      const w = el.clientWidth - 64;
      const h = el.clientHeight - 64;
      setFitZoom(Math.max(0.1, Math.min(w / px(deck.size.cx), h / px(deck.size.cy))));
    };
    calc();
    const ro = new ResizeObserver(calc);
    ro.observe(el);
    return () => ro.disconnect();
  }, [deck?.size, deck === null]);
  const z = zoom === "fit" ? fitZoom : zoom;

  useEffect(() => {
    if (active && deck) host.setStatus(`Slide ${Math.min(cur + 1, deck.slides.length)} / ${deck.slides.length}${deck.slides[cur]?.hidden ? " · ẩn" : ""}`);
  }, [active, cur, deck, host]);

  // ---------- trợ giúp chọn ----------
  const slide = deck?.slides[cur];
  const selShapes = useMemo(() => (slide ? slide.shapes.filter((s) => selection.has(s.id)) : []), [slide, selection]);
  const textTargets = selShapes.filter((s) => s.editable && s.paragraphs && s.kind !== "line" && s.kind !== "image");

  /** Đọc đoạn hiện tại từ vùng đang sửa (không thoát chế độ sửa). null nếu không có gì khác so với model. */
  const readEditing = (): { id: string; paras: Para[] } | null => {
    if (!editingId || !editorRef.current) return null;
    const raw = slide?.shapes.find((x) => x.id === editingId);
    const s = raw && deck?.theme ? themedShape(raw, deck.theme) : raw;
    const first = s?.paragraphs?.[0]?.runs[0];
    const { text: _t, ...props } = first ?? { text: "" };
    const paras = domToParagraphs(editorRef.current, props);
    if (s && sameParagraphs(paras, s.paragraphs)) return null;
    return { id: editingId, paras: dropStaleRefs(paras, deck?.theme) };
  };

  /** Kết thúc chế độ sửa chữ, trả về đoạn đã đổi (null nếu không đổi — tránh đánh dấu thay đổi giả). */
  const flushEditing = (): { id: string; paras: Para[] } | null => {
    if (!editingId || !editorRef.current) return null;
    const f = readEditing();
    editorRef.current.dataset.skip = "1";
    setEditingId(null);
    return f;
  };

  const withFlushed = (fn: (d: Deck, ids: Set<string>) => Deck) => {
    const d0 = deckRef.current;
    if (!d0) return;
    const f = flushEditing();
    let d = d0;
    if (f) d = updateShapes(d, cur, [f.id], (s) => ({ ...s, paragraphs: f.paras }));
    const ids = new Set(f ? [f.id] : textTargets.map((s) => s.id));
    commit(fn(d, ids));
  };

  const fmt: FormatState = useMemo(() => {
    const ts = textTargets;
    const runs = ts.flatMap(allRuns).filter((r) => r.text !== "\n");
    const every = (k: keyof Run) => runs.length > 0 && runs.every((r) => !!r[k]);
    const paras = ts.flatMap((s) => s.paragraphs ?? []);
    const pv = <K extends keyof Para>(k: K) => {
      const vals = new Set(paras.map((p) => p[k]));
      return vals.size > 1 ? ("mixed" as const) : (paras[0]?.[k] as Para[K]);
    };
    const single = selShapes.length === 1 ? selShapes[0] : null;
    const color = commonRunValue(ts, "color", (s) => s.defaultColor);
    const hl = commonRunValue(ts, "highlight");
    const shapeTargets = selShapes.filter((s) => s.editable && (s.kind === "rect" || s.kind === "ellipse" || s.kind === "text" || s.kind === "line"));
    return {
      hasText: ts.length > 0,
      hasShape: shapeTargets.length > 0,
      count: selShapes.length,
      editing: !!editingId,
      font: commonRunValue(ts, "font", (s) => s.defaultFont) as string | "mixed" | undefined,
      sz: commonRunValue(ts, "sz", (s) => s.defaultSz) as number | "mixed" | undefined,
      b: every("b"),
      i: every("i"),
      u: every("u"),
      strike: every("strike"),
      color: color === "mixed" ? undefined : (color as string | undefined),
      highlight: hl === "mixed" ? undefined : (hl as string | undefined),
      align: pv("align"),
      bullet: pv("bullet"),
      lineSpacing: pv("lineSpacing"),
      spaceBefore: pv("spaceBefore") === "mixed" ? undefined : (pv("spaceBefore") as number | undefined),
      spaceAfter: pv("spaceAfter") === "mixed" ? undefined : (pv("spaceAfter") as number | undefined),
      anchor: ts[0]?.anchor,
      fill: shapeTargets[0]?.fill,
      line: shapeTargets[0]?.line,
      geo: single ? { x: single.x, y: single.y, w: single.w, h: single.h, rot: single.rot } : undefined,
      canEditGeo: !!single?.editable,
    };
  }, [textTargets, selShapes, editingId]);

  const select = (ids: string[]) => setSelection(new Set(ids));

  const goSlide = (i: number, mode: "single" | "toggle" | "range" = "single") => {
    if (!deck) return;
    const idx = Math.max(0, Math.min(deck.slides.length - 1, i));
    if (editingId) flushAndCommit();
    setSelection(new Set());
    if (mode === "toggle") {
      const n = new Set(slideSel);
      const k = deck.slides[idx].key;
      if (n.has(k) && n.size > 1) n.delete(k);
      else n.add(k);
      setSlideSel(n);
    } else if (mode === "range") {
      const [a, b] = [Math.min(cur, idx), Math.max(cur, idx)];
      setSlideSel(new Set(deck.slides.slice(a, b + 1).map((s) => s.key)));
    } else setSlideSel(new Set([deck.slides[idx].key]));
    setCur(idx);
  };

  const flushAndCommit = () => {
    const f = flushEditing();
    if (f && deckRef.current) commit(updateShapes(deckRef.current, cur, [f.id], (s) => ({ ...s, paragraphs: f.paras })));
  };

  const selectedSlideKeys = () => (slideSel.size ? slideSel : new Set(slide ? [slide.key] : []));

  /** Đặt đối tượng mới vào chỗ trống: thử giữa, phía dưới, phía trên rồi xếp lệch dần — tránh đè lên tiêu đề/phụ đề. */
  const centerBox = (w: number, h: number) => {
    const d = deckRef.current!;
    const shapes = d.slides[cur]?.shapes ?? [];
    const cx = Math.round((d.size.cx - w) / 2);
    const hit = (b: { x: number; y: number; w: number; h: number }) =>
      shapes.some((o) => b.x < o.x + o.w && b.x + b.w > o.x && b.y < o.y + Math.max(o.h, 1) && b.y + Math.max(b.h, 1) > o.y);
    const ys = [0.5, 0.75, 0.25, 0.88, 0.12].map((f) => Math.round(d.size.cy * f - h / 2));
    for (const y of ys) {
      const b = { x: cx, y: Math.max(0, Math.min(d.size.cy - h, y)), w, h };
      if (!hit(b)) return b;
    }
    const step = Math.round(0.25 * EMU_PER_INCH);
    const n = shapes.length % 8;
    return { x: Math.min(d.size.cx - w, cx + n * step), y: Math.min(d.size.cy - h, Math.round((d.size.cy - h) / 2) + n * step), w, h };
  };

  const addShape = (s: Shape, edit = false) => {
    if (!deckRef.current || !slide) return;
    commit(updateSlide(deckRef.current, cur, (sl) => ({ ...sl, shapes: [...sl.shapes, s] })));
    select([s.id]);
    if (edit) setTimeout(() => setEditingId(s.id), 0);
  };

  const pasteShapes = () => {
    if (!clip.current.length || !deckRef.current) return;
    const off = 0.2 * EMU_PER_INCH;
    const copies = clip.current.map((s) => ({ ...structuredClone(s), id: newId("sh"), spId: undefined, x: s.x + off, y: s.y + off, placeholder: undefined }));
    clip.current = copies.map((c) => structuredClone(c));
    commit(updateSlide(deckRef.current, cur, (sl) => ({ ...sl, shapes: [...sl.shapes, ...copies] })));
    select(copies.map((c) => c.id));
  };

  const copyable = () => selShapes.filter((s) => s.editable);

  const deleteShapes = () => {
    if (!deckRef.current || readOnly) return;
    const ids = new Set(selShapes.map((s) => s.id));
    if (!ids.size) return;
    commit(updateSlide(deckRef.current, cur, (sl) => ({ ...sl, shapes: sl.shapes.filter((s) => !ids.has(s.id)) })));
    setSelection(new Set());
  };

  const geoUpdate = (changes: Map<string, Partial<{ x: number; y: number; w: number; h: number; rot: number }>>) => {
    if (!deckRef.current || readOnly) return;
    commit(updateShapes(deckRef.current, cur, new Set(changes.keys()), (s) => ({ ...s, ...changes.get(s.id) })));
  };

  const actions: SlideActions = {
    runToggle(key) {
      if (editingId) {
        document.execCommand({ b: "bold", i: "italic", u: "underline", strike: "strikeThrough" }[key]);
        return;
      }
      const on = !fmt[key];
      withFlushed((d, ids) => updateShapes(d, cur, ids, (s) => mapRuns(s, (r) => ({ ...r, [key]: on ? true : false }))));
    },
    runSet(patch) {
      if (editingId && patch.color && Object.keys(patch).length === 1) {
        document.execCommand("foreColor", false, "#" + patch.color);
        return;
      }
      withFlushed((d, ids) => updateShapes(d, cur, ids, (s) => {
        const n0 = mapRuns(s, (r) => {
          const n = { ...r, ...patch };
          if ("highlight" in patch && patch.highlight === undefined) delete n.highlight;
          if (patch.color) delete n.colorRef;
          if (patch.font) delete n.fontRef;
          return n;
        });
        // Màu/phông mặc định của shape cũng thôi theo theme
        if (patch.color) delete n0.defaultColorRef;
        if (patch.font) delete n0.defaultFontRef;
        return n0;
      }));
    },
    fontStep(dir) {
      withFlushed((d, ids) =>
        updateShapes(d, cur, ids, (s) =>
          mapRuns(s, (r) => {
            const curSz = r.sz ?? s.defaultSz ?? 18;
            const next = dir > 0 ? SIZES.find((x) => x > curSz) ?? curSz + 8 : [...SIZES].reverse().find((x) => x < curSz) ?? Math.max(1, curSz - 1);
            return { ...r, sz: next };
          }),
        ),
      );
    },
    paraSet(patch) {
      withFlushed((d, ids) => updateShapes(d, cur, ids, (s) => mapParas(s, (p) => ({ ...p, ...patch }))));
    },
    indent(dir) {
      withFlushed((d, ids) => updateShapes(d, cur, ids, (s) => mapParas(s, (p) => ({ ...p, level: Math.max(0, Math.min(8, (p.level ?? 0) + dir)) || undefined }))));
    },
    anchor(a) {
      withFlushed((d, ids) => updateShapes(d, cur, ids, (s) => ({ ...s, anchor: a })));
    },
    fill(color) {
      if (!deckRef.current) return;
      commit(updateShapes(deckRef.current, cur, selShapes.filter((s) => s.kind !== "line" && s.kind !== "image").map((s) => s.id), (s) => {
        const n = { ...s, fill: color };
        delete n.fillRef;
        return n;
      }));
    },
    line(line) {
      if (!deckRef.current) return;
      commit(updateShapes(deckRef.current, cur, selShapes.filter((s) => s.kind !== "image" || true).map((s) => s.id), (s) => {
        const n = { ...s, line };
        delete n.lineRef;
        return n;
      }));
    },
    insert(kind) {
      if (readOnly || !deckRef.current) return;
      const inch = EMU_PER_INCH;
      if (kind === "text") {
        addShape({ id: newId("sh"), kind: "text", name: "Hộp văn bản", ...centerBox(4 * inch, 0.8 * inch), rot: 0, editable: true, fill: null, anchor: "t", defaultSz: 18, paragraphs: [{ runs: [{ text: "", sz: 18 }] }] }, true);
      } else if (kind === "line") {
        addShape({ id: newId("sh"), kind: "line", name: "Đường thẳng", ...centerBox(3 * inch, 0), rot: 0, editable: true, line: { color: "1F2937", width: 19050 } });
      } else {
        addShape({ id: newId("sh"), kind, name: kind === "rect" ? "Hình chữ nhật" : "Hình elip", ...centerBox(2 * inch, 1.5 * inch), rot: 0, editable: true, fill: "4472C4", line: null, anchor: "ctr", defaultSz: 18, defaultColor: "FFFFFF", paragraphs: [{ align: "ctr", runs: [{ text: "", color: "FFFFFF" }] }] });
      }
    },
    insertImage() {
      if (!readOnly) fileInput.current?.click();
    },
    addSlide() {
      const d = deckRef.current;
      if (!d || readOnly) return;
      const s = newSlide(d, slide?.layoutPath);
      const slides = d.slides.slice();
      slides.splice(cur + 1, 0, s);
      commit({ ...d, slides });
      setCur(cur + 1);
      setSlideSel(new Set([s.key]));
      setSelection(new Set());
    },
    duplicateSlides() {
      const d = deckRef.current;
      if (!d || readOnly) return;
      flushAndCommit();
      const dd = deckRef.current!;
      const keys = selectedSlideKeys();
      const slides: Slide[] = [];
      let lastNew = cur;
      const newKeys: string[] = [];
      dd.slides.forEach((s) => {
        slides.push(s);
        if (keys.has(s.key)) {
          const c = duplicateSlide(s);
          slides.push(c);
          newKeys.push(c.key);
          lastNew = slides.length - 1;
        }
      });
      commit({ ...dd, slides });
      setCur(lastNew);
      setSlideSel(new Set(newKeys));
    },
    async deleteSlides() {
      const d = deckRef.current;
      if (!d || readOnly) return;
      const keys = selectedSlideKeys();
      if (keys.size >= d.slides.length) {
        host.notify("Bản trình chiếu cần ít nhất một slide.", "warning");
        return;
      }
      const slides = d.slides.filter((s) => !keys.has(s.key));
      commit({ ...d, slides });
      const idx = Math.min(cur, slides.length - 1);
      setCur(idx);
      setSlideSel(new Set([slides[idx].key]));
      setSelection(new Set());
    },
    toggleHidden() {
      const d = deckRef.current;
      if (!d || readOnly || !slide) return;
      const keys = selectedSlideKeys();
      const hide = !slide.hidden;
      commit({ ...d, slides: d.slides.map((s) => (keys.has(s.key) ? { ...s, hidden: hide } : s)) });
    },
    clipboard(cmd) {
      if (editingId) {
        document.execCommand(cmd);
        return;
      }
      if (cmd === "paste") return pasteShapes();
      const c = copyable();
      if (!c.length) return;
      clip.current = c.map((s) => structuredClone(s));
      if (cmd === "cut") deleteShapes();
    },
    align(mode) {
      const t = selShapes.filter((s) => s.editable);
      if (!t.length || !deck) return;
      geoUpdate(alignShapes(t, mode, deck.size));
    },
    distribute(axis) {
      const t = selShapes.filter((s) => s.editable);
      geoUpdate(distributeShapes(t, axis));
    },
    layer(move) {
      if (!deckRef.current || !selShapes.length) return;
      const ids = new Set(selShapes.map((s) => s.id));
      commit(updateSlide(deckRef.current, cur, (sl) => ({ ...sl, shapes: reorderLayers(sl.shapes, ids, move) })));
    },
    setGeo(patch) {
      const s = selShapes[0];
      if (!s) return;
      geoUpdate(new Map([[s.id, patch]]));
    },
    present(fromCurrent, presenter) {
      flushAndCommit();
      setPresenting({ start: fromCurrent ? cur : 0, presenter });
    },
    applyTheme(theme) {
      const d = deckRef.current;
      if (!d || readOnly) return;
      flushAndCommit();
      commit({ ...deckRef.current!, theme: { ...theme, colors: { ...(d.theme?.colors ?? {}), ...theme.colors } } });
    },
    async setSlideSize(ratio, mode) {
      const d = deckRef.current;
      if (!d || readOnly) return;
      const size = SLIDE_SIZES[ratio];
      if (size.cx === d.size.cx && size.cy === d.size.cy) return;
      if (mode === "keep") {
        const n = overflowingShapes(d, size);
        if (n > 0) {
          const ok = await host.confirm(`${n} đối tượng sẽ nằm một phần ngoài khung slide ${ratio} khi giữ nguyên kích thước. Tiếp tục?`, { title: "Đổi kích thước slide", okLabel: "Vẫn đổi" });
          if (!ok) return;
        }
      }
      flushAndCommit();
      commit(resizeDeck(deckRef.current!, size, mode));
      setZoom("fit");
    },
    setBackground(color, all) {
      const d = deckRef.current;
      if (!d || readOnly) return;
      commit(mapSlides(d, cur, all, (s) => {
        const n = { ...s, background: color ?? undefined };
        delete n.backgroundRef;
        delete n.backgroundImage;
        if (color === null) n.background = undefined;
        return n;
      }));
    },
    backgroundImage(all) {
      if (readOnly) return;
      bgAllRef.current = all;
      bgInput.current?.click();
    },
    setTransition(t, all) {
      const d = deckRef.current;
      if (!d || readOnly) return;
      commit(mapSlides(d, cur, all, (s) => ({ ...s, transition: t ? { ...t } : undefined })));
      if (all) host.notify(t ? "Đã áp dụng hiệu ứng chuyển trang cho tất cả slide." : "Đã bỏ hiệu ứng chuyển trang của tất cả slide.", "info");
    },
    previewTransition() {
      setTrPreview((n) => n + 1);
    },
    insertChart(type) {
      if (readOnly) return;
      setChartDlg({ id: null, model: sampleChart(type) });
    },
    editChart() {
      const s = selShapes[0];
      if (!s?.chart || s.chart.readOnlyReason || readOnly) return;
      setChartDlg({ id: s.id, model: s.chart });
    },
    zoom(dir) {
      if (dir === 0) return setZoom("fit");
      const curZ = zoom === "fit" ? fitZoom : zoom;
      const next = dir > 0 ? ZOOMS.find((v) => v > curZ + 0.001) ?? curZ : [...ZOOMS].reverse().find((v) => v < curZ - 0.001) ?? curZ;
      setZoom(next);
    },
    togglePanel() {
      setPanel((p) => !p);
    },
    undo,
    redo,
  };

  const onImageFile = (file: File | undefined) => {
    if (!file || !deckRef.current) return;
    if (!/^image\/(png|jpeg|gif|bmp|webp)$/.test(file.type)) {
      host.notify("Chỉ hỗ trợ ảnh PNG, JPG, GIF, BMP, WEBP.", "warning");
      return;
    }
    const reader = new FileReader();
    reader.onload = () => {
      const uri = String(reader.result);
      const img = new Image();
      img.onload = () => {
        const d = deckRef.current!;
        let w = img.naturalWidth * 9525;
        let h = img.naturalHeight * 9525;
        const max = 0.7;
        const k = Math.min(1, (d.size.cx * max) / w, (d.size.cy * max) / h);
        w = Math.round(w * k);
        h = Math.round(h * k);
        addShape({ id: newId("sh"), kind: "image", name: file.name, ...centerBox(w, h), rot: 0, editable: true, image: { dataUri: uri } });
      };
      img.onerror = () => host.notify("Không đọc được ảnh.", "error");
      img.src = uri;
    };
    reader.readAsDataURL(file);
  };

  const onBgFile = (file: File | undefined) => {
    if (!file || !deckRef.current) return;
    if (!/^image\/(png|jpeg|gif|bmp)$/.test(file.type)) {
      host.notify("Ảnh nền hỗ trợ PNG, JPG, GIF, BMP.", "warning");
      return;
    }
    const reader = new FileReader();
    reader.onload = () => {
      const uri = String(reader.result);
      commit(mapSlides(deckRef.current!, cur, bgAllRef.current, (s) => {
        const n = { ...s, backgroundImage: { dataUri: uri } };
        delete n.backgroundRef;
        return n;
      }));
    };
    reader.readAsDataURL(file);
  };

  const onChartOk = (m: ChartModel) => {
    const dlg = chartDlg;
    setChartDlg(null);
    const d = deckRef.current;
    if (!dlg || !d) return;
    if (dlg.id) {
      commit(updateShapes(d, cur, [dlg.id], (s) => ({ ...s, chart: { ...m, target: s.chart?.target } })));
      return;
    }
    const inch = EMU_PER_INCH;
    const w = Math.min(d.size.cx * 0.7, 7 * inch);
    const h = Math.min(d.size.cy * 0.65, 4.2 * inch);
    addShape({ id: newId("sh"), kind: "chart", name: m.title || "Biểu đồ", ...centerBox(Math.round(w), Math.round(h)), rot: 0, editable: true, chart: m });
  };

  const setNotes = (text: string) => {
    const d = deckRef.current;
    if (!d || readOnly || (d.slides[cur]?.notesText ?? "") === text) return;
    commit(updateSlide(d, cur, (s) => ({ ...s, notesText: text })));
  };
  const notesRef = useRef<HTMLTextAreaElement>(null);
  const flushNotes = () => {
    const el = notesRef.current;
    if (el && el.dataset.slide === String(cur)) setNotes(el.value);
  };

  const loadMedia = useCallback((path: string) => (handleRef.current ? readPart(handleRef.current, path) : Promise.resolve(null)), []);

  // ---------- handle cho shell ----------
  useImperativeHandle(ref, () => ({
    async serialize() {
      // Không thoát chế độ sửa (bộ lưu nháp gọi định kỳ); chỉ commit khi nội dung thực sự đổi.
      flushNotes();
      const f = readEditing();
      let d = deckRef.current;
      if (f && d) {
        d = updateShapes(d, cur, [f.id], (s) => ({ ...s, paragraphs: f.paras }));
        commit(d);
      }
      if (!d || !handleRef.current) throw new TakiError("PROCESS_FAILED", "deckNotLoaded");
      return savePptx(d, handleRef.current);
    },
    async exportAs(format) {
      const d = deckRef.current;
      if (!d) throw new TakiError("PROCESS_FAILED", "deckNotLoaded");
      if (format !== "pdf") throw new TakiError("FEATURE_UNAVAILABLE", `pptx→${format}`);
      const wIn = d.size.cx / EMU_PER_INCH;
      const hIn = d.size.cy / EMU_PER_INCH;
      const visible = d.slides.filter((s) => !s.hidden);
      const pages = visible
        .map((s) => `<section class="pg">${renderToStaticMarkup(<SlideView slide={s} deck={d} />)}</section>`)
        .join("");
      const css = `.ps-table{border-collapse:collapse;table-layout:fixed}.ps-table td{border:1px solid #fff;padding:4px 6px;overflow:hidden}.ps-media{position:relative;background:#111}.ps-media-badge,.ps-media-label{display:none}.pg{width:${wIn}in;height:${hIn}in;overflow:hidden;position:relative;page-break-after:always;break-after:page}.pg:last-child{page-break-after:auto;break-after:auto}.ps-slide{position:relative;overflow:hidden;transform-origin:0 0}.ps-slide p{margin:0}.ps-unsupported{background:repeating-linear-gradient(45deg,#f3f4f6,#f3f4f6 8px,#e5e7eb 8px,#e5e7eb 16px);border:1px dashed #9ca3af;display:flex;align-items:center;justify-content:center;font:12px sans-serif;color:#4b5563;text-align:center}`;
      return {
        printHtml: printDocument(pages, { title: doc.displayName, css, page: `${wIn}in ${hIn}in` }),
        pdfOptions: { pageSize: { width: wIn, height: hIn }, landscape: false },
      };
    },
    saveWarnings() {
      return [];
    },
    undo,
    redo,
    zoom: (dir) => actions.zoom(dir),
    focus() {
      canvasWrap.current?.querySelector<HTMLElement>(".ps-stage")?.focus();
    },
  }));

  // phím tắt toàn editor (F5, Shift+F5, Ctrl+M)
  const onRootKey = (e: React.KeyboardEvent) => {
    if (isComposing(e)) return;
    if (e.key === "F5") {
      e.preventDefault();
      actions.present(e.shiftKey);
    } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "m" && !readOnly) {
      e.preventDefault();
      actions.addSlide();
    } else if ((e.ctrlKey || e.metaKey) && !editingId && ["b", "i", "u"].includes(e.key.toLowerCase()) && fmt.hasText) {
      e.preventDefault();
      actions.runToggle(e.key.toLowerCase() as "b" | "i" | "u");
    }
  };

  const onRailKey = (e: React.KeyboardEvent) => {
    if (!deck || isComposing(e)) return;
    if (e.altKey && (e.key === "ArrowUp" || e.key === "ArrowDown")) {
      e.preventDefault();
      if (readOnly) return;
      const keys = selectedSlideKeys();
      const idxs = deck.slides.map((s, i) => (keys.has(s.key) ? i : -1)).filter((i) => i >= 0);
      const to = e.key === "ArrowUp" ? Math.max(0, idxs[0] - 1) : Math.min(deck.slides.length, idxs[idxs.length - 1] + 2);
      const next = moveSlides(deck, keys, to);
      commit(next);
      setCur(next.slides.findIndex((s) => s.key === slide?.key));
      return;
    }
    if (e.key === "ArrowUp" || e.key === "ArrowDown") {
      e.preventDefault();
      goSlide(cur + (e.key === "ArrowUp" ? -1 : 1), e.shiftKey ? "range" : "single");
    } else if (e.key === "Delete" || e.key === "Backspace") {
      e.preventDefault();
      void actions.deleteSlides();
    } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "d") {
      e.preventDefault();
      actions.duplicateSlides();
    } else if (e.key === "Home") goSlide(0);
    else if (e.key === "End") goSlide(deck.slides.length - 1);
  };

  if (error) {
    return (
      <div className="tk-editor ps-root">
        <Banner kind="error">Không mở được bản trình chiếu: {error}</Banner>
      </div>
    );
  }
  if (!deck) return <div className="tk-editor ps-root"><div className="tk-empty" role="status">Đang mở bản trình chiếu…</div></div>;

  const wIn = deck.size.cx / EMU_PER_INCH;
  const hIn = deck.size.cy / EMU_PER_INCH;
  const ratio = Math.abs(wIn / hIn - 16 / 9) < 0.02 ? "16:9" : Math.abs(wIn / hIn - 4 / 3) < 0.02 ? "4:3" : (wIn / hIn).toFixed(2);
  const sizeInfo = `${ratio} · ${((deck.size.cx / EMU_PER_CM)).toFixed(2).replace(".", ",")} × ${(deck.size.cy / EMU_PER_CM).toFixed(2).replace(".", ",")} cm`;

  const selChart = selShapes.length === 1 && selShapes[0].kind === "chart" ? selShapes[0].chart : undefined;
  const design: DesignState = {
    theme: deck.theme,
    ratio,
    background: slide?.background,
    hasBgImage: !!slide?.backgroundImage,
    transition: slide?.transition,
    animations: slide?.animations ?? [],
    chartSel: selChart ? selChart.readOnlyReason ?? "" : undefined,
  };
  const trp = trPreview && slide ? transitionStyle(slide) : null;

  return (
    <div className="tk-editor ps-root" onKeyDown={onRootKey}>
      <Ribbon f={fmt} a={actions} d={design} readOnly={readOnly} sizeInfo={sizeInfo} panelOpen={panel} hiddenCurrent={!!slide?.hidden} />
      {showWarn && warnings.length > 0 && (
        <Banner kind="info" onClose={() => setShowWarn(false)}>
          {warnings.map((w) => WARN_TEXT[w]).filter(Boolean).join(" ")}
        </Banner>
      )}
      {readOnly && <Banner kind="warning">Tệp chỉ đọc — bạn có thể xem, trình chiếu, xuất PDF hoặc Lưu bản sao.</Banner>}
      <div className="tk-editor-body">
        <nav className="ps-rail" aria-label="Danh sách slide">
          <ol className="ps-thumbs" role="listbox" aria-multiselectable="true" aria-label="Slide" tabIndex={0} onKeyDown={onRailKey}>
            {deck.slides.map((s, i) => (
              <li
                key={s.key}
                role="option"
                aria-selected={slideSel.has(s.key) || i === cur}
                className={`ps-thumb ${i === cur ? "is-current" : ""} ${slideSel.has(s.key) ? "is-selected" : ""} ${s.hidden ? "is-hidden" : ""}`}
                draggable={!readOnly}
                onDragStart={(e) => {
                  dragKey.current = s.key;
                  e.dataTransfer.effectAllowed = "move";
                  e.dataTransfer.setData("text/x-taki-slide", s.key);
                }}
                onDragOver={(e) => {
                  if (dragKey.current) {
                    e.preventDefault();
                    const r = (e.currentTarget as HTMLElement).getBoundingClientRect();
                    e.currentTarget.classList.toggle("drop-before", e.clientY < r.top + r.height / 2);
                    e.currentTarget.classList.toggle("drop-after", e.clientY >= r.top + r.height / 2);
                  }
                }}
                onDragLeave={(e) => e.currentTarget.classList.remove("drop-before", "drop-after")}
                onDrop={(e) => {
                  e.preventDefault();
                  e.currentTarget.classList.remove("drop-before", "drop-after");
                  const key = dragKey.current;
                  dragKey.current = null;
                  if (!key || readOnly) return;
                  const r = (e.currentTarget as HTMLElement).getBoundingClientRect();
                  const to = e.clientY < r.top + r.height / 2 ? i : i + 1;
                  const keys = slideSel.has(key) ? selectedSlideKeys() : new Set([key]);
                  const next = moveSlides(deck, keys, to);
                  commit(next);
                  setCur(next.slides.findIndex((x) => x.key === key));
                }}
                onDragEnd={() => (dragKey.current = null)}
                onClick={(e) => goSlide(i, e.shiftKey ? "range" : e.ctrlKey || e.metaKey ? "toggle" : "single")}
              >
                <span className="ps-num-label">{i + 1}</span>
                <div className="ps-thumb-card" aria-label={`Slide ${i + 1}${s.hidden ? " (ẩn)" : ""}`}>
                  <Thumb slide={s} deck={deck} width={150} />
                  {s.hidden && <span className="ps-hidden-badge" title="Slide ẩn"><Icon name="eyeOff" size={12} /></span>}
                </div>
              </li>
            ))}
          </ol>
          <div className="ps-rail-actions">
            <button type="button" className="tk-btn ps-add" onClick={actions.addSlide} disabled={readOnly}><Icon name="plus" size={16} />Thêm slide</button>
            <div className="ps-row ps-rail-tools">
              <button type="button" className="tk-tool" aria-label="Nhân bản slide (Ctrl+D)" title="Nhân bản slide (Ctrl+D)" onClick={actions.duplicateSlides} disabled={readOnly}><Icon name="copy" size={16} /></button>
              <button type="button" className="tk-tool" aria-label={slide?.hidden ? "Hiện slide" : "Ẩn slide"} title={slide?.hidden ? "Hiện slide" : "Ẩn slide"} onClick={actions.toggleHidden} disabled={readOnly}><Icon name={slide?.hidden ? "eye" : "eyeOff"} size={16} /></button>
              <button type="button" className="tk-tool" aria-label="Xóa slide (Delete)" title="Xóa slide (Delete)" onClick={() => void actions.deleteSlides()} disabled={readOnly || deck.slides.length <= 1}><Icon name="trash" size={16} /></button>
              <button type="button" className="tk-tool" aria-label="Chuyển slide lên (Alt+↑)" title="Chuyển slide lên (Alt+↑)" disabled={readOnly || cur === 0} onClick={() => {
                const next = moveSlides(deck, selectedSlideKeys(), Math.max(0, cur - 1));
                commit(next);
                setCur(next.slides.findIndex((x) => x.key === slide?.key));
              }}><Icon name="up" size={16} /></button>
              <button type="button" className="tk-tool" aria-label="Chuyển slide xuống (Alt+↓)" title="Chuyển slide xuống (Alt+↓)" disabled={readOnly || cur >= deck.slides.length - 1} onClick={() => {
                const next = moveSlides(deck, selectedSlideKeys(), cur + 2);
                commit(next);
                setCur(next.slides.findIndex((x) => x.key === slide?.key));
              }}><Icon name="down" size={16} /></button>
            </div>
          </div>
        </nav>
        <div className="ps-center">
        <div className="tk-canvas ps-canvas" ref={canvasWrap}>
          <Canvas
            deck={deck}
            slideIdx={cur}
            zoom={z}
            selection={selection}
            setSelection={setSelection}
            editingId={editingId}
            setEditingId={setEditingId}
            onGeometry={geoUpdate}
            onText={(id, paras) => {
              const d = deckRef.current;
              if (!d) return;
              commit(updateShapes(d, cur, [id], (s) => ({ ...s, paragraphs: paras })));
            }}
            onKeyCommand={(c) => {
              if (c === "delete") deleteShapes();
              else if (c === "duplicate") {
                const cpy = copyable();
                if (!cpy.length) return;
                clip.current = cpy.map((s) => structuredClone(s));
                pasteShapes();
              } else if (c === "selectAll") select(slide?.shapes.map((s) => s.id) ?? []);
              else actions.clipboard(c);
            }}
            editorRef={editorRef}
            readOnly={readOnly}
          />
          <div className="ps-zoombar" role="group" aria-label="Thu phóng">
            <button type="button" className="tk-tool" aria-label="Thu nhỏ" onClick={() => actions.zoom(-1)}><Icon name="minus" size={14} /></button>
            <button type="button" className="ps-zoomval" onClick={() => actions.zoom(0)} title="Vừa cửa sổ">{Math.round(z * 100)}%</button>
            <button type="button" className="tk-tool" aria-label="Phóng to" onClick={() => actions.zoom(1)}><Icon name="plus" size={14} /></button>
          </div>
          {trp && slide && (
            <div className="ps-trpreview" role="presentation" onAnimationEnd={() => setTimeout(() => setTrPreview(0), 300)} onClick={() => setTrPreview(0)}>
              <div className="ps-trpreview-box">
                <ScaledSlide key={trPreview} slide={slide} deck={deck} width={Math.min(640, (canvasWrap.current?.clientWidth ?? 800) - 80)} className={trp.className} style={trp.style} />
              </div>
            </div>
          )}
        </div>
        <div className="ps-notes-pane">
          <label htmlFor="ps-notes-input" className="ps-notes-label">Ghi chú người thuyết trình</label>
          <textarea id="ps-notes-input" ref={notesRef} key={`${slide?.key}-${cur}`} data-slide={cur} className="ps-notes-input" defaultValue={slide?.notesText ?? ""}
            placeholder={readOnly ? "" : "Bấm để thêm ghi chú cho slide này…"} readOnly={readOnly} spellCheck lang="vi"
            onBlur={(e) => setNotes(e.target.value)} onKeyDown={(e) => e.stopPropagation()} />
        </div>
        </div>
        {panel && <FormatPanel f={fmt} a={actions} readOnly={readOnly} onClose={() => setPanel(false)} />}
      </div>
      <input ref={bgInput} type="file" accept="image/png,image/jpeg,image/gif,image/bmp" hidden onChange={(e) => {
        onBgFile(e.target.files?.[0]);
        e.target.value = "";
      }} />
      {chartDlg && <ChartDialog initial={chartDlg.model} title={chartDlg.id ? "Sửa dữ liệu biểu đồ" : "Chèn biểu đồ"} onOk={onChartOk} onCancel={() => setChartDlg(null)} />}
      <input ref={fileInput} type="file" accept="image/png,image/jpeg,image/gif,image/bmp,image/webp" hidden onChange={(e) => {
        onImageFile(e.target.files?.[0]);
        e.target.value = "";
      }} />
      {presenting && (
        <Present deck={deck} startIndex={presenting.start} presenter={presenting.presenter} loadMedia={loadMedia} onExit={(i) => {
          setPresenting(null);
          setCur(i);
          setSlideSel(new Set([deck.slides[i]?.key].filter(Boolean) as string[]));
        }} />
      )}
    </div>
  );
});
