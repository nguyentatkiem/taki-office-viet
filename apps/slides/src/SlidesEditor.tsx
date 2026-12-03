import { forwardRef, memo, useCallback, useEffect, useImperativeHandle, useMemo, useRef, useState } from "react";
import { renderToStaticMarkup } from "react-dom/server";
import { anchorOf, defaultDuration, newAnimId, presetHasDir, presetsFor, type SlideAnimation, isBuiltinTableStyle, setTableStyle, type TableStyleDef, deleteCols, deleteRows, expandRange, EMU_PER_INCH, insertCol, insertRow, loadPptx, mapCells, mergeCells, newDeck, newId, newTable, readPart, resizeColumn, resizeRow, sampleChart, savePptx, scaleTable, splitCell, tableSize, themedShape, type CellBorder, type ChartModel, type Deck, type Para, type PptxHandle, type PptxWarning, type Run, type Shape, type Slide, type TableCell, type TableModel, type ThemeModel } from "@taki/pptx-engine";
import { adaptForDeck, CLIP_ORIGIN, decodeSystemClip, encodeSystemClip, imageFromHtml, newCopyId, refreshIds, shapeClipboard, slideClipboard, TAKI_CLIP_MIME } from "./clipboard";
import { TakiError } from "@taki/core";
import { Banner, Icon, isComposing, printDocument, type EditorHandle, type EditorProps } from "@taki/ui";
import type { DesignState, FormatState, SlideActions } from "./actions";
import { ChartDialog } from "./ChartDialog";
import { Canvas } from "./Canvas";
import { FormatPanel } from "./FormatPanel";
import { AnimPane } from "./AnimPane";
import { cleanIterate, previewAnimations, splitFor } from "./animPlay";
import { pruneStaleParaAnims, alignShapes, allRuns, commonRunValue, distributeShapes, dropStaleRefs, duplicateSlide, mapParas, mapRuns, mapSlides, moveSlides, newSlide, overflowingShapes, reorderLayers, resizeDeck, SLIDE_SIZES, updateShapes, updateSlide, EMU_PER_CM } from "./ops";
import { Present, soundPlayer, transitionStyle } from "./Present";
import { AnimSplitContext, px, ScaledSlide, ShapeView, SlideView } from "./render";
import { domToParagraphs, sameParagraphs } from "./richtext";
import { Ribbon, SIZES } from "./Ribbon";
import { selRange, type TableSel } from "./TableEdit";

/** Kết quả kênh Main `clipboard.readForPaste` (apps/shell/src/shared/api.ts · ClipboardPaste). */
interface ClipboardPastePayload {
  taki?: string;
  image?: Uint8Array;
  html?: string;
  text?: string;
  tooLarge?: string[];
}
/** Kết quả đọc cho nút Dán: Main trả lời / Main từ chối / không có cầu nối (hoặc lời gọi ném lỗi). */
type RibbonPasteRead = { kind: "ok"; value: ClipboardPastePayload } | { kind: "denied" } | { kind: "unavailable" };

/** Cắt chuỗi tối đa `max` đơn vị UTF-16 mà không tách đôi cặp thay thế (emoji, chữ ngoài BMP). */
export function sliceChars(s: string, max: number): string {
  if (s.length <= max) return s;
  const c = s.charCodeAt(max - 1);
  return s.slice(0, c >= 0xd800 && c <= 0xdbff ? max - 1 : max);
}

const WARN_TEXT: Record<PptxWarning, string> = {
  masterNotes: "Ghi chú dùng mẫu ghi chú riêng của tệp; vẫn sửa được ở khung ghi chú dưới slide.",
  media: "Video/âm thanh hiển thị khung giữ chỗ và phát được khi trình chiếu; được giữ nguyên khi lưu.",
  charts: "Biểu đồ cột/thanh/đường/tròn/vùng hiển thị và sửa dữ liệu được; loại biểu đồ khác chỉ xem, giữ nguyên khi lưu.",
  transitions: "Hiệu ứng chuyển trang chạy khi trình chiếu; loại chưa hỗ trợ được xem trước dạng mờ dần và giữ nguyên khi lưu.",
  animations: "Hoạt ảnh: hiệu ứng vào/nhấn mạnh/thoát cơ bản sửa được trong ngăn Hoạt ảnh và chạy khi trình chiếu; hiệu ứng khác giữ nguyên trong tệp (chỉ xem).",
  hiddenSlides: "Bản trình chiếu có slide ẩn (bỏ qua khi trình chiếu và khi xuất PDF).",
  smartArt: "SmartArt hiển thị dạng khung giữ chỗ, được giữ nguyên khi lưu.",
  customGeometry: "Có hình vẽ tùy biến chưa hỗ trợ sửa; được giữ nguyên khi lưu.",
  groups: "Nhóm đối tượng hiển thị đầy đủ nhưng chưa sửa được từng phần; được giữ nguyên khi lưu.",
  tablesReadOnly: "Có bảng nằm trong khối tương thích nhiều phiên bản (mc:AlternateContent): chỉ xem và di chuyển được, nội dung giữ nguyên khi lưu.",
  tables: "Bảng sửa được: nhấp đúp vào ô để gõ, tab Bảng để thêm/xóa hàng cột, gộp/tách ô, tô nền, viền. Kiểu bảng gốc được giữ nguyên.",
};

const ZOOMS = [0.25, 0.33, 0.5, 0.67, 0.75, 0.9, 1, 1.25, 1.5, 2, 3];

const Thumb = memo(function Thumb({ slide, deck, width }: { slide: Slide; deck: Deck; width: number }) {
  return <ScaledSlide slide={slide} deck={deck} width={width} />;
}, (a, b) => a.slide === b.slide && a.width === b.width && a.deck.size === b.deck.size);

/** Kiểu bảng tùy biến (không phải dựng sẵn) đang dùng trong bản trình chiếu — hiện trong thư viện kiểu "Trong tệp". */
function fileTableStyles(d: Deck | null | undefined): TableStyleDef[] {
  const out = new Map<string, TableStyleDef>();
  for (const sl of d?.slides ?? []) for (const s of sl.shapes) {
    const def = s.table?.styleInfo?.def;
    if (def && !isBuiltinTableStyle(def.id) && !out.has(def.id)) out.set(def.id, def);
  }
  return [...out.values()];
}

/**
 * Ghi nhiều định dạng lên bảng tạm hệ thống qua sự kiện copy (đồng bộ, trong lượt bấm/phím của người dùng).
 * Định dạng riêng (application/x-…) được Chromium lưu kèm nên cửa sổ/phiên bản Taki khác đọc được.
 */
function writeSystemClipboard(data: Record<string, string>): boolean {
  if (typeof document.execCommand !== "function") return false;
  let done = false;
  const on = (e: ClipboardEvent) => {
    if (!e.clipboardData) return;
    for (const [k, v] of Object.entries(data)) e.clipboardData.setData(k, v);
    e.preventDefault();
    done = true;
  };
  document.addEventListener("copy", on, true);
  try {
    document.execCommand("copy");
  } catch {
    /* bỏ qua: vẫn còn bảng tạm trong cửa sổ */
  } finally {
    document.removeEventListener("copy", on, true);
  }
  return done;
}

const plainText = (shapes: Shape[]): string =>
  shapes.flatMap(function t(s: Shape): string[] {
    return [...(s.paragraphs ?? []).map((p) => p.runs.map((r) => r.text).join("")), ...(s.table?.rows.map((r) => r.cells.map((c) => c.paras.map((p) => p.runs.map((x) => x.text).join("")).join(" ")).join("\t")) ?? []), ...(s.children ?? []).flatMap(t)];
  }).join("\n");

/** Chỉ số các đoạn văn có chữ của hình (cấp trên cùng) để dựng theo đoạn (đoạn trống bỏ qua như PowerPoint). */
function textParas(shapes: Shape[], id: string): number[] {
  return (shapes.find((x) => x.id === id)?.paragraphs ?? []).flatMap((p, i) => (p.runs.some((r) => r.text.trim()) ? [i] : []));
}

export const SlidesEditor = forwardRef<EditorHandle, EditorProps>(function SlidesEditor({ doc, host, active }, ref) {
  const [deck, setDeckState] = useState<Deck | null>(null);
  const [warnings, setWarnings] = useState<PptxWarning[]>([]);
  const [error, setError] = useState<string | null>(null);
  const [cur, setCur] = useState(0);
  const [slideSel, setSlideSel] = useState<Set<string>>(new Set());
  const [selection, setSelection] = useState<Set<string>>(new Set());
  const [editingId, setEditingId] = useState<string | null>(null);
  const [tableSel, setTableSel] = useState<TableSel | null>(null);
  const [zoom, setZoom] = useState<number | "fit">("fit");
  const [fitZoom, setFitZoom] = useState(0.6);
  const [panel, setPanel] = useState(true);
  const [animPane, setAnimPane] = useState(false);
  const [previewing, setPreviewing] = useState(false);
  const stopPreview = useRef<(() => void) | null>(null);
  const [animSel, setAnimSel] = useState<string | undefined>(undefined);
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
  // Bảng tạm đối tượng dùng chung giữa các bản trình chiếu đang mở; token phân biệt bản nguồn.
  const clipToken = useRef({}).current;
  const setClip = (shapes: Shape[]) => {
    const copyId = newCopyId();
    shapeClipboard.set({ source: clipToken, shapes: shapes.map((s) => structuredClone(s)), theme: deckRef.current?.theme, copyId });
    return copyId;
  };
  const pasteHandled = useRef(false);
  /** Ghi đối tượng/slide lên bảng tạm hệ thống: định dạng Taki + HTML + văn bản. */
  const toSystemClipboard = (kind: "shapes" | "slides", copyId: string, shapes: Shape[], slides?: Slide[]) => {
    const d = deckRef.current;
    if (!d) return;
    const { json, oversize } = encodeSystemClip({ kind, size: d.size, theme: d.theme, copyId, ...(kind === "shapes" ? { shapes } : { slides }) });
    const all = kind === "shapes" ? shapes : (slides ?? []).flatMap((x) => x.shapes);
    let html = "";
    try {
      html = renderToStaticMarkup(kind === "slides" && slides?.[0]
        ? <div style={{ width: px(d.size.cx), height: px(d.size.cy), position: "relative" }}><SlideView slide={slides[0]} deck={d} /></div>
        : <div style={{ position: "relative", width: px(d.size.cx), height: px(d.size.cy) }}>{shapes.map((x) => <ShapeView key={x.id} shape={x} />)}</div>);
    } catch {
      html = "";
    }
    const data: Record<string, string> = { "text/plain": plainText(all) };
    if (html) data["text/html"] = html;
    // Luôn ghi định dạng Taki (quá lớn → chỉ dấu hiệu + mã lần chép): dán trong Taki không rơi xuống ảnh HTML.
    data[TAKI_CLIP_MIME] = json;
    if (oversize) host.notify("Nội dung quá lớn để chép sang cửa sổ khác — vẫn dán được trong cửa sổ này.", "warning");
    writeSystemClipboard(data);
  };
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

  /** Gộp các lần ghi liên tiếp cùng khóa (kéo bảng màu) thành một bước hoàn tác. */
  const lastMerge = useRef<{ key: string; t: number } | null>(null);
  const commit = useCallback(
    (next0: Deck, mergeKey?: string) => {
      const prev = deckRef.current;
      if (!prev || next0 === prev) return;
      // Sửa slide khi đang xem trước hoạt ảnh: dừng xem trước (trạng thái ẩn/dời tạm thời không còn khớp).
      stopPreview.current?.();
      // Hiệu ứng theo đoạn trỏ tới đoạn không còn (chữ đã sửa) → bỏ.
      const next = pruneStaleParaAnims(next0);
      const now = Date.now();
      const coalesce = !!mergeKey && lastMerge.current?.key === mergeKey && now - lastMerge.current.t < 1500 && undoStack.current.length > 0;
      lastMerge.current = mergeKey ? { key: mergeKey, t: now } : null;
      if (!coalesce) undoStack.current.push(prev);
      if (undoStack.current.length > 200) undoStack.current.shift();
      redoStack.current = [];
      deckRef.current = next;
      setDeckState(next);
      host.changed();
    },
    [host],
  );

  const restore = (d: Deck) => {
    stopPreview.current?.();
    deckRef.current = d;
    setDeckState(d);
    setCur((c) => Math.min(c, Math.max(0, d.slides.length - 1)));
    setSelection(new Set());
    host.changed();
  };
  const undo = () => {
    if (editingId || tableSel?.editing) {
      // Gọi từ nút trên ruy-băng: tiêu điểm đang ở nút → đưa về vùng đang gõ rồi mới hoàn tác/làm lại chữ.
      if (editorRef.current && document.activeElement !== editorRef.current) editorRef.current.focus();
      document.execCommand("undo");
      return;
    }
    const prev = undoStack.current.pop();
    if (!prev || !deckRef.current) return;
    redoStack.current.push(deckRef.current);
    restore(prev);
  };
  const redo = () => {
    if (editingId || tableSel?.editing) {
      // Gọi từ nút trên ruy-băng: tiêu điểm đang ở nút → đưa về vùng đang gõ rồi mới hoàn tác/làm lại chữ.
      if (editorRef.current && document.activeElement !== editorRef.current) editorRef.current.focus();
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
  /** Bảng đang chọn (một mình, sửa được). */
  const tableShape = selShapes.length === 1 && selShapes[0].kind === "table" && selShapes[0].table && selShapes[0].editable ? selShapes[0] : null;
  const tsel = tableShape && tableSel?.id === tableShape.id && tableSel.ar >= 0 ? tableSel : null;
  const cellRange = (t: TableModel) => (tsel && tsel.fr < t.rows.length && tsel.fc < t.cols.length && tsel.ar < t.rows.length && tsel.ac < t.cols.length ? selRange(t, tsel) : { r0: 0, c0: 0, r1: t.rows.length - 1, c1: t.cols.length - 1 });
  /** Ô neo trong vùng chọn dưới dạng "hình chữ" giả — để thanh định dạng hiển thị đúng trạng thái chữ trong ô. */
  const cellTargets: Shape[] = useMemo(() => {
    if (!tableShape?.table) return [];
    const t = tableShape.table;
    const g = cellRange(t);
    const out: Shape[] = [];
    for (let r = g.r0; r <= g.r1; r++) for (let c = g.c0; c <= g.c1; c++) {
      const cell = t.rows[r]?.cells[c];
      if (cell && !cell.merged) out.push({ id: `cell-${r}-${c}`, kind: "text", name: "", x: 0, y: 0, w: 0, h: 0, rot: 0, editable: true, paragraphs: cell.paras, anchor: cell.anchor, fill: cell.fill ?? cell.styleFill ?? null, defaultSz: 18, defaultColor: cell.styleColor ?? "000000" });
    }
    return out;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [tableShape, tsel]);

  // Bỏ chọn ô khi bảng không còn được chọn.
  useEffect(() => {
    if (tableSel && !(selection.size === 1 && selection.has(tableSel.id))) setTableSel(null);
  }, [selection, tableSel]);
  // Đổi slide (nhân bản, xóa, điều hướng): bỏ vùng chọn ô — slide bản sao có cùng mã hình nên ô đang sửa
  // không được “dính” sang slide mới (chữ đã ghi qua flushAndCommit trước khi đổi).
  const lastCur = useRef(cur);
  useEffect(() => {
    if (lastCur.current === cur) return;
    lastCur.current = cur;
    if (editorRef.current && tableSel?.editing) editorRef.current.dataset.skip = "1";
    setTableSel(null);
  }, [cur, tableSel]);

  /** Đọc chữ ô đang sửa (không ghi): trả null nếu không đổi. Đánh dấu bỏ qua để ô không tự ghi lần nữa khi gỡ. */
  const flushCell = (): { r: number; c: number; paras: Para[] } | null => {
    if (!tableSel?.editing || !editorRef.current || !tableShape?.table) return null;
    const cell = tableShape.table.rows[tableSel.fr]?.cells[tableSel.fc];
    const el = editorRef.current;
    el.dataset.skip = "1";
    setTableSel({ ...tableSel, editing: false });
    if (!cell) return null;
    const { text: _t, ...props } = cell.paras[0]?.runs[0] ?? { text: "" };
    const paras = domToParagraphs(el, props);
    return sameParagraphs(paras, cell.paras) ? null : { r: tableSel.fr, c: tableSel.fc, paras };
  };

  /** Đọc chữ ô đang sửa mà KHÔNG thoát chế độ sửa (lưu nháp/lưu/xuất PDF trong lúc gõ). null nếu không đổi. */
  const readCell = (): { id: string; r: number; c: number; paras: Para[] } | null => {
    if (!tableSel?.editing || !editorRef.current || !tableShape?.table) return null;
    const cell = tableShape.table.rows[tableSel.fr]?.cells[tableSel.fc];
    if (!cell) return null;
    const { text: _t, ...props } = cell.paras[0]?.runs[0] ?? { text: "" };
    const paras = domToParagraphs(editorRef.current, props);
    return sameParagraphs(paras, cell.paras) ? null : { id: tableShape.id, r: tableSel.fr, c: tableSel.fc, paras };
  };

  const setCellParas = (t: TableModel, r: number, c: number, paras: Para[]): TableModel => {
    const n: TableModel = { ...t, rows: t.rows.map((row, ri) => (ri !== r ? row : { ...row, cells: row.cells.map((cell, ci) => (ci === c ? { ...cell, paras } : cell)) })) };
    return n;
  };

  /** Ghi một thay đổi bảng (một bước hoàn tác), gồm cả chữ ô đang sửa. Khung bảng co giãn theo tổng cột/hàng. */
  const commitTable = (id: string, fn: (t: TableModel) => TableModel, flush = true, mergeKey?: string) => {
    const d = deckRef.current;
    const s0 = d?.slides[cur]?.shapes.find((x) => x.id === id);
    if (!d || readOnly || !s0?.table) return;
    const f = flush && tableShape?.id === id ? flushCell() : null;
    let t = s0.table;
    if (f) t = setCellParas(t, f.r, f.c, f.paras);
    const nt = fn(t);
    // Không đổi gì (vd. căn trái ô vốn đã căn trái): không tạo bước hoàn tác, không đánh dấu thay đổi.
    if (nt === s0.table || JSON.stringify(nt) === JSON.stringify(s0.table)) return;
    const a = tableSize(s0.table);
    const b = tableSize(nt);
    commit(updateShapes(d, cur, [id], (s) => ({ ...s, table: nt, w: a.w === b.w ? s.w : Math.round((s.w * b.w) / (a.w || b.w)), h: a.h === b.h ? s.h : Math.max(b.h, Math.round((s.h * b.h) / (a.h || b.h))) })), mergeKey);
  };
  const withCells = (fn: (c: TableCell) => TableCell, mergeKey?: string) => {
    if (!tableShape) return;
    commitTable(tableShape.id, (t) => mapCells(t, cellRange(t), fn), true, mergeKey);
  };
  const cellRuns = (fn: (r: Run, c: TableCell) => Run) => (c: TableCell): TableCell => ({ ...c, paras: c.paras.map((p) => ({ ...p, runs: p.runs.map((r) => fn(r, c)) })) });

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
    const ts = textTargets.length ? textTargets : cellTargets;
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
      editing: !!editingId || !!tableSel?.editing,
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
      table: tableShape?.table
        ? (() => {
            const t = tableShape.table!;
            const g = cellRange(t);
            const anchor = t.rows[g.r0]?.cells[g.c0];
            return {
              rows: t.rows.length,
              cols: t.cols.length,
              hasCells: !!tsel,
              canMerge: !!tsel && (g.r0 !== g.r1 || g.c0 !== g.c1) && !((anchor?.rowSpan ?? 1) - 1 === g.r1 - g.r0 && (anchor?.span ?? 1) - 1 === g.c1 - g.c0),
              canSplit: !!tsel && !!anchor && ((anchor.span ?? 1) > 1 || (anchor.rowSpan ?? 1) > 1),
              fill: anchor?.fill === undefined ? anchor?.styleFill : anchor.fill,
              style: {
                styleId: t.styleInfo?.styleId,
                firstRow: !!t.styleInfo?.firstRow,
                lastRow: !!t.styleInfo?.lastRow,
                bandRow: !!t.styleInfo?.bandRow,
                firstCol: !!t.styleInfo?.firstCol,
                lastCol: !!t.styleInfo?.lastCol,
                bandCol: !!t.styleInfo?.bandCol,
              },
              fileStyles: fileTableStyles(deckRef.current),
            };
          })()
        : undefined,
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [textTargets, cellTargets, selShapes, editingId, tableShape, tsel]);

  const select = (ids: string[]) => setSelection(new Set(ids));

  const goSlide = (i: number, mode: "single" | "toggle" | "range" = "single") => {
    if (!deck) return;
    const idx = Math.max(0, Math.min(deck.slides.length - 1, i));
    if (editingId || tableSel?.editing) flushAndCommit();
    setSelection(new Set());
    setTableSel(null);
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

  /** Ghi chữ đang gõ (hộp chữ hoặc ô bảng) vào model mà không thoát chế độ sửa; trả về deck hiện tại. */
  const commitPending = (): Deck | null => {
    const f = readEditing();
    const fc = readCell();
    let d = deckRef.current;
    if (!d) return null;
    if (f) d = updateShapes(d, cur, [f.id], (s) => ({ ...s, paragraphs: f.paras }));
    if (fc) d = updateShapes(d, cur, [fc.id], (s) => (s.table ? { ...s, table: setCellParas(s.table, fc.r, fc.c, fc.paras) } : s));
    if (d !== deckRef.current) commit(d);
    return d;
  };

  /** Kết thúc mọi chế độ sửa chữ (hộp chữ và ô bảng) và ghi thay đổi vào slide hiện tại — trước khi đổi/nhân bản slide. */
  const flushAndCommit = () => {
    const f = flushEditing();
    const tid = tableSel?.editing ? tableShape?.id : undefined;
    const fc = tid ? flushCell() : null;
    let d = deckRef.current;
    if (!d) return;
    if (f) d = updateShapes(d, cur, [f.id], (s) => ({ ...s, paragraphs: f.paras }));
    if (fc && tid) d = updateShapes(d, cur, [tid], (s) => (s.table ? { ...s, table: setCellParas(s.table, fc.r, fc.c, fc.paras) } : s));
    if (d !== deckRef.current) commit(d);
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

  const pasteShapes = (sys?: { shapes: Shape[]; theme?: ThemeModel }) => {
    const clip = sys ? { source: null as object | null, shapes: sys.shapes, theme: sys.theme } : shapeClipboard.get();
    const d0 = deckRef.current;
    if (!clip?.shapes.length || !d0 || readOnly) return;
    const same = clip.source === clipToken;
    let src = clip.shapes;
    if (!same) {
      // Dán từ bản trình chiếu khác: giữ diện mạo nguồn (nướng kiểu bảng không có trong tệp này / theme khác).
      const ids = new Set([...(handleRef.current?.theme.tableStyles?.keys() ?? [])]);
      const r = adaptForDeck(clip.shapes, clip.theme, { theme: d0.theme, tableStyleIds: ids });
      src = r.shapes;
      if (r.skipped) host.notify(`Bỏ qua ${r.skipped} video/âm thanh: không dán được sang bản trình chiếu khác.`, "warning");
      if (!src.length) return;
    }
    const off = same ? 0.2 * EMU_PER_INCH : 0;
    const copies = src.map((s) => ({ ...structuredClone(s), id: newId("sh"), spId: undefined, x: s.x + off, y: s.y + off, placeholder: undefined }));
    if (same) setClip(copies);
    commit(updateSlide(d0, cur, (sl) => ({ ...sl, shapes: [...sl.shapes, ...copies] })));
    select(copies.map((c) => c.id));
  };

  const copyable = () => selShapes.filter((s) => s.editable);

  /** Chèn slide dán (từ bảng tạm hệ thống hoặc cửa sổ khác) sau slide hiện tại. */
  const insertSlides = (list: Slide[], theme: ThemeModel | undefined, same: boolean) => {
    const d0 = deckRef.current;
    if (!d0 || readOnly || !list.length) return;
    flushAndCommit();
    const d = deckRef.current!;
    const ids = new Set([...(handleRef.current?.theme.tableStyles?.keys() ?? [])]);
    let skipped = 0;
    const made = list.map((sl) => {
      if (same) return duplicateSlide(sl);
      const r = adaptForDeck(sl.shapes, theme, { theme: d.theme, tableStyleIds: ids });
      skipped += r.skipped;
      const keep = new Set(r.shapes.map((x) => x.id));
      const n: Slide = { ...sl, key: newId("slide"), path: null, shapes: r.shapes.map((x) => ({ ...x, spId: undefined, placeholder: undefined })), layoutPath: d.slides[cur]?.layoutPath };
      delete n.source;
      delete n.backgroundRef;
      delete n.underlay;
      if (n.backgroundImage) n.backgroundImage = { dataUri: n.backgroundImage.dataUri };
      n.anims = n.anims?.filter((a) => a.preset && !a.raw && keep.has(a.target) && (!a.onShape || keep.has(a.onShape)));
      if (!n.anims?.length) delete n.anims;
      return refreshIds(n);
    });
    const slides = [...d.slides.slice(0, cur + 1), ...made, ...d.slides.slice(cur + 1)];
    commit({ ...d, slides });
    setCur(cur + 1);
    setSlideSel(new Set(made.map((x) => x.key)));
    setSelection(new Set());
    if (skipped) host.notify(`Bỏ qua ${skipped} video/âm thanh: không dán được sang bản trình chiếu khác.`, "warning");
  };

  const pasteRoot = useRef<HTMLDivElement>(null);
  // Xem trước: tách chữ theo từ/chữ cái của hiệu ứng chạy theo từ/chữ (chỉ lúc xem trước; mô hình không đổi).
  const previewSplit = useMemo(() => (previewing ? splitFor(slide?.anims) : null), [previewing, slide?.anims]);
  const copySlides = () => {
    const d = deckRef.current;
    if (!d) return;
    flushAndCommit();
    const keys = selectedSlideKeys();
    const slides = deckRef.current!.slides.filter((x) => keys.has(x.key));
    if (!slides.length) return;
    const copyId = newCopyId();
    slideClipboard.set({ source: clipToken, slides: slides.map((x) => structuredClone(x)), theme: deckRef.current?.theme, copyId });
    toSystemClipboard("slides", copyId, [], slides);
    host.notify(slides.length > 1 ? `Đã chép ${slides.length} slide.` : "Đã chép slide.", "info");
  };

  /** Có hộp thoại (biểu đồ, menu, hộp thoại shell) hoặc đang trình chiếu: không dán vào slide phía sau. */
  const pasteBlocked = (t: HTMLElement | null) => !!(presenting || chartDlg || t?.closest("[role='dialog'],[aria-modal='true'],.ps-present") || document.querySelector(".ps-present,[aria-modal='true']"));

  /**
   * Đường dán chung cho Ctrl+V (sự kiện paste) và nút Dán trên ruy-băng (bảng tạm hệ thống đọc qua Main):
   * định dạng Taki (kiểm lược đồ chặt) → ảnh (PNG/HTML từ PowerPoint, trình duyệt) → văn bản thành hộp chữ.
   */
  const applyPaste = (pd: { taki: string; image?: File; imageTooLarge?: boolean; takiTooLarge?: boolean; htmlTooLarge?: boolean; textTooLarge?: boolean; html: string; text: string }) => {
    if (readOnly) return;
    if (pd.takiTooLarge) return host.notify("Không dán được: Nội dung bảng tạm quá lớn.", "warning");
    const raw = pd.taki;
    if (raw) {
      const r = decodeSystemClip(raw);
      if (!r.ok) {
        host.notify(`Không dán được: ${r.reason}`, "warning");
        return;
      }
      const c = r.clip;
      // Bản trong bộ nhớ chỉ dùng khi đúng lần chép này (mã lần chép khớp) — giữ video, hiệu ứng giữ nguyên XML.
      const own = c.origin === CLIP_ORIGIN && !!c.copyId;
      if (c.kind === "slides") {
        const mem = slideClipboard.get();
        if (own && mem?.copyId === c.copyId) return insertSlides(mem.slides, mem.theme, mem.source === clipToken);
        if (c.oversize) return host.notify("Không dán được: bản chép quá lớn để chuyển giữa các cửa sổ.", "warning");
        if (r.skipped) host.notify(`Bỏ qua ${r.skipped} đối tượng không dán được sang tệp khác (nhóm, video, đối tượng chỉ xem).`, "warning");
        return insertSlides(c.slides ?? [], c.theme, false);
      }
      if (own && shapeClipboard.get()?.copyId === c.copyId) return pasteShapes();
      if (c.oversize) return host.notify("Không dán được: bản chép quá lớn để chuyển giữa các cửa sổ.", "warning");
      if (r.skipped) host.notify(`Bỏ qua ${r.skipped} đối tượng không dán được sang tệp khác (nhóm, video, đối tượng chỉ xem).`, "warning");
      return pasteShapes({ shapes: c.shapes ?? [], theme: c.theme });
    }
    if (pd.imageTooLarge || (pd.image && pd.image.size > 10 * 1024 * 1024)) return host.notify("Ảnh trên bảng tạm quá lớn (tối đa 10 MB).", "warning");
    if (pd.image) return onImageFile(pd.image);
    const img = imageFromHtml(pd.html);
    if (img) {
      const bytes = Uint8Array.from(atob(img.split(",")[1]), (ch) => ch.charCodeAt(0));
      onImageFile(new File([bytes], "Ảnh dán.png", { type: img.slice(5, img.indexOf(";")) }));
      return;
    }
    // Chỉ có văn bản (từ ứng dụng khác): tạo hộp chữ như PowerPoint — không dán lại đối tượng cũ trong bộ nhớ.
    if (pd.text.trim()) return pasteText(pd.text);
    // Nội dung bị Main bỏ vì quá lớn (đường ruy-băng): báo thay vì im lặng.
    if (pd.textTooLarge || pd.htmlTooLarge) return host.notify("Nội dung bảng tạm quá lớn để dán.", "warning");
    // Bảng tạm trống / định dạng lạ: không làm gì.
  };

  /** Dán từ bảng tạm hệ thống (Ctrl+V): định dạng Taki (kiểm lược đồ) → ảnh (PNG/HTML từ PowerPoint, trình duyệt) → bảng tạm trong cửa sổ. */
  const onSystemPaste = (e: ClipboardEvent) => {
    // Sự kiện paste đi tới phần tử có vùng chọn (thường là body) chứ không phải phần tử đang focus → xét phần tử đang focus.
    const root = pasteRoot.current;
    const act = document.activeElement as HTMLElement | null;
    const t = act && root?.contains(act) ? act : (e.target as HTMLElement);
    if (!root || !active || !root.contains(t) || !e.clipboardData) return;
    if (e.defaultPrevented || t.closest("input,textarea,[contenteditable='true'],[contenteditable='']")) return;
    if (editingId || tableSel?.editing) return;
    // Hộp thoại (biểu đồ, menu) hoặc đang trình chiếu: không dán vào slide phía sau; cũng chặn bản dự phòng dán trong cửa sổ.
    if (pasteBlocked(t)) {
      pasteHandled.current = true;
      return;
    }
    pasteHandled.current = true;
    e.preventDefault();
    if (readOnly) return;
    const cd = e.clipboardData;
    const file = [...cd.files].find((f) => /^image\/(png|jpeg|gif|bmp|webp)$/.test(f.type));
    applyPaste({ taki: cd.getData(TAKI_CLIP_MIME), image: file, html: cd.getData("text/html"), text: cd.getData("text/plain") });
  };

  /**
   * Nút Dán trên ruy-băng: renderer không có quyền clipboard-read → Main đọc bảng tạm hệ thống (kênh hẹp, có giới hạn),
   * kết quả đi qua CÙNG đường dán với Ctrl+V. Chỉ khi KHÔNG có cầu nối (kiểm thử, trình duyệt) hoặc lời gọi ném lỗi mới dùng
   * bảng tạm trong cửa sổ; Main trả về rỗng → không dán gì (không dán lại đối tượng cũ), Main từ chối → báo.
   */
  const pasteFromRibbon = async () => {
    // Nhấn đúp/nhấn liên tiếp: bỏ lần sau khi lần trước chưa xong (tránh dán hai lần).
    if (ribbonPasteBusy.current) return;
    if (readOnly || !active || pasteBlocked(document.activeElement as HTMLElement | null)) return;
    const editing = !!(editingId || tableSel?.editing);
    const target = editing ? (document.activeElement as HTMLElement | null) : null;
    const bridge = (window as unknown as { taki?: { clipboard?: { readForPaste(): Promise<{ ok: true; value: ClipboardPastePayload } | { ok: false; error?: { code?: string } }> } } }).taki?.clipboard;
    let got: RibbonPasteRead = { kind: "unavailable" };
    ribbonPasteBusy.current = true;
    try {
      if (bridge) {
        try {
          const r = await bridge.readForPaste();
          got = r.ok ? { kind: "ok", value: r.value } : { kind: "denied" };
        } catch {
          got = { kind: "unavailable" };
        }
      }
      ribbonPasteLatest.current(got, target);
    } finally {
      ribbonPasteBusy.current = false;
    }
  };
  /** Phần sau khi đọc xong (trạng thái mới nhất: slide, hộp thoại, trình chiếu có thể đã đổi trong lúc chờ). */
  const finishRibbonPaste = (res: RibbonPasteRead, target: HTMLElement | null) => {
    if (readOnly || !active || pasteBlocked(document.activeElement as HTMLElement | null)) return;
    if (res.kind === "denied") return host.notify("Không đọc được bảng tạm hệ thống. Hãy thử lại hoặc dùng Ctrl+V.", "warning");
    if (res.kind === "unavailable") {
      // Không có cầu nối tới Main: chỉ còn bảng tạm trong cửa sổ (không áp dụng khi đang sửa chữ).
      if (!target && !editingId && !tableSel?.editing) pasteShapes();
      return;
    }
    const got = res.value;
    const tooLarge = got.tooLarge ?? [];
    if (target) {
      // Đang sửa chữ: chỉ chèn văn bản thuần vào đúng ô đang sửa (như onPaste của ô chữ).
      if (got.text && document.activeElement === target && target.isContentEditable) document.execCommand("insertText", false, sliceChars(got.text, 100_000));
      else if (!got.text && tooLarge.includes("text")) host.notify("Văn bản trên bảng tạm quá lớn để dán.", "warning");
      return;
    }
    if (editingId || tableSel?.editing) return;
    applyPaste({
      taki: got.taki ?? "",
      // Như Ctrl+V: dữ liệu Taki/ảnh quá lớn → báo, không rơi xuống HTML/văn bản.
      takiTooLarge: tooLarge.includes("taki"),
      image: got.image?.byteLength ? new File([got.image], "Ảnh dán.png", { type: "image/png" }) : undefined,
      imageTooLarge: tooLarge.includes("image"),
      htmlTooLarge: tooLarge.includes("html"),
      textTooLarge: tooLarge.includes("text"),
      html: got.html ?? "",
      text: got.text ?? "",
    });
  };
  const ribbonPasteBusy = useRef(false);
  const ribbonPasteLatest = useRef(finishRibbonPaste);
  ribbonPasteLatest.current = finishRibbonPaste;

  /** Hộp chữ mới từ văn bản dán (mỗi dòng một đoạn; giới hạn kích thước). */
  const pasteText = (text: string) => {
    const d = deckRef.current;
    if (!d || readOnly) return;
    const lines = sliceChars(text, 100_000).replace(/\r\n?/g, "\n").split("\n").slice(0, 2000);
    const w = Math.round(d.size.cx * 0.6);
    const h = Math.min(Math.round(d.size.cy * 0.8), Math.max(457200, lines.length * 300000));
    addShape({ id: newId("sh"), kind: "text", name: "Hộp văn bản", ...centerBox(w, h), rot: 0, editable: true, fill: null, paragraphs: lines.map((l) => ({ runs: [{ text: l }] })) });
  };
  // Đổi slide, rời tab, đóng trình biên tập: dừng xem trước hoạt ảnh.
  useEffect(() => () => stopPreview.current?.(), [cur, active]);
  const pasteLatest = useRef(onSystemPaste);
  pasteLatest.current = onSystemPaste;
  useEffect(() => {
    const h = (e: ClipboardEvent) => pasteLatest.current(e);
    document.addEventListener("paste", h);
    return () => document.removeEventListener("paste", h);
  }, []);


  const deleteShapes = () => {
    if (!deckRef.current || readOnly) return;
    const ids = new Set(selShapes.map((s) => s.id));
    if (!ids.size) return;
    // Hiệu ứng của đối tượng bị xóa cũng bỏ theo.
    commit(updateSlide(deckRef.current, cur, (sl) => ({ ...sl, shapes: sl.shapes.filter((s) => !ids.has(s.id)), ...(sl.anims ? { anims: sl.anims.filter((a) => !ids.has(a.target) && !(a.onShape && ids.has(a.onShape))) } : {}) })));
    setSelection(new Set());
  };

  /** Ghi danh sách hiệu ứng của slide hiện tại (không đổi → không tạo bước hoàn tác). */
  const commitAnims = (fn: (list: SlideAnimation[]) => SlideAnimation[]) => {
    const d = deckRef.current;
    const sl = d?.slides[cur];
    if (!d || !sl || readOnly) return;
    const before = sl.anims ?? [];
    const next = fn(before);
    if (JSON.stringify(next) === JSON.stringify(before)) return;
    commit(updateSlide(d, cur, (x) => {
      const n: Slide = { ...x, anims: next };
      if (!next.length) delete n.anims;
      return n;
    }));
  };

  const geoUpdate = (changes: Map<string, Partial<{ x: number; y: number; w: number; h: number; rot: number }>>) => {
    if (!deckRef.current || readOnly) return;
    commit(updateShapes(deckRef.current, cur, new Set(changes.keys()), (s) => {
      const g = changes.get(s.id) ?? {};
      const n = { ...s, ...g };
      // Bảng: co giãn cột/hàng theo khung để tệp lưu ra khớp với khung (PowerPoint dùng độ rộng cột thật).
      if (s.kind === "table" && s.table && ((g.w !== undefined && g.w !== s.w) || (g.h !== undefined && g.h !== s.h))) {
        n.table = scaleTable(s.table, s.w ? (g.w ?? s.w) / s.w : 1, s.h ? (g.h ?? s.h) / s.h : 1);
        n.rot = 0;
      }
      return n;
    }));
  };

  const actions: SlideActions = {
    runToggle(key) {
      if (editingId || tableSel?.editing) {
        document.execCommand({ b: "bold", i: "italic", u: "underline", strike: "strikeThrough" }[key]);
        return;
      }
      const on = !fmt[key];
      if (tableShape) return withCells(cellRuns((r) => ({ ...r, [key]: on ? true : false })));
      withFlushed((d, ids) => updateShapes(d, cur, ids, (s) => mapRuns(s, (r) => ({ ...r, [key]: on ? true : false }))));
    },
    runSet(patch) {
      if ((editingId || tableSel?.editing) && patch.color && Object.keys(patch).length === 1) {
        document.execCommand("foreColor", false, "#" + patch.color);
        return;
      }
      if (tableShape)
        return withCells(cellRuns((r) => {
          const n = { ...r, ...patch };
          if ("highlight" in patch && patch.highlight === undefined) delete n.highlight;
          if (patch.color) delete n.colorRef;
          if (patch.font) delete n.fontRef;
          return n;
        }));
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
      const step = (curSz: number) => (dir > 0 ? SIZES.find((x) => x > curSz) ?? curSz + 8 : [...SIZES].reverse().find((x) => x < curSz) ?? Math.max(1, curSz - 1));
      if (tableShape) return withCells(cellRuns((r) => ({ ...r, sz: step(r.sz ?? 18) })));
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
      if (tableShape)
        return withCells((c) => ({
          ...c,
          paras: c.paras.map((p) => {
            const n = { ...p, ...patch };
            // Căn trái là mặc định: không biến "chưa đặt" thành "l" (tránh thay đổi giả).
            if (patch.align === "l" && p.align === undefined) delete n.align;
            return n;
          }),
        }));
      withFlushed((d, ids) => updateShapes(d, cur, ids, (s) => mapParas(s, (p) => ({ ...p, ...patch }))));
    },
    indent(dir) {
      if (tableShape) return withCells((c) => ({ ...c, paras: c.paras.map((p) => ({ ...p, level: Math.max(0, Math.min(8, (p.level ?? 0) + dir)) || undefined })) }));
      withFlushed((d, ids) => updateShapes(d, cur, ids, (s) => mapParas(s, (p) => ({ ...p, level: Math.max(0, Math.min(8, (p.level ?? 0) + dir)) || undefined }))));
    },
    anchor(a) {
      if (tableShape) return withCells((c) => ({ ...c, anchor: a }));
      withFlushed((d, ids) => updateShapes(d, cur, ids, (s) => ({ ...s, anchor: a })));
    },
    fill(color) {
      if (!deckRef.current) return;
      if (tableShape) return withCells((c) => ({ ...c, fill: color }), `cellfill:${tableShape.id}`);
      commit(updateShapes(deckRef.current, cur, selShapes.filter((s) => s.kind !== "line" && s.kind !== "image").map((s) => s.id), (s) => {
        const n = { ...s, fill: color };
        delete n.fillRef;
        return n;
      }));
    },
    line(line) {
      if (!deckRef.current) return;
      if (tableShape) return actions.tableBorders(line ? "all" : "none", line?.color, line?.width);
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
      if (cmd === "paste") return void pasteFromRibbon();
      if (editingId || tableSel?.editing) {
        document.execCommand(cmd);
        return;
      }
      const c = copyable();
      if (!c.length) return;
      toSystemClipboard("shapes", setClip(c), c);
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
      stopPreview.current?.();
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
    insertTable(rows, cols) {
      const d = deckRef.current;
      if (readOnly || !d) return;
      const w = Math.min(d.size.cx * 0.8, cols * 1.6 * EMU_PER_INCH);
      const h = rows * 0.4 * EMU_PER_INCH;
      const table = newTable(rows, cols, Math.round(w), Math.round(h), d.theme?.colors ?? "4472C4");
      const sz = tableSize(table);
      const id = newId("sh");
      addShape({ id, kind: "table", name: "Bảng", ...centerBox(sz.w, sz.h), rot: 0, editable: true, table });
      setTableSel({ id, ar: 0, ac: 0, fr: 0, fc: 0, editing: true });
    },
    tableRow(below) {
      if (!tableShape) return;
      commitTable(tableShape.id, (t) => insertRow(t, below ? cellRange(t).r1 : cellRange(t).r0, below));
    },
    tableCol(right) {
      if (!tableShape) return;
      commitTable(tableShape.id, (t) => insertCol(t, right ? cellRange(t).c1 : cellRange(t).c0, right));
    },
    tableDeleteRows() {
      if (!tableShape) return;
      const t0 = tableShape.table!;
      const g = cellRange(t0);
      if (g.r1 - g.r0 + 1 >= t0.rows.length) return actions.deleteTable();
      commitTable(tableShape.id, (t) => deleteRows(t, g.r0, g.r1));
      setTableSel(null);
    },
    tableDeleteCols() {
      if (!tableShape) return;
      const t0 = tableShape.table!;
      const g = cellRange(t0);
      if (g.c1 - g.c0 + 1 >= t0.cols.length) return actions.deleteTable();
      commitTable(tableShape.id, (t) => deleteCols(t, g.c0, g.c1));
      setTableSel(null);
    },
    deleteTable() {
      if (!tableShape || !deckRef.current) return;
      flushCell();
      deleteShapes();
    },
    tableMerge() {
      if (!tableShape || !tsel) return;
      // Vùng gộp có thể nở ra để bao ô gộp sẵn ở trên/trái: chọn đúng ô neo của vùng đã gộp (không đứng trên ô bị che).
      const g = expandRange(tableShape.table!, cellRange(tableShape.table!));
      commitTable(tableShape.id, (t) => mergeCells(t, cellRange(t)));
      const nt = deckRef.current?.slides[cur]?.shapes.find((x) => x.id === tableShape.id)?.table;
      const a = nt ? anchorOf(nt, g.r0, g.c0) : { r: g.r0, c: g.c0 };
      setTableSel({ id: tableShape.id, ar: a.r, ac: a.c, fr: a.r, fc: a.c, editing: false });
    },
    tableSplit() {
      if (!tableShape || !tsel) return;
      const g = cellRange(tableShape.table!);
      commitTable(tableShape.id, (t) => splitCell(t, g.r0, g.c0));
    },
    tableBorders(mode, color = "000000", width = 12700) {
      if (!tableShape) return;
      const b: CellBorder | null = mode === "none" ? null : { color, width };
      commitTable(tableShape.id, (t) => {
        const g = cellRange(t);
        return mapCells(t, g, (c) => {
          const n = { ...c, borders: { ...(c.borders ?? {}) } };
          if (mode === "all" || mode === "none") Object.assign(n.borders, { l: b, r: b, t: b, b });
          return n;
        });
      });
    },
    addAnim(cls, preset) {
      const targets = selShapes.filter((x) => x.editable);
      if (!targets.length) return;
      const added = targets.map((t, i): SlideAnimation => ({
        id: newAnimId(),
        target: t.id,
        cls,
        preset,
        ...(presetHasDir(preset) ? { dir: "b" as const } : {}),
        trigger: i === 0 ? "click" : "with",
        duration: defaultDuration(preset),
        delay: 0,
      }));
      commitAnims((l) => [...l, ...added]);
      setAnimSel(added[0].id);
    },
    updateAnim(id, { onShape, iterate, ...patch }) {
      commitAnims((l) => l.map((a) => {
        if (a.id !== id) return a;
        // Hiệu ứng giữ nguyên XML: chỉ đổi kích hoạt (khi bấm vào hình nào) và cách bắt đầu.
        if (!a.preset) {
          if (onShape === undefined && !patch.trigger) return a;
          const r: SlideAnimation = { ...a, ...(patch.trigger ? { trigger: patch.trigger } : {}) };
          if (onShape === null) delete r.onShape;
          else if (onShape) r.onShape = onShape;
          return r;
        }
        const n: SlideAnimation = { ...a, ...patch };
        if (iterate === null) delete n.iterate;
        else if (iterate) n.iterate = iterate;
        if (onShape === null) delete n.onShape;
        else if (onShape) n.onShape = onShape;
        if (patch.cls && !presetsFor(patch.cls).includes(n.preset!)) n.preset = presetsFor(patch.cls)[0];
        if (presetHasDir(n.preset)) n.dir = n.dir ?? "b";
        else delete n.dir;
        if (patch.preset && patch.duration === undefined) n.duration = defaultDuration(n.preset!);
        n.duration = Math.max(0, Math.min(60000, Math.round(n.duration)));
        n.delay = Math.max(0, Math.min(600000, Math.round(n.delay)));
        if (n.iterate) n.iterate = cleanIterate(n.iterate, n.duration);
        return n;
      }));
    },
    animByParagraph(id, on) {
      const src = slide?.anims?.find((x) => x.id === id);
      if (!src?.preset) return;
      const idx = textParas(slide?.shapes ?? [], src.target);
      commitAnims((l) => {
        const i = l.findIndex((a) => a.id === id);
        if (i < 0) return l;
        // Gộp: bỏ các hiệu ứng theo đoạn cùng hình/kiểu/mẫu liền kề, giữ một hiệu ứng cho cả hình.
        const same = (a: SlideAnimation) => a.target === src.target && a.cls === src.cls && a.preset === src.preset && a.onShape === src.onShape && a.para !== undefined;
        if (!on) {
          const { para: _p, ...whole } = l[i];
          return l.filter((a, j) => j === i || !same(a)).map((a) => (a.id === id ? whole : a));
        }
        if (idx.length < 2 || src.para !== undefined) return l;
        const parts = idx.map((pi, k): SlideAnimation => ({ ...src, id: k === 0 ? src.id : newAnimId(), para: pi, trigger: k === 0 ? src.trigger : "click", delay: k === 0 ? src.delay : 0 }));
        return [...l.slice(0, i), ...parts, ...l.slice(i + 1)];
      });
    },
    previewAnims() {
      if (stopPreview.current) {
        stopPreview.current();
        return;
      }
      const root = canvasWrap.current?.querySelector<HTMLElement>(".ps-stage");
      const anims = slide?.anims ?? [];
      if (!root || !anims.length || !deck) return;
      setPreviewing(true);
      // Âm thanh nhúng: cùng trình nạp part (≤ 50 MB, kiểm trước khi đọc) như trình chiếu; dừng khi xem trước dừng.
      stopPreview.current = previewAnimations(root, anims, slide!.shapes, deck.size, () => {
        stopPreview.current = null;
        setPreviewing(false);
      }, soundPlayer(loadMedia));
    },
    removeAnim(id) {
      commitAnims((l) => l.filter((a) => a.id !== id));
      if (animSel === id) setAnimSel(undefined);
    },
    moveAnim(id, delta) {
      commitAnims((l) => {
        const i = l.findIndex((a) => a.id === id);
        const j = i + delta;
        if (i < 0 || j < 0 || j >= l.length) return l;
        const n = [...l];
        [n[i], n[j]] = [n[j], n[i]];
        return n;
      });
    },
    selectAnim(id) {
      setAnimSel(id);
      const a = slide?.anims?.find((x) => x.id === id);
      if (a?.target && slide?.shapes.some((s) => s.id === a.target)) select([a.target]);
    },
    toggleAnimPane() {
      setAnimPane((v) => !v);
    },
    tableStyle(patch) {
      if (!tableShape) return;
      const colors = deckRef.current?.theme?.colors;
      commitTable(tableShape.id, (t) => {
        let n = t;
        if (patch.styleId !== undefined && patch.styleId !== t.styleInfo?.styleId) {
          // Như PowerPoint: áp kiểu bảng bỏ nền và viền đặt trực tiếp trên ô (giữ định dạng chữ).
          n = mapCells(t, { r0: 0, c0: 0, r1: t.rows.length - 1, c1: t.cols.length - 1 }, (c) => {
            const x = { ...c };
            delete x.fill;
            delete x.borders;
            return x;
          });
        }
        return setTableStyle(n, patch, colors);
      });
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

  const loadMedia = useCallback((path: string, maxBytes?: number) => (handleRef.current ? readPart(handleRef.current, path, maxBytes) : Promise.resolve(null)), []);

  // ---------- handle cho shell ----------
  useImperativeHandle(ref, () => ({
    async serialize() {
      // Không thoát chế độ sửa (bộ lưu nháp gọi định kỳ); chỉ commit khi nội dung thực sự đổi.
      flushNotes();
      const d = commitPending();
      if (!d || !handleRef.current) throw new TakiError("PROCESS_FAILED", "deckNotLoaded");
      return savePptx(d, handleRef.current);
    },
    async exportAs(format) {
      const d = commitPending();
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
    } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "c") {
      e.preventDefault();
      copySlides();
    } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "v") {
      // Không chặn: sự kiện paste (bảng tạm hệ thống) xử lý; nếu trình duyệt không phát sự kiện thì dán bảng tạm trong cửa sổ.
      pasteHandled.current = false;
      setTimeout(() => {
        const mem = slideClipboard.get();
        if (!pasteHandled.current && mem) insertSlides(mem.slides, mem.theme, mem.source === clipToken);
      }, 0);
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
    anims: slide?.anims ?? [],
    animSel,
    animPane,
    previewing,
    paraCounts: Object.fromEntries((slide?.shapes ?? []).map((x) => [x.id, x.paragraphs?.filter((p) => p.runs.some((r) => r.text.trim())).length ?? 0])),
    shapeNames: Object.fromEntries((slide?.shapes ?? []).flatMap(function names(x: Shape): [string, string][] {
      // Như PowerPoint: tên đối tượng kèm đoạn chữ đầu để dễ nhận ra.
      const txt = (x.paragraphs ?? []).map((p) => p.runs.map((r) => r.text).join("")).join(" ").trim().slice(0, 40);
      return [[x.id, `${x.name || x.label || "Đối tượng"}${txt ? `: ${txt}` : ""}`], ...(x.children ?? []).flatMap(names)];
    })),
    canAddAnim: !readOnly && selShapes.some((x) => x.editable),
    chartSel: selChart ? selChart.readOnlyReason ?? "" : undefined,
  };
  const trp = trPreview && slide ? transitionStyle(slide) : null;

  return (
    <div className="tk-editor ps-root" ref={pasteRoot} onKeyDown={onRootKey}>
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
          <AnimSplitContext.Provider value={previewSplit}>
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
                setClip(cpy);
                pasteShapes();
              } else if (c === "selectAll") select(slide?.shapes.map((s) => s.id) ?? []);
              else if (c === "pasteKey") {
                pasteHandled.current = false;
                setTimeout(() => {
                  // Không có sự kiện paste: dán bảng tạm trong cửa sổ (không đọc bảng tạm hệ thống ngoài lượt người dùng).
                  if (!pasteHandled.current) pasteShapes();
                }, 0);
              } else actions.clipboard(c);
            }}
            editorRef={editorRef}
            readOnly={readOnly}
            tableSel={tableSel}
            setTableSel={(n) => {
              // Rời ô đang sửa bằng thao tác khác (bấm ô khác, phím): ô cũ tự ghi khi gỡ trình sửa.
              setTableSel(n);
            }}
            onCellText={(id, r, c, paras) => commitTable(id, (t) => setCellParas(t, r, c, paras), false)}
            onTableResize={(id, kind, i, size) => commitTable(id, (t) => (kind === "col" ? resizeColumn(t, i, size) : resizeRow(t, i, size)))}
            onTableAppendRow={(id) => {
              const s = deckRef.current?.slides[cur]?.shapes.find((x) => x.id === id);
              if (!s?.table) return;
              commitTable(id, (t) => insertRow(t, t.rows.length - 1, true));
              const r = s.table.rows.length;
              const c = s.table.rows[r - 1]?.cells.findIndex((x) => !x.merged) ?? 0;
              setTimeout(() => setTableSel({ id, ar: r, ac: Math.max(0, c), fr: r, fc: Math.max(0, c), editing: true }), 0);
            }}
            onTableClear={(id) => commitTable(id, (t) => mapCells(t, cellRange(t), (c) => (c.paras.some((p) => p.runs.some((r) => r.text)) ? { ...c, paras: [{ ...(c.paras[0] ?? {}), runs: [{ ...(c.paras[0]?.runs[0] ?? {}), text: "" }] }] } : c)))}
          />
          </AnimSplitContext.Provider>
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
        {animPane && <AnimPane d={design} a={actions} readOnly={readOnly} onClose={() => setAnimPane(false)} />}
        {panel && !animPane && <FormatPanel f={fmt} a={actions} readOnly={readOnly} onClose={() => setPanel(false)} />}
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
