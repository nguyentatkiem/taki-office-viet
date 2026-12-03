import { useCallback, useLayoutEffect, useRef, useState, type PointerEvent as RPE } from "react";
import type { Deck, Para, Shape } from "@taki/pptx-engine";
import { isComposing } from "@taki/ui";
import { snapBox, type Guide } from "./ops";
import { domToParagraphs, paragraphsToHtml, sameParagraphs } from "./richtext";
import { px, ShapeView, SlideView } from "./render";
import { nextCell, stepCell, TableEdit, type TableSel } from "./TableEdit";

type Geo = { x: number; y: number; w: number; h: number; rot: number };
type Handle = "nw" | "n" | "ne" | "e" | "se" | "s" | "sw" | "w";
const HANDLES: Handle[] = ["nw", "n", "ne", "e", "se", "s", "sw", "w"];
const PLACEHOLDER = "Nhấp đúp để nhập chữ";
/** Lời nhắc theo vai trò ô (tiêu đề/phụ đề) giống quy ước PowerPoint. */
function hintFor(s: Shape): string {
  const type = s.placeholder?.type ?? "";
  if (type === "title" || type === "ctrTitle" || /^Tiêu đề/.test(s.name ?? "")) return "Nhấp đúp để thêm tiêu đề";
  if (type === "subTitle" || /^Phụ đề/.test(s.name ?? "")) return "Nhấp đúp để thêm phụ đề";
  return PLACEHOLDER;
}

interface Drag {
  mode: "move" | "resize" | "rotate";
  handle?: Handle;
  startX: number;
  startY: number;
  orig: Map<string, Geo>;
  moved: boolean;
}

export interface CanvasProps {
  deck: Deck;
  slideIdx: number;
  zoom: number;
  selection: Set<string>;
  setSelection: (s: Set<string>) => void;
  editingId: string | null;
  setEditingId: (id: string | null) => void;
  /** Ghi thay đổi hình học (một bước hoàn tác). */
  onGeometry: (changes: Map<string, Partial<Geo>>) => void;
  onText: (id: string, paras: Para[]) => void;
  /** "pasteKey": Ctrl+V — không chặn phím để sự kiện paste (bảng tạm hệ thống) chạy; trình biên tập dán bảng tạm trong cửa sổ nếu không có sự kiện. */
  onKeyCommand: (cmd: "delete" | "duplicate" | "copy" | "paste" | "pasteKey" | "cut" | "selectAll") => void;
  editorRef: React.MutableRefObject<HTMLDivElement | null>;
  readOnly: boolean;
  /** Ô bảng đang chọn/sửa (null = không). */
  tableSel: TableSel | null;
  setTableSel: (s: TableSel | null) => void;
  onCellText: (id: string, r: number, c: number, paras: Para[]) => void;
  onTableResize: (id: string, kind: "col" | "row", index: number, size: number) => void;
  onTableAppendRow: (id: string) => void;
  /** Xóa chữ trong các ô đang chọn (Delete khi chọn ô). */
  onTableClear: (id: string) => void;
}

export function Canvas(p: CanvasProps) {
  const { deck, slideIdx, zoom, selection, setSelection, editingId } = p;
  const slide = deck.slides[slideIdx];
  const [preview, setPreview] = useState<Map<string, Geo> | null>(null);
  const [guides, setGuides] = useState<Guide[]>([]);
  const drag = useRef<Drag | null>(null);
  const stageRef = useRef<HTMLDivElement>(null);
  /** Chiều cao thật của bảng đang chọn (hàng tự giãn theo chữ) để khung chọn bao trọn bảng. */
  const [tableH, setTableH] = useState<Record<string, number>>({});

  const shapes = slide?.shapes ?? [];
  const geo = (s: Shape): Geo => preview?.get(s.id) ?? { x: s.x, y: s.y, w: s.w, h: s.h, rot: s.rot };
  const emuPerScreenPx = 9525 / zoom;

  const begin = (e: RPE, mode: Drag["mode"], handle?: Handle, ids?: Set<string>) => {
    if (p.readOnly) return;
    const sel = ids ?? selection;
    const orig = new Map<string, Geo>();
    for (const s of shapes) if (sel.has(s.id) && s.editable) orig.set(s.id, { x: s.x, y: s.y, w: s.w, h: s.h, rot: s.rot });
    if (!orig.size) return;
    drag.current = { mode, handle, startX: e.clientX, startY: e.clientY, orig, moved: false };
    (e.target as Element).setPointerCapture?.(e.pointerId);
  };

  const onMove = (e: RPE) => {
    const d = drag.current;
    if (!d) return;
    const dxs = e.clientX - d.startX;
    const dys = e.clientY - d.startY;
    if (!d.moved && Math.abs(dxs) + Math.abs(dys) < 3) return;
    d.moved = true;
    const dx = dxs * emuPerScreenPx;
    const dy = dys * emuPerScreenPx;
    const next = new Map<string, Geo>();
    if (d.mode === "move") {
      const all = [...d.orig.values()];
      const box = { x: Math.min(...all.map((g) => g.x)) + dx, y: Math.min(...all.map((g) => g.y)) + dy, w: 0, h: 0 };
      box.w = Math.max(...all.map((g) => g.x + g.w)) + dx - box.x;
      box.h = Math.max(...all.map((g) => g.y + g.h)) + dy - box.y;
      const others = shapes.filter((s) => !d.orig.has(s.id));
      const snap = e.altKey ? { dx: 0, dy: 0, guides: [] } : snapBox(box, others, deck.size, 6 * emuPerScreenPx);
      setGuides(snap.guides);
      for (const [id, g] of d.orig) next.set(id, { ...g, x: Math.round(g.x + dx + snap.dx), y: Math.round(g.y + dy + snap.dy) });
    } else if (d.mode === "resize" && d.handle) {
      for (const [id, g] of d.orig) {
        const rad = (-g.rot * Math.PI) / 180;
        const lx = dx * Math.cos(rad) - dy * Math.sin(rad);
        const ly = dx * Math.sin(rad) + dy * Math.cos(rad);
        let { x, y, w, h } = g;
        const hd = d.handle;
        if (hd.includes("e")) w = g.w + lx;
        if (hd.includes("s")) h = g.h + ly;
        if (hd.includes("w")) {
          w = g.w - lx;
          x = g.x + lx;
        }
        if (hd.includes("n")) {
          h = g.h - ly;
          y = g.y + ly;
        }
        if (e.shiftKey && hd.length === 2 && g.h > 0) {
          const ratio = g.w / g.h;
          if (Math.abs(w / ratio - h) > 0) {
            const nh = w / ratio;
            if (hd.includes("n")) y = g.y + g.h - nh;
            h = nh;
          }
        }
        const min = 9525 * 4;
        if (w < min) {
          if (hd.includes("w")) x -= min - w;
          w = min;
        }
        if (h < min) {
          if (hd.includes("n")) y -= min - h;
          h = min;
        }
        next.set(id, { ...g, x: Math.round(x), y: Math.round(y), w: Math.round(w), h: Math.round(h) });
      }
    } else if (d.mode === "rotate") {
      const stage = stageRef.current!.getBoundingClientRect();
      for (const [id, g] of d.orig) {
        const cx = stage.left + px(g.x + g.w / 2) * zoom;
        const cy = stage.top + px(g.y + g.h / 2) * zoom;
        let ang = (Math.atan2(e.clientY - cy, e.clientX - cx) * 180) / Math.PI + 90;
        ang = ((ang % 360) + 360) % 360;
        if (e.shiftKey) ang = Math.round(ang / 15) * 15;
        else if (Math.abs(ang - Math.round(ang / 90) * 90) < 3) ang = Math.round(ang / 90) * 90 % 360;
        next.set(id, { ...g, rot: Math.round(ang * 10) / 10 });
      }
    }
    setPreview(next);
  };

  const onUp = () => {
    const d = drag.current;
    drag.current = null;
    setGuides([]);
    if (d?.moved && preview) p.onGeometry(new Map([...preview].map(([id, g]) => [id, g])));
    setPreview(null);
  };

  const onShapeDown = (e: RPE, s: Shape) => {
    if (e.button !== 0) return;
    if (editingId === s.id) return;
    e.stopPropagation();
    stageRef.current?.focus({ preventScroll: true });
    if (editingId) p.setEditingId(null);
    let sel = selection;
    if (e.shiftKey || e.ctrlKey || e.metaKey) {
      sel = new Set(selection);
      if (sel.has(s.id)) sel.delete(s.id);
      else sel.add(s.id);
      setSelection(sel);
      return;
    }
    if (!selection.has(s.id)) {
      sel = new Set([s.id]);
      setSelection(sel);
    }
    begin(e, "move", undefined, sel);
  };

  const onKey = (e: React.KeyboardEvent) => {
    if (editingId || isComposing(e) || p.readOnly) return;
    const mod = e.ctrlKey || e.metaKey;
    const ts = p.tableSel;
    const tShape = ts && !ts.editing && ts.ar >= 0 ? shapes.find((x) => x.id === ts.id && x.kind === "table" && x.table) : undefined;
    if (ts && tShape?.table) {
      const t = tShape.table;
      const dirs: Record<string, [number, number]> = { ArrowLeft: [0, -1], ArrowRight: [0, 1], ArrowUp: [-1, 0], ArrowDown: [1, 0] };
      const d = dirs[e.key];
      if (d) {
        e.preventDefault();
        const n = stepCell(t, ts.fr, ts.fc, d[0], d[1]);
        p.setTableSel(e.shiftKey ? { ...ts, fr: n.r, fc: n.c } : { ...ts, ar: n.r, ac: n.c, fr: n.r, fc: n.c });
        return;
      }
      if (e.key === "Tab") {
        const n = nextCell(t, ts.fr, ts.fc, e.shiftKey ? -1 : 1);
        // Ô cuối/đầu: để Tab đưa tiêu điểm ra khỏi bảng (không bẫy người dùng bàn phím).
        if (!n) return;
        e.preventDefault();
        p.setTableSel({ ...ts, ar: n.r, ac: n.c, fr: n.r, fc: n.c });
        return;
      }
      if (e.key === "Enter" || e.key === "F2") {
        e.preventDefault();
        p.setTableSel({ ...ts, ar: ts.fr, ac: ts.fc, editing: true });
        return;
      }
      if (e.key === "Delete" || e.key === "Backspace") {
        e.preventDefault();
        p.onTableClear(ts.id);
        return;
      }
      if (e.key === "Escape") {
        e.preventDefault();
        p.setTableSel(null);
        return;
      }
    }
    if ((e.key === "Delete" || e.key === "Backspace") && selection.size) {
      e.preventDefault();
      p.onKeyCommand("delete");
      return;
    }
    if (mod && e.key.toLowerCase() === "d") {
      e.preventDefault();
      p.onKeyCommand("duplicate");
      return;
    }
    if (mod && e.key.toLowerCase() === "c" && selection.size) {
      e.preventDefault();
      p.onKeyCommand("copy");
      return;
    }
    if (mod && e.key.toLowerCase() === "x" && selection.size) {
      e.preventDefault();
      p.onKeyCommand("cut");
      return;
    }
    if (mod && e.key.toLowerCase() === "v") {
      p.onKeyCommand("pasteKey");
      return;
    }
    if (mod && e.key.toLowerCase() === "a") {
      e.preventDefault();
      p.onKeyCommand("selectAll");
      return;
    }
    if (e.key === "Escape") {
      setSelection(new Set());
      return;
    }
    if (e.key === "Enter" && selection.size === 1) {
      const s = shapes.find((x) => selection.has(x.id));
      if (s?.editable && s.paragraphs) {
        e.preventDefault();
        p.setEditingId(s.id);
      }
      return;
    }
    const arrows: Record<string, [number, number]> = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] };
    const a = arrows[e.key];
    if (a && selection.size && !e.altKey) {
      e.preventDefault();
      const step = (e.shiftKey ? 10 : 1) * 9525;
      const ch = new Map<string, Partial<Geo>>();
      for (const s of shapes) if (selection.has(s.id) && s.editable) ch.set(s.id, { x: s.x + a[0] * step, y: s.y + a[1] * step });
      if (ch.size) p.onGeometry(ch);
    }
  };

  useLayoutEffect(() => {
    const next: Record<string, number> = {};
    for (const s of shapes) {
      if (s.kind !== "table" || !selection.has(s.id)) continue;
      const el = stageRef.current?.querySelector<HTMLElement>(`[data-shape="${CSS.escape(s.id)}"] table`);
      if (el) next[s.id] = el.offsetHeight;
    }
    const same = Object.keys(next).length === Object.keys(tableH).length && Object.entries(next).every(([k, v]) => tableH[k] === v);
    if (!same) setTableH(next);
  });

  if (!slide) return <div className="tk-empty">Bản trình chiếu chưa có slide.</div>;
  const W = px(deck.size.cx);
  const H = px(deck.size.cy);
  const selected = shapes.filter((s) => selection.has(s.id));

  return (
    <div className="ps-stage-wrap" onPointerDown={() => {
      if (editingId) p.setEditingId(null);
      setSelection(new Set());
    }}>
      <div
        ref={stageRef}
        className="ps-stage"
        style={{ width: W * zoom, height: H * zoom }}
        tabIndex={0}
        role="application"
        aria-label={`Slide ${slideIdx + 1}. Dùng phím mũi tên để dịch đối tượng, Enter để sửa chữ, Delete để xóa.`}
        onKeyDown={onKey}
        onPointerMove={onMove}
        onPointerUp={onUp}
        onPointerCancel={onUp}
        onPointerDown={(e) => {
          e.stopPropagation();
          if (editingId) p.setEditingId(null);
          if (!e.shiftKey) setSelection(new Set());
          stageRef.current?.focus({ preventScroll: true });
        }}
      >
        <div style={{ transform: `scale(${zoom})`, transformOrigin: "0 0", position: "absolute", left: 0, top: 0 }}>
          <SlideView
            slide={slide}
            deck={deck}
            placeholder={PLACEHOLDER}
            renderShape={(s) => {
              const g = geo(s);
              const shown = { ...s, ...g };
              const tableActive = s.kind === "table" && !!s.table && s.editable && selection.size === 1 && selection.has(s.id) && !preview;
              if (tableActive) {
                const sel = p.tableSel?.id === s.id ? p.tableSel : { id: s.id, ar: -1, ac: -1, fr: -1, fc: -1, editing: false };
                return (
                  <TableEdit
                    key={s.id}
                    shape={shown}
                    sel={sel}
                    zoom={zoom}
                    readOnly={p.readOnly}
                    editorRef={p.editorRef}
                    onSelect={(n, opts) => {
                      if (opts?.focus !== false) stageRef.current?.focus({ preventScroll: true });
                      p.setTableSel(n);
                    }}
                    onCellText={(r, c, paras) => p.onCellText(s.id, r, c, paras)}
                    onResize={(kind, i, size) => p.onTableResize(s.id, kind, i, size)}
                    onAppendRow={() => p.onTableAppendRow(s.id)}
                  />
                );
              }
              return (
                <div
                  key={s.id}
                  className={`ps-shape ${s.editable ? "" : "is-locked"}`}
                  onPointerDown={(e) => onShapeDown(e, s)}
                  onDoubleClick={(e) => {
                    e.stopPropagation();
                    if (!p.readOnly && s.editable && (s.kind === "text" || s.kind === "rect" || s.kind === "ellipse")) {
                      setSelection(new Set([s.id]));
                      p.setEditingId(s.id);
                    }
                    if (!p.readOnly && s.editable && s.kind === "table" && s.table) {
                      const td = (e.target as HTMLElement).closest?.("td[data-r]") as HTMLElement | null;
                      setSelection(new Set([s.id]));
                      if (td) p.setTableSel({ id: s.id, ar: Number(td.dataset.r), ac: Number(td.dataset.c), fr: Number(td.dataset.r), fc: Number(td.dataset.c), editing: true });
                    }
                  }}
                >
                  {editingId === s.id ? (
                    <ShapeView shape={shown}>
                      <InlineText shape={s} onCommit={(paras) => p.onText(s.id, paras)} editorRef={p.editorRef} onExit={() => p.setEditingId(null)} />
                    </ShapeView>
                  ) : (
                    <ShapeView shape={shown} placeholder={s.paragraphs && s.kind === "text" ? hintFor(s) : undefined} />
                  )}
                </div>
              );
            }}
          />
        </div>
        {/* lớp chọn (không scale nét viền) */}
        {selected.map((s) => {
          const g = geo(s);
          const single = selected.length === 1 && s.editable && editingId !== s.id;
          const isTable = single && s.kind === "table" && !!s.table;
          return (
            <div
              key={s.id}
              className={`ps-sel ${s.editable ? "" : "is-locked"} ${editingId === s.id ? "is-editing" : ""} ${isTable ? "is-table" : ""}`}
              style={{ left: px(g.x) * zoom, top: px(g.y) * zoom, width: Math.max(2, px(g.w) * zoom), height: Math.max(2, Math.max(px(g.h), s.kind === "table" ? tableH[s.id] ?? 0 : 0) * zoom), transform: g.rot ? `rotate(${g.rot}deg)` : undefined }}
              onPointerDown={(e) => {
                if (editingId === s.id) return;
                onShapeDown(e, s);
              }}
              onDoubleClick={(e) => {
                e.stopPropagation();
                if (!p.readOnly && s.editable && s.paragraphs) p.setEditingId(s.id);
              }}
            >
              {single && !p.readOnly && (
                <>
                  {HANDLES.map((h) => (
                    <span key={h} className={`ps-handle ps-h-${h}`} onPointerDown={(e) => {
                      e.stopPropagation();
                      begin(e, "resize", h);
                    }} />
                  ))}
                  {s.kind !== "line" && !isTable && <span className="ps-rot" title="Xoay (giữ Shift: bước 15°)" onPointerDown={(e) => {
                    e.stopPropagation();
                    begin(e, "rotate");
                  }} />}
                  {isTable && <span className="ps-tbl-move" role="button" aria-label="Kéo để di chuyển bảng" title="Kéo để di chuyển bảng" onPointerDown={(e) => {
                    e.stopPropagation();
                    begin(e, "move");
                  }}>✥</span>}
                </>
              )}
            </div>
          );
        })}
        {guides.map((g, i) => (
          <div key={i} className={`ps-guide ps-guide-${g.axis}`} style={g.axis === "x" ? { left: px(g.pos) * zoom } : { top: px(g.pos) * zoom }} />
        ))}
      </div>
    </div>
  );
}

/** Vùng sửa chữ trực tiếp, an toàn với IME (chỉ đọc DOM khi rời ô/Escape). */
function InlineText({ shape, onCommit, onExit, editorRef }: { shape: Shape; onCommit: (p: Para[]) => void; onExit: () => void; editorRef: React.MutableRefObject<HTMLDivElement | null> }) {
  const ref = useRef<HTMLDivElement>(null);
  const committed = useRef(false);
  const latest = useRef({ shape, onCommit });
  latest.current = { shape, onCommit };

  const commit = useCallback(() => {
    const el = ref.current;
    if (committed.current || !el || el.dataset.skip === "1") return;
    committed.current = true;
    const { shape: s, onCommit: cb } = latest.current;
    const r = s.paragraphs?.[0]?.runs[0];
    const { text: _t, ...props } = r ?? { text: "" };
    const paras = domToParagraphs(el, props);
    if (!sameParagraphs(paras, s.paragraphs)) cb(paras);
  }, []);

  useLayoutEffect(() => {
    const el = ref.current!;
    el.innerHTML = paragraphsToHtml(latest.current.shape);
    editorRef.current = el;
    el.focus();
    const range = document.createRange();
    const blocks = el.querySelectorAll(":scope > div");
    const empty = !(latest.current.shape.paragraphs ?? []).some((p) => p.runs.some((r) => r.text));
    if (blocks.length && empty) {
      range.setStart(blocks[0], 0);
      range.collapse(true);
    } else if (blocks.length) {
      range.setStart(blocks[0], 0);
      const last = blocks[blocks.length - 1];
      range.setEnd(last, last.childNodes.length);
    } else range.selectNodeContents(el);
    const sel = window.getSelection();
    sel?.removeAllRanges();
    sel?.addRange(range);
    return () => {
      commit();
      if (editorRef.current === el) editorRef.current = null;
    };
  }, [commit, editorRef]);

  return (
    <div
      ref={ref}
      className="ps-inline-edit"
      contentEditable
      suppressContentEditableWarning
      spellCheck={false}
      role="textbox"
      aria-multiline="true"
      aria-label="Nội dung hộp chữ"
      onPointerDown={(e) => e.stopPropagation()}
      onDoubleClick={(e) => e.stopPropagation()}
      onKeyDown={(e) => {
        e.stopPropagation();
        if (isComposing(e)) return;
        if (e.key === "Escape") {
          e.preventDefault();
          onExit();
        }
        if (e.key === "Tab") e.preventDefault();
      }}
      onPaste={(e) => {
        // dán thuần văn bản để không mang HTML lạ vào slide
        e.preventDefault();
        const t = e.clipboardData.getData("text/plain");
        document.execCommand("insertText", false, t);
      }}
      onBlur={(e) => {
        const to = e.relatedTarget as HTMLElement | null;
        if (to?.closest(".ps-ribbon, .ps-format")) return; // giữ chế độ sửa khi bấm thanh công cụ
        onExit();
      }}
    />
  );
}
