import { useCallback, useLayoutEffect, useRef, useState, type PointerEvent as RPE } from "react";
import { expandRange, type Para, type Shape, type TableCell, type TableModel } from "@taki/pptx-engine";
import { isComposing } from "@taki/ui";
import { cellShape, px, shapeBoxStyle, TableView } from "./render";
import { domToParagraphs, paragraphsToHtml, sameParagraphs } from "./richtext";

/** Ô đang chọn trong bảng: (ar,ac) = ô bắt đầu kéo chọn, (fr,fc) = ô đang trỏ (ô sửa chữ). */
export interface TableSel {
  id: string;
  ar: number;
  ac: number;
  fr: number;
  fc: number;
  editing: boolean;
}

export function selRange(t: TableModel, s: Pick<TableSel, "ar" | "ac" | "fr" | "fc">) {
  return expandRange(t, { r0: s.ar, c0: s.ac, r1: s.fr, c1: s.fc });
}

/** Ô neo kế tiếp theo thứ tự đọc (bỏ qua ô bị gộp). dir = 1 tiến, -1 lùi. */
export function nextCell(t: TableModel, r: number, c: number, dir: 1 | -1): { r: number; c: number } | null {
  const C = t.cols.length;
  let i = r * C + c;
  for (;;) {
    i += dir;
    if (i < 0 || i >= t.rows.length * C) return null;
    const rr = Math.floor(i / C);
    const cc = i % C;
    if (!t.rows[rr].cells[cc].merged) return { r: rr, c: cc };
  }
}

/** Ô neo theo hướng mũi tên. */
export function stepCell(t: TableModel, r: number, c: number, dr: number, dc: number): { r: number; c: number } {
  const R = t.rows.length;
  const C = t.cols.length;
  let rr = r;
  let cc = c;
  // nhảy qua toàn bộ ô gộp hiện tại
  const cur = t.rows[r].cells[c];
  if (dr > 0) rr = r + (cur.rowSpan ?? 1);
  else if (dr < 0) rr = r - 1;
  if (dc > 0) cc = c + (cur.span ?? 1);
  else if (dc < 0) cc = c - 1;
  rr = Math.max(0, Math.min(R - 1, rr));
  cc = Math.max(0, Math.min(C - 1, cc));
  // về ô neo
  for (let i = rr; i >= 0; i--) {
    for (let j = cc; j >= 0; j--) {
      const cell = t.rows[i].cells[j];
      if (!cell.merged && i + (cell.rowSpan ?? 1) - 1 >= rr && j + (cell.span ?? 1) - 1 >= cc) return { r: i, c: j };
    }
  }
  return { r: rr, c: cc };
}

export interface TableEditProps {
  shape: Shape;
  sel: TableSel;
  zoom: number;
  readOnly: boolean;
  /** focus=false: không kéo tiêu điểm về khung slide (người dùng vừa bấm sang điều khiển khác). */
  onSelect: (s: TableSel, opts?: { focus?: boolean }) => void;
  /** Ô đang sửa đổi chữ (một bước hoàn tác). */
  onCellText: (r: number, c: number, paras: Para[]) => void;
  /** Đổi độ rộng cột / chiều cao hàng (kéo đường chia). */
  onResize: (kind: "col" | "row", index: number, size: number) => void;
  /** Tab ở ô cuối: thêm hàng mới (như PowerPoint). */
  onAppendRow: () => void;
  editorRef: React.MutableRefObject<HTMLDivElement | null>;
}

/** Bảng đang được chọn để sửa: chọn ô, sửa chữ trong ô, kéo đường chia cột/hàng. Toạ độ theo slide (đã scale bên ngoài). */
export function TableEdit(p: TableEditProps) {
  const { shape, sel } = p;
  const t = shape.table!;
  const hasCells = sel.ar >= 0 && sel.fr >= 0 && sel.fr < t.rows.length && sel.fc < t.cols.length && sel.ar < t.rows.length && sel.ac < t.cols.length;
  const range = hasCells ? selRange(t, sel) : { r0: -1, c0: -1, r1: -2, c1: -2 };
  const [drag, setDrag] = useState<{ kind: "col" | "row"; index: number; start: number; orig: number; cur: number } | null>(null);
  const inSel = (r: number, c: number) => r >= range.r0 && r <= range.r1 && c >= range.c0 && c <= range.c1;

  const cellFromEvent = (e: { target: EventTarget }) => {
    const td = (e.target as HTMLElement).closest?.("td[data-r]") as HTMLElement | null;
    if (!td) return null;
    return { r: Number(td.dataset.r), c: Number(td.dataset.c) };
  };

  const onDown = (e: RPE) => {
    if (e.button !== 0) return;
    const cell = cellFromEvent(e);
    if (!cell) return;
    e.stopPropagation();
    if (sel.editing && cell.r === sel.fr && cell.c === sel.fc) return; // đặt con trỏ trong ô đang sửa
    if (e.shiftKey) p.onSelect({ ...sel, fr: cell.r, fc: cell.c, editing: false });
    else p.onSelect({ id: sel.id, ar: cell.r, ac: cell.c, fr: cell.r, fc: cell.c, editing: false });
  };

  // ---- kéo đường chia ----
  const totalW = t.cols.reduce((a, b) => a + b, 0) || 1;
  const scaleX = shape.w / totalW;
  const colsPx = t.cols.map((w) => px(w * scaleX));
  const rowsPx = t.rows.map((r) => px(r.h));
  const beginResize = (e: RPE, kind: "col" | "row", index: number) => {
    if (p.readOnly) return;
    e.stopPropagation();
    e.preventDefault();
    (e.target as Element).setPointerCapture?.(e.pointerId);
    const orig = kind === "col" ? t.cols[index] * scaleX : t.rows[index].h;
    setDrag({ kind, index, start: kind === "col" ? e.clientX : e.clientY, orig, cur: orig });
  };
  const moveResize = (e: RPE) => {
    if (!drag) return;
    const d = ((drag.kind === "col" ? e.clientX : e.clientY) - drag.start) * (9525 / p.zoom);
    setDrag({ ...drag, cur: Math.max(91440, drag.orig + d) });
  };
  const endResize = () => {
    if (!drag) return;
    if (Math.round(drag.cur) !== Math.round(drag.orig)) p.onResize(drag.kind, drag.index, drag.kind === "col" ? drag.cur / scaleX : drag.cur);
    setDrag(null);
  };
  let acc = 0;
  const colBars = colsPx.slice(0, -1).map((w, i) => {
    acc += w;
    const left = drag?.kind === "col" && drag.index === i ? acc + px(drag.cur - drag.orig) : acc;
    return <span key={`c${i}`} className="ps-tbl-colbar" style={{ left: left - 3 }} title="Kéo để đổi độ rộng cột" onPointerDown={(e) => beginResize(e, "col", i)} />;
  });
  let accY = 0;
  const rowBars = rowsPx.map((h, i) => {
    accY += h;
    const top = drag?.kind === "row" && drag.index === i ? accY + px(drag.cur - drag.orig) : accY;
    return <span key={`r${i}`} className="ps-tbl-rowbar" style={{ top: top - 3 }} title="Kéo để đổi chiều cao hàng" onPointerDown={(e) => beginResize(e, "row", i)} />;
  });

  return (
    <div
      style={{ ...shapeBoxStyle(shape), overflow: "visible" }}
      className="ps-tbl-edit"
      data-shape={shape.id}
      onPointerDown={onDown}
      onPointerMove={moveResize}
      onPointerUp={endResize}
      onPointerCancel={endResize}
      onDoubleClick={(e) => {
        e.stopPropagation();
        const cell = cellFromEvent(e);
        if (cell && !p.readOnly) p.onSelect({ id: sel.id, ar: cell.r, ac: cell.c, fr: cell.r, fc: cell.c, editing: true });
      }}
    >
      <TableView
        table={t}
        width={px(shape.w)}
        height={px(shape.h)}
        selected={(r, c) => !sel.editing && inSel(r, c)}
        renderCell={(r, c, cell) =>
          hasCells && sel.editing && r === sel.fr && c === sel.fc ? (
            <CellEditor key={`${r}:${c}`} cell={cell} editorRef={p.editorRef} onCommit={(paras) => p.onCellText(r, c, paras)}
              onNav={(how, opts) => navigate(how, opts)} />
          ) : null
        }
      />
      {!p.readOnly && !sel.editing && (
        <>
          {colBars}
          {rowBars}
        </>
      )}
    </div>
  );

  function navigate(how: "next" | "prev" | "up" | "down" | "left" | "right" | "exit", opts?: { focus?: boolean }) {
    if (how === "exit") {
      p.onSelect({ ...sel, editing: false }, opts);
      return;
    }
    if (how === "next" || how === "prev") {
      const n = nextCell(t, sel.fr, sel.fc, how === "next" ? 1 : -1);
      if (!n) {
        if (how === "next") p.onAppendRow();
        return;
      }
      p.onSelect({ id: sel.id, ar: n.r, ac: n.c, fr: n.r, fc: n.c, editing: true });
      return;
    }
    const d = { up: [-1, 0], down: [1, 0], left: [0, -1], right: [0, 1] }[how];
    const n = stepCell(t, sel.fr, sel.fc, d[0], d[1]);
    if (n.r === sel.fr && n.c === sel.fc) return;
    p.onSelect({ id: sel.id, ar: n.r, ac: n.c, fr: n.r, fc: n.c, editing: true });
  }
}

/** Con trỏ ở đầu/cuối vùng sửa (để mũi tên nhảy sang ô bên cạnh). */
function caretAt(el: HTMLElement): { start: boolean; end: boolean } {
  const sel = window.getSelection();
  if (!sel || !sel.rangeCount || !sel.isCollapsed) return { start: false, end: false };
  const r = sel.getRangeAt(0);
  const before = document.createRange();
  before.selectNodeContents(el);
  before.setEnd(r.startContainer, r.startOffset);
  const after = document.createRange();
  after.selectNodeContents(el);
  after.setStart(r.endContainer, r.endOffset);
  return { start: before.toString().length === 0, end: after.toString().length === 0 };
}

/** Vùng sửa chữ của một ô, an toàn với IME: chỉ đọc DOM khi rời ô; phím tắt bỏ qua khi đang soạn (isComposing). */
export function CellEditor({ cell, onCommit, onNav, editorRef }: {
  cell: TableCell;
  onCommit: (p: Para[]) => void;
  onNav: (how: "next" | "prev" | "up" | "down" | "left" | "right" | "exit", opts?: { focus?: boolean }) => void;
  editorRef: React.MutableRefObject<HTMLDivElement | null>;
}) {
  const ref = useRef<HTMLDivElement>(null);
  const committed = useRef(false);
  const latest = useRef({ cell, onCommit });
  latest.current = { cell, onCommit };

  const commit = useCallback(() => {
    const el = ref.current;
    if (committed.current || !el || el.dataset.skip === "1") return;
    committed.current = true;
    const c = latest.current.cell;
    const first = c.paras[0]?.runs[0];
    const { text: _t, ...props } = first ?? { text: "" };
    const paras = domToParagraphs(el, props);
    if (!sameParagraphs(paras, c.paras)) latest.current.onCommit(paras);
  }, []);

  useLayoutEffect(() => {
    const el = ref.current!;
    // Dữ liệu run gốc (không gộp chữ đậm/màu do kiểu bảng) — mở/đóng ô không làm đổi dữ liệu; chữ đậm hàng tiêu đề hiển thị qua CSS khung.
    el.innerHTML = paragraphsToHtml({ ...cellShape(latest.current.cell), paragraphs: latest.current.cell.paras });
    editorRef.current = el;
    el.focus();
    const range = document.createRange();
    range.selectNodeContents(el);
    range.collapse(false);
    const s = window.getSelection();
    s?.removeAllRanges();
    s?.addRange(range);
    return () => {
      commit();
      if (editorRef.current === el) editorRef.current = null;
    };
  }, [commit, editorRef]);

  return (
    <div
      ref={ref}
      className="ps-inline-edit ps-cell-edit"
      contentEditable
      suppressContentEditableWarning
      spellCheck={false}
      role="textbox"
      aria-multiline="true"
      aria-label="Nội dung ô bảng"
      style={{ fontWeight: cell.styleBold ? 700 : undefined }}
      onPointerDown={(e) => e.stopPropagation()}
      onDoubleClick={(e) => e.stopPropagation()}
      onKeyDown={(e) => {
        e.stopPropagation();
        if (isComposing(e)) return;
        if (e.key === "Escape") {
          e.preventDefault();
          onNav("exit");
          return;
        }
        if (e.key === "Tab") {
          e.preventDefault();
          onNav(e.shiftKey ? "prev" : "next");
          return;
        }
        if (e.shiftKey || e.ctrlKey || e.metaKey || e.altKey) return;
        const map: Record<string, ["up" | "down" | "left" | "right", "start" | "end"]> = { ArrowUp: ["up", "start"], ArrowLeft: ["left", "start"], ArrowDown: ["down", "end"], ArrowRight: ["right", "end"] };
        const m = map[e.key];
        if (m && ref.current && caretAt(ref.current)[m[1]]) {
          e.preventDefault();
          onNav(m[0]);
        }
      }}
      onPaste={(e) => {
        e.preventDefault();
        document.execCommand("insertText", false, e.clipboardData.getData("text/plain"));
      }}
      onBlur={(e) => {
        const to = e.relatedTarget as HTMLElement | null;
        if (to?.closest(".ps-ribbon, .ps-format")) return;
        // Bấm sang ô khác: TableEdit đổi ô (ô cũ tự ghi khi gỡ). Rời bảng: thoát chế độ sửa.
        if (to?.closest(".ps-tbl-edit")) return;
        onNav("exit", { focus: false });
      }}
    />
  );
}
