import { useEffect, useRef, useState } from "react";
import { applyPdfEdits, listPageObjects, type AddFont, type AddTextSpec, type Align, type Box, type EditResult, type PageObjects, type PdfEdit } from "@taki/pdf-ops";
import editFontUrl from "../../../packages/pdf-ops/assets/LiberationSans-Regular.ttf?url";
import monoFontUrl from "../../../packages/pdf-ops/assets/JetBrainsMono-Regular.ttf?url";
import EditWorker from "./edit.worker?worker";

// ---------- Chạy đọc/sửa trong Web Worker (có hạn giờ; hỏng worker → chạy tại chỗ) ----------

const EDIT_TIMEOUT_MS = 60_000;
let worker: Worker | null = null;
let seq = 0;

class EditJobError extends Error {
  constructor(readonly code: string | undefined, readonly detail: string | undefined, message: string) {
    super(message);
  }
}

function runInWorker<T>(msg: Record<string, unknown>): Promise<T> {
  worker ??= new EditWorker();
  const w = worker;
  const id = ++seq;
  return new Promise<T>((resolve, reject) => {
    const done = () => {
      clearTimeout(timer);
      w.removeEventListener("message", onMsg);
      w.removeEventListener("error", onErr);
      w.removeEventListener("messageerror", onErr);
    };
    const timer = setTimeout(() => {
      done();
      // Quá hạn: hủy worker (không để việc nặng chạy tiếp) — lần sau tạo worker mới.
      w.terminate();
      if (worker === w) worker = null;
      reject(new EditJobError("TIMEOUT", "pdf.timeout", "timeout"));
    }, EDIT_TIMEOUT_MS);
    const onMsg = (e: MessageEvent<{ id: number; ok: boolean; result?: T; error?: { code?: string; detail?: string; message: string } }>) => {
      if (e.data?.id !== id) return;
      done();
      if (e.data.ok) resolve(e.data.result as T);
      else reject(new EditJobError(e.data.error?.code, e.data.error?.detail, e.data.error?.message ?? "edit"));
    };
    const onErr = (e: Event) => {
      e.preventDefault?.();
      done();
      w.terminate();
      if (worker === w) worker = null;
      reject(new EditJobError("WORKER", "pdf.worker", "worker"));
    };
    w.addEventListener("message", onMsg);
    w.addEventListener("error", onErr);
    w.addEventListener("messageerror", onErr);
    w.postMessage({ ...msg, id });
  });
}

const canWorker = () => typeof Worker !== "undefined";

/** Đối tượng sửa được của một trang (trong worker). */
export function listObjectsOffThread(bytes: Uint8Array, page: number): Promise<PageObjects> {
  if (!canWorker()) return listPageObjects(bytes, page);
  return runInWorker<PageObjects>({ op: "list", bytes, page });
}

/** Áp chỉnh sửa (trong worker). */
export function applyEditsOffThread(bytes: Uint8Array, page: number, edits: PdfEdit[], contentHash: string, fallbackFont: Uint8Array, monoFont?: Uint8Array): Promise<EditResult> {
  if (!canWorker()) return applyPdfEdits(bytes, page, edits, { contentHash, fallbackFont, monoFont });
  return runInWorker<EditResult>({ op: "apply", bytes, page, edits, contentHash, fallbackFont, monoFont });
}

/**
 * PDF-04 · Sửa đối tượng PDF có sẵn: khung chọn cho đoạn chữ / ảnh của trang, ô sửa chữ và thanh công cụ ảnh.
 * Không vẽ lớp phủ giả: mọi thay đổi đi qua `applyPdfEdits` (viết lại luồng nội dung trang) rồi dựng lại bằng pdf.js.
 */

/** Phông nhúng (OFL, tài sản đóng gói cục bộ) — nạp một lần. */
const fontCaches = new Map<string, Promise<Uint8Array>>();
function loadFont(url: string): Promise<Uint8Array> {
  let f = fontCaches.get(url);
  if (!f) {
    f = fetch(new URL(url, location.href).href)
      .then(async (r) => {
        if (!r.ok) throw new Error("không nạp được phông chữ");
        return new Uint8Array(await r.arrayBuffer());
      })
      .catch((e) => {
        fontCaches.delete(url);
        throw e;
      });
    fontCaches.set(url, f);
  }
  return f;
}
/** Phông thay thế/phông chữ thêm mới (Liberation Sans) khi phông gốc không mã hóa được chữ mới. */
export const editFallbackFont = () => loadFont(editFontUrl);
/** Phông đơn cách cho chữ thêm mới (JetBrains Mono). */
export const editMonoFont = () => loadFont(monoFontUrl);

export type EditSel = { kind: "text" | "image" | "added"; id: number } | null;

export interface EditLayerProps {
  objects: PageObjects;
  selected: EditSel;
  readOnly: boolean;
  busy: boolean;
  /** Đang thêm nội dung mới: bấm vào trang để đặt khung chữ / ảnh. */
  adding: "text" | "image" | null;
  /** Hình chữ nhật PDF → khung CSS trên trang (viewport hiện tại). */
  cssRect: (b: Box) => { left: number; top: number; width: number; height: number } | null;
  /** Điểm CSS (so với góc trang) → điểm PDF. */
  toPdf: (pt: { x: number; y: number }) => { x: number; y: number };
  pageW: number;
  pageH: number;
  onSelect: (sel: EditSel) => void;
  /** `force`: chữ phông Type3 — người dùng đã đồng ý thay phông. */
  onText: (id: number, text: string, force?: boolean) => void;
  onDeleteText: (id: number) => void;
  onDeleteImage: (id: number) => void;
  onReplaceImage: (id: number) => void;
  onMoveImage: (id: number, box: Box) => void;
  onAddText: (spec: AddTextSpec) => void;
  /** Điểm PDF nơi đặt ảnh mới (mở hộp chọn tệp). */
  onPlaceImage: (box: Box) => void;
  onEditAdded: (id: number, patch: Partial<AddTextSpec>) => void;
  onDeleteAdded: (id: number) => void;
  /** Hủy chế độ thêm. */
  onCancelAdd: () => void;
}

type Css = { left: number; top: number; width: number; height: number };
type Style = { font: AddFont; size: number; color: string; align: Align };
const DEFAULT_STYLE: Style = { font: "sans", size: 12, color: "#000000", align: "left" };

const hex = (c?: [number, number, number]) => (c ? "#" + c.map((v) => Math.round(v * 255).toString(16).padStart(2, "0")).join("") : "#000000");
const rgb01 = (h: string): [number, number, number] => {
  const m = /^#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(h);
  return m ? [parseInt(m[1], 16) / 255, parseInt(m[2], 16) / 255, parseInt(m[3], 16) / 255] : [0, 0, 0];
};

/** Ô chọn phông/cỡ/màu/căn lề cho khung chữ thêm mới. */
function StyleBar({ v, onChange, disabled }: { v: Style; onChange: (s: Style) => void; disabled: boolean }) {
  return (
    <div className="pf-editpop-style">
      <select className="tk-input" aria-label="Phông chữ" value={v.font} disabled={disabled} onChange={(e) => onChange({ ...v, font: e.target.value as AddFont })}>
        <option value="sans">Liberation Sans</option>
        <option value="mono">JetBrains Mono</option>
      </select>
      <input className="tk-input" type="number" aria-label="Cỡ chữ (pt)" min={4} max={200} step={0.5} value={v.size} disabled={disabled} onChange={(e) => onChange({ ...v, size: Math.min(200, Math.max(4, Number(e.target.value) || 12)) })} />
      <input type="color" aria-label="Màu chữ" value={v.color} disabled={disabled} onChange={(e) => onChange({ ...v, color: e.target.value })} />
      <select className="tk-input" aria-label="Căn lề" value={v.align} disabled={disabled} onChange={(e) => onChange({ ...v, align: e.target.value as Align })}>
        <option value="left">Trái</option>
        <option value="center">Giữa</option>
        <option value="right">Phải</option>
      </select>
    </div>
  );
}

export function EditLayer(p: EditLayerProps) {
  const [draft, setDraft] = useState("");
  const [subOk, setSubOk] = useState(false);
  const [style, setStyle] = useState<Style>(DEFAULT_STYLE);
  /** Khung chữ mới đang soạn (tọa độ PDF). */
  const [newBox, setNewBox] = useState<Box | null>(null);
  const [drag, setDrag] = useState<{ kind: "image" | "added"; id: number; mode: "move" | "resize"; x: number; y: number; start: Css; cur: Css } | null>(null);
  const composing = useRef(false);
  const selRun = p.selected?.kind === "text" ? p.objects.runs.find((r) => r.id === p.selected!.id) : undefined;
  const selImg = p.selected?.kind === "image" ? p.objects.images.find((r) => r.id === p.selected!.id) : undefined;
  const selAdd = p.selected?.kind === "added" ? p.objects.added.find((r) => r.id === p.selected!.id) : undefined;

  // Đồng bộ ô soạn + kiểu chữ theo đối tượng đang chọn NGAY TRONG LẦN VẼ (không dùng useEffect): lớp sửa được dựng lại
  // sau mỗi thay đổi nên kiểu chữ về mặc định; effect chạy trễ (cửa sổ bị che/bận) → bấm lưu trước khi effect chạy
  // sẽ ghi phông mặc định thay cho phông của chữ đã thêm.
  const selKey = selRun
    ? `r|${selRun.id}|${selRun.text}`
    : selAdd
      ? `a|${selAdd.id}|${selAdd.kind === "text" ? `${selAdd.text}|${selAdd.font}|${selAdd.size}|${selAdd.align}|${hex(selAdd.color)}` : ""}`
      : "";
  const [syncedKey, setSyncedKey] = useState<string | null>(null);
  if (syncedKey !== selKey) {
    setSyncedKey(selKey);
    setDraft(selRun?.text ?? selAdd?.text ?? "");
    setSubOk(false);
    if (selAdd?.kind === "text") setStyle({ font: selAdd.font ?? "sans", size: selAdd.size ?? 12, color: hex(selAdd.color), align: selAdd.align ?? "left" });
  }
  useEffect(() => {
    if (!p.adding) setNewBox(null);
  }, [p.adding]);

  const canEditRun = !!selRun && (selRun.editable || (!!selRun.substitutable && subOk));
  const commitText = () => {
    if (!selRun || p.readOnly || !canEditRun) return;
    if (draft === selRun.text) return p.onSelect(null);
    if (!draft.trim() && selRun.editable) p.onDeleteText(selRun.id);
    else if (draft.trim()) p.onText(selRun.id, draft, !selRun.editable);
  };
  const specOf = (box: Box, text: string): AddTextSpec => ({ box, text, font: style.font, size: style.size, color: rgb01(style.color), align: style.align });
  const commitNew = () => {
    if (!newBox || !draft.trim() || p.readOnly) return;
    p.onAddText(specOf(newBox, draft));
    setNewBox(null);
  };
  const commitAdded = () => {
    if (!selAdd || p.readOnly) return;
    if (!draft.trim()) return p.onDeleteAdded(selAdd.id);
    const s = specOf(selAdd.box, draft);
    const same = draft === selAdd.text && s.font === selAdd.font && s.size === selAdd.size && s.align === selAdd.align && hex(s.color) === hex(selAdd.color);
    if (same) return p.onSelect(null);
    p.onEditAdded(selAdd.id, { text: s.text, font: s.font, size: s.size, color: s.color, align: s.align });
  };

  const finishDrag = () => {
    if (!drag) return;
    const c = drag.cur;
    setDrag(null);
    if (Math.abs(c.left - drag.start.left) < 1 && Math.abs(c.top - drag.start.top) < 1 && Math.abs(c.width - drag.start.width) < 1 && Math.abs(c.height - drag.start.height) < 1) return;
    const a = p.toPdf({ x: c.left, y: c.top });
    const b = p.toPdf({ x: c.left + c.width, y: c.top + c.height });
    const box = { x0: Math.min(a.x, b.x), y0: Math.min(a.y, b.y), x1: Math.max(a.x, b.x), y1: Math.max(a.y, b.y) };
    if (drag.kind === "image") p.onMoveImage(drag.id, box);
    else p.onEditAdded(drag.id, { box });
  };

  const popAt = (c: Css, wPop: number, hPop = 120) => ({ left: Math.max(0, Math.min(c.left, p.pageW - wPop)), top: c.top + c.height + 6 > p.pageH - hPop ? Math.max(0, c.top - hPop) : c.top + c.height + 6 });

  /** Khung kéo được (ảnh có sẵn, nội dung thêm mới). */
  const movable = (kind: "image" | "added", id: number, box: Box, cls: string, label: string, title?: string) => {
    const c = drag?.kind === kind && drag.id === id ? drag.cur : p.cssRect(box);
    if (!c) return null;
    const sel = p.selected?.kind === kind && p.selected.id === id;
    return (
      <div
        key={`${kind}${id}`}
        className={`pf-editobj ${cls} ${sel ? "is-selected" : ""}`}
        style={c}
        role="button"
        tabIndex={0}
        title={title}
        aria-label={label}
        onKeyDown={(e) => {
          if (e.key === "Enter" || e.key === " ") p.onSelect({ kind, id });
          if (sel && (e.key === "Delete" || e.key === "Backspace") && !p.readOnly) (kind === "image" ? p.onDeleteImage : p.onDeleteAdded)(id);
        }}
        onPointerDown={(e) => {
          e.stopPropagation();
          if (!sel) return p.onSelect({ kind, id });
          if (p.readOnly || p.busy || e.button !== 0) return;
          (e.currentTarget.parentElement as HTMLElement).setPointerCapture(e.pointerId);
          setDrag({ kind, id, mode: "move", x: e.clientX, y: e.clientY, start: c, cur: c });
        }}
      >
        {sel && !p.readOnly && (
          <span
            className="pf-editobj-handle"
            aria-hidden="true"
            onPointerDown={(e) => {
              e.stopPropagation();
              if (p.busy) return;
              (e.currentTarget.parentElement!.parentElement as HTMLElement).setPointerCapture(e.pointerId);
              setDrag({ kind, id, mode: "resize", x: e.clientX, y: e.clientY, start: c, cur: c });
            }}
          />
        )}
      </div>
    );
  };

  const textArea = (label: string, onCommit: () => void, disabled: boolean) => (
    <textarea
      className="tk-input pf-editpop-text"
      autoFocus
      aria-label={label}
      rows={3}
      value={draft}
      disabled={disabled}
      onChange={(e) => setDraft(e.target.value)}
      onCompositionStart={() => (composing.current = true)}
      onCompositionEnd={() => (composing.current = false)}
      onKeyDown={(e) => {
        if (e.nativeEvent.isComposing || composing.current) return;
        // Enter xuống dòng; Ctrl+Enter áp dụng.
        if (e.key === "Enter" && (e.ctrlKey || e.metaKey)) onCommit();
        if (e.key === "Escape") {
          if (newBox) p.onCancelAdd();
          setNewBox(null);
          p.onSelect(null);
        }
      }}
    />
  );

  return (
    <div
      className={`pf-editlayer ${p.adding ? "is-adding" : ""}`}
      onPointerDown={(e) => {
        if (p.adding && !p.readOnly && !p.busy && e.button === 0) {
          const r = e.currentTarget.getBoundingClientRect();
          const cx = e.clientX - r.left;
          const cy = e.clientY - r.top;
          // Khung tính theo HƯỚNG MÀN HÌNH (trang /Rotate vẫn đúng), góc trên-trái tại điểm bấm, rồi đổi sang tọa độ PDF.
          const a = p.toPdf({ x: cx, y: cy });
          const b1 = p.toPdf({ x: cx + 1, y: cy });
          const ptPerPx = Math.hypot(b1.x - a.x, b1.y - a.y) || 1;
          const screenBox = (wPt: number, hPt: number): Box => {
            const wPx = Math.max(Math.min(wPt / ptPerPx, p.pageW - 8 - cx), Math.min(40 / ptPerPx, wPt / ptPerPx));
            const c = p.toPdf({ x: cx + wPx, y: cy + hPt / ptPerPx });
            return { x0: Math.min(a.x, c.x), y0: Math.min(a.y, c.y), x1: Math.max(a.x, c.x), y1: Math.max(a.y, c.y) };
          };
          if (p.adding === "image") return p.onPlaceImage(screenBox(160, 160));
          p.onSelect(null);
          setDraft("");
          // Khung mặc định rộng 220 pt (không vượt mép phải trang); bố cục tự nới chiều cao khi chữ dài.
          setNewBox(screenBox(220, Math.max(style.size * 1.6, 12)));
          return;
        }
        if (p.selected) p.onSelect(null);
      }}
      onPointerMove={(e) => {
        if (!drag) return;
        const dx = e.clientX - drag.x, dy = e.clientY - drag.y;
        const s = drag.start;
        setDrag({ ...drag, cur: drag.mode === "move" ? { ...s, left: s.left + dx, top: s.top + dy } : { ...s, width: Math.max(8, s.width + dx), height: Math.max(8, s.height + dy) } });
      }}
      onPointerUp={finishDrag}
    >
      {p.objects.images.map((im) => movable("image", im.id, im.box, "is-image", `Ảnh${im.width ? ` ${im.width}×${im.height}` : ""}${im.inline ? " (ảnh nội tuyến)" : ""}${im.inForm ? " (trong nhóm đối tượng)" : ""}`))}
      {p.objects.added.map((a) => movable("added", a.id, a.box, `is-added ${a.kind === "image" ? "is-image" : "is-text"}`, a.kind === "image" ? "Ảnh đã thêm" : `Chữ đã thêm: ${a.text}`, a.text))}
      {p.objects.runs.map((r) => {
        const c = p.cssRect(r.box);
        if (!c || !r.text.trim()) return null;
        const sel = selRun?.id === r.id;
        return (
          <div
            key={`t${r.id}`}
            className={`pf-editobj is-text ${sel ? "is-selected" : ""}`}
            style={c}
            role="button"
            tabIndex={0}
            title={r.text}
            aria-label={`Chữ: ${r.text}`}
            onKeyDown={(e) => (e.key === "Enter" || e.key === " ") && p.onSelect({ kind: "text", id: r.id })}
            onPointerDown={(e) => {
              if (p.adding) return;
              e.stopPropagation();
              p.onSelect({ kind: "text", id: r.id });
            }}
          />
        );
      })}
      {newBox && (() => {
        const c = p.cssRect(newBox);
        if (!c) return null;
        return (
          <>
            <div className="pf-editobj is-added is-selected" style={c} aria-hidden="true" />
            <div className="pf-editpop" style={popAt(c, 340, 190)} onPointerDown={(e) => e.stopPropagation()} role="dialog" aria-label="Thêm chữ">
              {textArea("Chữ mới", commitNew, p.readOnly || p.busy)}
              <StyleBar v={style} onChange={setStyle} disabled={p.readOnly || p.busy} />
              <div className="pf-editpop-info">Chữ được ghi thật vào nội dung trang (phông nhúng, chép/tìm được). Enter xuống dòng, Ctrl+Enter để thêm.</div>
              <div className="pf-notepop-actions">
                <button type="button" className="tk-btn" onClick={() => setNewBox(null)}>Hủy</button>
                <button type="button" className="tk-btn tk-btn-primary" disabled={p.readOnly || p.busy || !draft.trim()} onClick={commitNew}>Thêm chữ</button>
              </div>
            </div>
          </>
        );
      })()}
      {selRun && (() => {
        const c = p.cssRect(selRun.box);
        if (!c) return null;
        return (
          <div className="pf-editpop" style={popAt(c, 340)} onPointerDown={(e) => e.stopPropagation()} role="dialog" aria-label="Sửa chữ">
            <input
              className="tk-input"
              autoFocus
              aria-label="Nội dung chữ"
              value={draft}
              disabled={p.readOnly || p.busy || !canEditRun}
              onChange={(e) => setDraft(e.target.value)}
              onCompositionStart={() => (composing.current = true)}
              onCompositionEnd={() => (composing.current = false)}
              onKeyDown={(e) => {
                if (e.nativeEvent.isComposing || composing.current) return;
                if (e.key === "Enter") commitText();
                if (e.key === "Escape") p.onSelect(null);
              }}
            />
            <div className="pf-editpop-info">
              {selRun.baseFont || selRun.fontName} · {Math.round(selRun.visualSize * 10) / 10} pt
              {!selRun.decoded && " · phông không có bảng mã chữ đầy đủ — chữ hiện ra có thể sai"}
              {selRun.inForm && " · nằm trong nhóm đối tượng: trang này nhận bản sao riêng của nhóm"}
              {!selRun.editable && !selRun.substitutable && " · phông Type3 (glyph vẽ bằng lệnh) — chưa sửa/xóa được"}
            </div>
            {!selRun.editable && selRun.substitutable && (
              <label className="pf-editpop-info">
                <input type="checkbox" checked={subOk} disabled={p.readOnly || p.busy} onChange={(e) => setSubOk(e.target.checked)} /> Phông Type3 (glyph vẽ bằng lệnh) không sửa tại chỗ được. Đồng ý viết lại đoạn này bằng phông thay thế (Liberation Sans) cùng vị trí và cỡ — hình dáng chữ sẽ khác bản gốc.
              </label>
            )}
            <div className="pf-notepop-actions">
              <button type="button" className="tk-btn" disabled={p.readOnly || p.busy || !selRun.editable} onClick={() => p.onDeleteText(selRun.id)}>Xóa chữ</button>
              <button type="button" className="tk-btn" onClick={() => p.onSelect(null)}>Hủy</button>
              <button type="button" className="tk-btn tk-btn-primary" disabled={p.readOnly || p.busy || !canEditRun || draft === selRun.text || !draft.trim() && !selRun.editable} onClick={commitText}>Áp dụng</button>
            </div>
          </div>
        );
      })()}
      {selImg && !drag && (() => {
        const c = p.cssRect(selImg.box);
        if (!c) return null;
        return (
          <div className="pf-editpop" style={popAt(c, 300)} onPointerDown={(e) => e.stopPropagation()} role="dialog" aria-label="Sửa ảnh">
            <div className="pf-editpop-info">Kéo để di chuyển, kéo góc dưới phải để đổi kích thước.{selImg.inForm ? " Ảnh nằm trong nhóm đối tượng: trang này nhận bản sao riêng của nhóm." : ""}</div>
            <div className="pf-notepop-actions">
              <button type="button" className="tk-btn" disabled={p.readOnly || p.busy || selImg.inline} title={selImg.inline ? "Ảnh nội tuyến: chỉ xóa/di chuyển được" : "Thay bằng ảnh PNG/JPEG khác, giữ vị trí"} onClick={() => p.onReplaceImage(selImg.id)}>Thay ảnh…</button>
              <button type="button" className="tk-btn" disabled={p.readOnly || p.busy} onClick={() => p.onDeleteImage(selImg.id)}>Xóa ảnh</button>
              <button type="button" className="tk-btn" onClick={() => p.onSelect(null)}>Xong</button>
            </div>
          </div>
        );
      })()}
      {selAdd && !drag && (() => {
        const c = p.cssRect(selAdd.box);
        if (!c) return null;
        if (selAdd.kind === "image")
          return (
            <div className="pf-editpop" style={popAt(c, 300)} onPointerDown={(e) => e.stopPropagation()} role="dialog" aria-label="Ảnh đã thêm">
              <div className="pf-editpop-info">Ảnh đã thêm: kéo để di chuyển, kéo góc dưới phải để đổi kích thước (giữ tỉ lệ).</div>
              <div className="pf-notepop-actions">
                <button type="button" className="tk-btn" disabled={p.readOnly || p.busy} onClick={() => p.onDeleteAdded(selAdd.id)}>Xóa ảnh</button>
                <button type="button" className="tk-btn" onClick={() => p.onSelect(null)}>Xong</button>
              </div>
            </div>
          );
        return (
          <div className="pf-editpop" style={popAt(c, 340, 190)} onPointerDown={(e) => e.stopPropagation()} role="dialog" aria-label="Sửa chữ đã thêm">
            {textArea("Nội dung chữ đã thêm", commitAdded, p.readOnly || p.busy)}
            <StyleBar v={style} onChange={setStyle} disabled={p.readOnly || p.busy} />
            <div className="pf-editpop-info">Kéo khung để di chuyển, kéo góc dưới phải để đổi bề rộng ngắt dòng.</div>
            <div className="pf-notepop-actions">
              <button type="button" className="tk-btn" disabled={p.readOnly || p.busy} onClick={() => p.onDeleteAdded(selAdd.id)}>Xóa khung chữ</button>
              <button type="button" className="tk-btn" onClick={() => p.onSelect(null)}>Hủy</button>
              <button type="button" className="tk-btn tk-btn-primary" disabled={p.readOnly || p.busy} onClick={commitAdded}>Áp dụng</button>
            </div>
          </div>
        );
      })()}
    </div>
  );
}
