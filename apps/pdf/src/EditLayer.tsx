import { useEffect, useRef, useState } from "react";
import { applyPdfEdits, listPageObjects, type Box, type EditResult, type PageObjects, type PdfEdit } from "@taki/pdf-ops";
import editFontUrl from "../../../packages/pdf-ops/assets/LiberationSans-Regular.ttf?url";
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
export function applyEditsOffThread(bytes: Uint8Array, page: number, edits: PdfEdit[], contentHash: string, fallbackFont: Uint8Array): Promise<EditResult> {
  if (!canWorker()) return applyPdfEdits(bytes, page, edits, { contentHash, fallbackFont });
  return runInWorker<EditResult>({ op: "apply", bytes, page, edits, contentHash, fallbackFont });
}

/**
 * PDF-04 · Sửa đối tượng PDF có sẵn: khung chọn cho đoạn chữ / ảnh của trang, ô sửa chữ và thanh công cụ ảnh.
 * Không vẽ lớp phủ giả: mọi thay đổi đi qua `applyPdfEdits` (viết lại luồng nội dung trang) rồi dựng lại bằng pdf.js.
 */

/** Phông thay thế (Liberation Sans, OFL) khi phông gốc không mã hóa được chữ mới — tài sản đóng gói cục bộ. */
let fontCache: Promise<Uint8Array> | null = null;
export function editFallbackFont(): Promise<Uint8Array> {
  fontCache ??= fetch(new URL(editFontUrl, location.href).href)
    .then(async (r) => {
      if (!r.ok) throw new Error("không nạp được phông thay thế");
      return new Uint8Array(await r.arrayBuffer());
    })
    .catch((e) => {
      fontCache = null;
      throw e;
    });
  return fontCache;
}

export type EditSel = { kind: "text" | "image"; id: number } | null;

export interface EditLayerProps {
  objects: PageObjects;
  selected: EditSel;
  readOnly: boolean;
  busy: boolean;
  /** Hình chữ nhật PDF → khung CSS trên trang (viewport hiện tại). */
  cssRect: (b: Box) => { left: number; top: number; width: number; height: number } | null;
  /** Điểm CSS (so với góc trang) → điểm PDF. */
  toPdf: (pt: { x: number; y: number }) => { x: number; y: number };
  pageW: number;
  pageH: number;
  onSelect: (sel: EditSel) => void;
  onText: (id: number, text: string) => void;
  onDeleteText: (id: number) => void;
  onDeleteImage: (id: number) => void;
  onReplaceImage: (id: number) => void;
  onMoveImage: (id: number, box: Box) => void;
}

type Css = { left: number; top: number; width: number; height: number };

export function EditLayer(p: EditLayerProps) {
  const [draft, setDraft] = useState("");
  const [drag, setDrag] = useState<{ id: number; mode: "move" | "resize"; x: number; y: number; start: Css; cur: Css } | null>(null);
  const composing = useRef(false);
  const selRun = p.selected?.kind === "text" ? p.objects.runs.find((r) => r.id === p.selected!.id) : undefined;
  const selImg = p.selected?.kind === "image" ? p.objects.images.find((r) => r.id === p.selected!.id) : undefined;

  useEffect(() => setDraft(selRun?.text ?? ""), [selRun?.id, selRun?.text]);

  const commitText = () => {
    if (!selRun || p.readOnly || !selRun.editable) return;
    if (draft === selRun.text) return p.onSelect(null);
    if (!draft.trim()) p.onDeleteText(selRun.id);
    else p.onText(selRun.id, draft);
  };

  const finishDrag = () => {
    if (!drag) return;
    const c = drag.cur;
    setDrag(null);
    if (Math.abs(c.left - drag.start.left) < 1 && Math.abs(c.top - drag.start.top) < 1 && Math.abs(c.width - drag.start.width) < 1 && Math.abs(c.height - drag.start.height) < 1) return;
    const a = p.toPdf({ x: c.left, y: c.top });
    const b = p.toPdf({ x: c.left + c.width, y: c.top + c.height });
    p.onMoveImage(drag.id, { x0: Math.min(a.x, b.x), y0: Math.min(a.y, b.y), x1: Math.max(a.x, b.x), y1: Math.max(a.y, b.y) });
  };

  const popAt = (c: Css, wPop: number) => ({ left: Math.max(0, Math.min(c.left, p.pageW - wPop)), top: c.top + c.height + 6 > p.pageH - 120 ? Math.max(0, c.top - 120) : c.top + c.height + 6 });

  return (
    <div className="pf-editlayer" onPointerDown={() => p.selected && p.onSelect(null)} onPointerMove={(e) => {
      if (!drag) return;
      const dx = e.clientX - drag.x, dy = e.clientY - drag.y;
      const s = drag.start;
      setDrag({ ...drag, cur: drag.mode === "move" ? { ...s, left: s.left + dx, top: s.top + dy } : { ...s, width: Math.max(8, s.width + dx), height: Math.max(8, s.height + dy) } });
    }} onPointerUp={finishDrag}>
      {p.objects.images.map((im) => {
        const c = drag?.id === im.id ? drag.cur : p.cssRect(im.box);
        if (!c) return null;
        const sel = selImg?.id === im.id;
        return (
          <div
            key={`i${im.id}`}
            className={`pf-editobj is-image ${sel ? "is-selected" : ""}`}
            style={c}
            role="button"
            tabIndex={0}
            aria-label={`Ảnh${im.width ? ` ${im.width}×${im.height}` : ""}${im.inline ? " (ảnh nội tuyến)" : ""}`}
            onKeyDown={(e) => {
              if (e.key === "Enter" || e.key === " ") p.onSelect({ kind: "image", id: im.id });
              if (sel && (e.key === "Delete" || e.key === "Backspace") && !p.readOnly) p.onDeleteImage(im.id);
            }}
            onPointerDown={(e) => {
              e.stopPropagation();
              if (!sel) return p.onSelect({ kind: "image", id: im.id });
              if (p.readOnly || p.busy || e.button !== 0) return;
              (e.currentTarget.parentElement as HTMLElement).setPointerCapture(e.pointerId);
              setDrag({ id: im.id, mode: "move", x: e.clientX, y: e.clientY, start: c, cur: c });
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
                  setDrag({ id: im.id, mode: "resize", x: e.clientX, y: e.clientY, start: c, cur: c });
                }}
              />
            )}
          </div>
        );
      })}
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
              e.stopPropagation();
              p.onSelect({ kind: "text", id: r.id });
            }}
          />
        );
      })}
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
              disabled={p.readOnly || p.busy || !selRun.editable}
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
              {!selRun.editable && " · phông Type3 (glyph vẽ bằng lệnh) — chưa sửa/xóa được"}
            </div>
            <div className="pf-notepop-actions">
              <button type="button" className="tk-btn" disabled={p.readOnly || p.busy || !selRun.editable} onClick={() => p.onDeleteText(selRun.id)}>Xóa chữ</button>
              <button type="button" className="tk-btn" onClick={() => p.onSelect(null)}>Hủy</button>
              <button type="button" className="tk-btn tk-btn-primary" disabled={p.readOnly || p.busy || !selRun.editable || draft === selRun.text} onClick={commitText}>Áp dụng</button>
            </div>
          </div>
        );
      })()}
      {selImg && !drag && (() => {
        const c = p.cssRect(selImg.box);
        if (!c) return null;
        return (
          <div className="pf-editpop" style={popAt(c, 300)} onPointerDown={(e) => e.stopPropagation()} role="dialog" aria-label="Sửa ảnh">
            <div className="pf-editpop-info">Kéo để di chuyển, kéo góc dưới phải để đổi kích thước.</div>
            <div className="pf-notepop-actions">
              <button type="button" className="tk-btn" disabled={p.readOnly || p.busy || selImg.inline} title={selImg.inline ? "Ảnh nội tuyến: chỉ xóa/di chuyển được" : "Thay bằng ảnh PNG/JPEG khác, giữ vị trí"} onClick={() => p.onReplaceImage(selImg.id)}>Thay ảnh…</button>
              <button type="button" className="tk-btn" disabled={p.readOnly || p.busy} onClick={() => p.onDeleteImage(selImg.id)}>Xóa ảnh</button>
              <button type="button" className="tk-btn" onClick={() => p.onSelect(null)}>Xong</button>
            </div>
          </div>
        );
      })()}
    </div>
  );
}
