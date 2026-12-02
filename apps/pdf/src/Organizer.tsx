import { useEffect, useRef, useState } from "react";
import { Icon, ToolButton } from "@taki/ui";
import { Thumb } from "./PageView";
import type { PDFDocumentProxy, PageSize } from "./pdfjs";

export interface OrganizerProps {
  pdf: PDFDocumentProxy;
  version: number;
  sizes: PageSize[];
  fileName: string;
  readOnly: boolean;
  canUndo: boolean;
  canRedo: boolean;
  onUndo: () => void;
  onRedo: () => void;
  onRotate: (pages: number[], deg: number) => void;
  onDelete: (pages: number[]) => void;
  onReorder: (order: number[]) => void;
  onExtract: (pages: number[]) => void;
  onSplit: (at: number) => void;
  onMerge: (bytes: Uint8Array, name: string) => void;
  onSaveCopy: () => void;
  onStatus: (s: string) => void;
}

function OrgTool({ icon, label, onClick, disabled, title }: { icon: string; label: string; onClick: () => void; disabled?: boolean; title?: string }) {
  return (
    <button type="button" className="pf-ltool" onClick={onClick} disabled={disabled} title={title ?? label}>
      <Icon name={icon} size={16} />
      <span>{label}</span>
    </button>
  );
}

/** UI-13 · Tổ chức trang PDF. */
export function Organizer(p: OrganizerProps) {
  const n = p.sizes.length;
  const [sel, setSel] = useState<number[]>([]);
  const [dragFrom, setDragFrom] = useState<number | null>(null);
  const [dropAt, setDropAt] = useState<number | null>(null);
  const lastClick = useRef<number | null>(null);
  const fileInput = useRef<HTMLInputElement>(null);

  useEffect(() => setSel((s) => s.filter((i) => i < n)), [n, p.version]);
  useEffect(() => {
    const list = [...sel].sort((a, b) => a - b);
    p.onStatus(list.length ? `Đã chọn ${list.length} trang (${list.map((i) => i + 1).join(", ")}) · Tổng số: ${n} trang` : `Tổng số: ${n} trang · Bấm vào trang để chọn, kéo để sắp xếp`);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [sel, n]);

  const toggle = (i: number, e: React.MouseEvent | React.KeyboardEvent) => {
    if (e.shiftKey && lastClick.current !== null) {
      const [a, b] = [Math.min(lastClick.current, i), Math.max(lastClick.current, i)];
      setSel((s) => [...new Set([...s, ...Array.from({ length: b - a + 1 }, (_, k) => a + k)])]);
    } else if (e.ctrlKey || e.metaKey || (e.target as HTMLElement).closest(".pf-card-check")) {
      setSel((s) => (s.includes(i) ? s.filter((x) => x !== i) : [...s, i]));
    } else setSel((s) => (s.length === 1 && s[0] === i ? [] : [i]));
    lastClick.current = i;
  };

  const sorted = [...sel].sort((a, b) => a - b);
  const none = sorted.length === 0 || p.readOnly;

  const move = (from: number, to: number) => {
    if (from === to || from + 1 === to) return;
    const order = Array.from({ length: n }, (_, k) => k);
    const [x] = order.splice(from, 1);
    order.splice(to > from ? to - 1 : to, 0, x);
    p.onReorder(order);
    setSel([order.indexOf(from)]);
  };

  const cardW = 168;

  return (
    <div className="pf-org">
      <div className="pf-org-head">
        <div>
          <h2>Tổ chức trang PDF</h2>
          <p>Sắp xếp, xoay, trích, tách hoặc gộp các trang trong tệp PDF.</p>
        </div>
      </div>
      <div className="tk-toolbar pf-org-tools" role="toolbar" aria-label="Công cụ tổ chức trang">
        <ToolButton icon="undo" label="Hoàn tác" onClick={p.onUndo} disabled={!p.canUndo} />
        <ToolButton icon="redo" label="Làm lại" onClick={p.onRedo} disabled={!p.canRedo} />
        <div className="tk-sep" />
        <OrgTool icon="undo" label="Xoay trái" disabled={none} onClick={() => p.onRotate(sorted, -90)} />
        <OrgTool icon="rotate" label="Xoay phải" disabled={none} onClick={() => p.onRotate(sorted, 90)} />
        <div className="tk-sep" />
        <OrgTool icon="export" label="Trích trang" disabled={sorted.length === 0} title="Lưu các trang đã chọn thành tệp PDF mới" onClick={() => p.onExtract(sorted)} />
        <OrgTool icon="split" label="Tách" disabled={sorted.length !== 1 || sorted[0] === 0} title="Tách tệp thành hai phần, bắt đầu phần thứ hai từ trang đã chọn" onClick={() => p.onSplit(sorted[0])} />
        <OrgTool icon="merge" label="Gộp" disabled={p.readOnly} title="Ghép thêm một tệp PDF vào cuối" onClick={() => fileInput.current?.click()} />
        <OrgTool icon="trash" label="Xóa trang" disabled={none || sorted.length >= n} title={sorted.length >= n ? "Không thể xóa tất cả các trang" : "Xóa các trang đã chọn"} onClick={() => { p.onDelete(sorted); setSel([]); }} />
        <input
          ref={fileInput}
          type="file"
          accept="application/pdf,.pdf"
          hidden
          onChange={async (e) => {
            const f = e.target.files?.[0];
            e.target.value = "";
            if (f) p.onMerge(new Uint8Array(await f.arrayBuffer()), f.name);
          }}
        />
      </div>
      <div className="pf-org-strip">
        <Icon name="pdf" size={16} />
        <strong>{p.fileName}</strong>
        <span className="pf-muted">{n} trang</span>
        <span className="pf-spacer" />
        <button type="button" className="tk-btn tk-btn-primary" onClick={p.onSaveCopy}>
          Lưu bản sao
        </button>
      </div>
      <div className="pf-org-grid" role="listbox" aria-multiselectable="true" aria-label="Các trang">
        {p.sizes.map((s, i) => (
          <div
            key={`${p.version}-${i}`}
            role="option"
            aria-selected={sel.includes(i)}
            tabIndex={0}
            className={`pf-card ${sel.includes(i) ? "is-sel" : ""} ${dropAt === i ? "is-drop" : ""} ${dragFrom === i ? "is-dragging" : ""}`}
            draggable={!p.readOnly}
            onClick={(e) => toggle(i, e)}
            onKeyDown={(e) => {
              if (e.key === " " || e.key === "Enter") {
                e.preventDefault();
                toggle(i, e);
              }
              if (e.altKey && (e.key === "ArrowLeft" || e.key === "ArrowRight") && !p.readOnly) {
                e.preventDefault();
                const to = e.key === "ArrowLeft" ? i - 1 : i + 2;
                if (to >= 0 && to <= n) move(i, to);
              }
            }}
            onDragStart={(e) => {
              setDragFrom(i);
              e.dataTransfer.effectAllowed = "move";
            }}
            onDragOver={(e) => {
              if (dragFrom === null) return;
              e.preventDefault();
              const r = (e.currentTarget as HTMLElement).getBoundingClientRect();
              setDropAt(e.clientX > r.left + r.width / 2 ? i + 1 : i);
            }}
            onDrop={(e) => {
              e.preventDefault();
              if (dragFrom !== null && dropAt !== null) move(dragFrom, dropAt);
              setDragFrom(null);
              setDropAt(null);
            }}
            onDragEnd={() => {
              setDragFrom(null);
              setDropAt(null);
            }}
          >
            <span className="pf-card-check" aria-hidden="true">{sel.includes(i) ? "✓" : ""}</span>
            <div className="pf-card-thumb">
              <Thumb pdf={p.pdf} version={p.version} index={i} size={s} width={s.width > s.height ? cardW : Math.round(cardW * (s.width / s.height) * 1.3)} />
            </div>
            <div className="pf-card-no">{i + 1}</div>
          </div>
        ))}
        {dropAt === n && <div className="pf-dropend" />}
      </div>
      <p className="pf-org-hint">Mẹo: Ctrl/Cmd + bấm để chọn nhiều, Shift + bấm để chọn liên tiếp, Alt + ←/→ để di chuyển trang bằng bàn phím. Thay đổi chỉ ghi vào tệp khi bạn Lưu hoặc Lưu bản sao.</p>
    </div>
  );
}
