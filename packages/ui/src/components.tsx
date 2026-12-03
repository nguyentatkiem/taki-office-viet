import { useEffect, useRef, type ButtonHTMLAttributes, type ReactNode } from "react";
import { Icon } from "./icons";

export function Button({ variant = "default", icon, children, className = "", ...rest }: ButtonHTMLAttributes<HTMLButtonElement> & { variant?: "default" | "primary" | "danger" | "ghost"; icon?: string }) {
  return (
    <button type="button" className={`tk-btn tk-btn-${variant} ${className}`} {...rest}>
      {icon && <Icon name={icon} size={16} />}
      {children && <span>{children}</span>}
    </button>
  );
}

/** Nút công cụ chỉ có icon; label bắt buộc cho screen reader và tooltip. */
export function ToolButton({ icon, label, active, shortcut, className = "", ...rest }: ButtonHTMLAttributes<HTMLButtonElement> & { icon: string; label: string; active?: boolean; shortcut?: string }) {
  const title = shortcut ? `${label} (${shortcut})` : label;
  return (
    <button type="button" className={`tk-tool ${active ? "is-active" : ""} ${className}`} aria-label={label} aria-pressed={active === undefined ? undefined : active} title={rest.disabled && rest.title ? rest.title : title} {...rest}>
      <Icon name={icon} size={17} />
    </button>
  );
}

export function Toolbar({ children, label }: { children: ReactNode; label: string }) {
  return (
    <div className="tk-toolbar" role="toolbar" aria-label={label}>
      {children}
    </div>
  );
}

export function ToolGroup({ children }: { children: ReactNode }) {
  return <div className="tk-toolgroup">{children}</div>;
}

export function Sep() {
  return <div className="tk-sep" role="separator" />;
}

/** Hộp thoại đang mở (theo thứ tự mở): Esc/Tab chỉ do hộp trên cùng xử lý. */
const modalStack: HTMLElement[] = [];
/** Hộp trên cùng: mở sau cùng và không chứa hộp đang mở khác (hiệu ứng của hộp con chạy trước hộp cha). */
function topModal(): HTMLElement | undefined {
  for (let i = modalStack.length - 1; i >= 0; i--) if (!modalStack.some((o) => o !== modalStack[i] && modalStack[i].contains(o))) return modalStack[i];
  return undefined;
}

export function Modal({ title, children, onClose, footer, wide }: { title: string; children: ReactNode; onClose: () => void; footer?: ReactNode; wide?: boolean }) {
  const ref = useRef<HTMLDivElement>(null);
  // onClose thường là hàm mới mỗi lần vẽ: giữ trong ref để hiệu ứng chỉ chạy khi mở/đóng. Trước đây hiệu ứng chạy lại
  // mỗi lần vẽ → trả tiêu điểm về trình soạn rồi lấy lại → vòng lặp cập nhật (React #185) khi trình soạn đang có tiêu điểm.
  const closeRef = useRef(onClose);
  closeRef.current = onClose;
  useEffect(() => {
    const onClose = () => closeRef.current();
    const prev = document.activeElement as HTMLElement | null;
    const el = ref.current;
    const me = el ?? document.createElement("div");
    modalStack.push(me);
    const first = el?.querySelector<HTMLElement>("input,select,textarea,button:not([data-close])");
    // Hộp cha mở cùng lúc với hộp con (hiệu ứng chạy sau) không giành tiêu điểm của hộp con.
    if (topModal() === me) (first ?? el)?.focus();
    const onKey = (e: KeyboardEvent) => {
      // Esc trong lúc gõ bộ gõ (IME) chỉ hủy phần đang soạn, không đóng hộp thoại.
      // Hộp lồng nhau: chỉ hộp trên cùng xử lý phím; chặn các trình nghe khác (kể cả hộp dưới, cũng nghe ở window).
      if (topModal() !== me) return;
      if (e.key === "Escape" && !e.isComposing) {
        e.stopImmediatePropagation();
        e.stopPropagation();
        onClose();
        return;
      }
      if (e.key === "Tab" && el) {
        const f = [...el.querySelectorAll<HTMLElement>("button,input,select,textarea,[tabindex]:not([tabindex='-1'])")].filter((x) => !x.hasAttribute("disabled"));
        if (!f.length) return;
        if (e.shiftKey && document.activeElement === f[0]) {
          e.preventDefault();
          f[f.length - 1].focus();
        } else if (!e.shiftKey && document.activeElement === f[f.length - 1]) {
          e.preventDefault();
          f[0].focus();
        }
      }
    };
    window.addEventListener("keydown", onKey, true);
    return () => {
      window.removeEventListener("keydown", onKey, true);
      const k = modalStack.lastIndexOf(me);
      if (k >= 0) modalStack.splice(k, 1);
      // Trả tiêu điểm cho phần tử trước khi mở — trừ khi thao tác của hộp đã chủ động đưa tiêu điểm đi nơi khác (vd. chèn
      // trường rồi đưa con trỏ về vùng soạn): giành lại sẽ làm phím gõ ngay sau đó đi nhầm chỗ.
      const a = document.activeElement;
      if (!a || a === document.body || (el && el.contains(a))) prev?.focus?.();
    };
  }, []);
  return (
    <div className="tk-backdrop" onMouseDown={(e) => e.target === e.currentTarget && onClose()}>
      <div className={`tk-modal ${wide ? "is-wide" : ""}`} role="dialog" aria-modal="true" aria-label={title} ref={ref} tabIndex={-1}>
        <header className="tk-modal-head">
          <h2>{title}</h2>
          <button type="button" className="tk-tool" aria-label="Đóng" data-close onClick={onClose}>
            <Icon name="close" size={16} />
          </button>
        </header>
        <div className="tk-modal-body">{children}</div>
        {footer && <footer className="tk-modal-foot">{footer}</footer>}
      </div>
    </div>
  );
}

export function Field({ label, children, hint }: { label: string; children: ReactNode; hint?: string }) {
  return (
    <label className="tk-field">
      <span className="tk-field-label">{label}</span>
      {children}
      {hint && <span className="tk-field-hint">{hint}</span>}
    </label>
  );
}

export function Banner({ kind = "info", children, onClose }: { kind?: "info" | "warning" | "error"; children: ReactNode; onClose?: () => void }) {
  return (
    <div className={`tk-banner tk-banner-${kind}`} role={kind === "error" ? "alert" : "status"}>
      <Icon name={kind === "info" ? "info" : "warning"} size={16} />
      <div className="tk-banner-text">{children}</div>
      {onClose && (
        <button type="button" className="tk-tool" aria-label="Ẩn thông báo" onClick={onClose}>
          <Icon name="close" size={14} />
        </button>
      )}
    </div>
  );
}

/** Ô nhập tìm/thay dùng chung cho các editor. */
export function FindBar({ onFind, onReplace, onReplaceAll, onClose, count, current, showReplace, scopeLabel }: {
  onFind: (q: string, dir: 1 | -1) => void;
  onReplace?: (q: string, r: string) => void;
  onReplaceAll?: (q: string, r: string) => void;
  onClose: () => void;
  count: number;
  current: number;
  showReplace: boolean;
  scopeLabel?: string;
}) {
  const q = useRef<HTMLInputElement>(null);
  const r = useRef<HTMLInputElement>(null);
  useEffect(() => q.current?.focus(), []);
  return (
    <div className="tk-findbar" role="search">
      <input
        ref={q}
        className="tk-input"
        placeholder="Tìm (có/không dấu)"
        aria-label="Tìm"
        onChange={(e) => onFind(e.target.value, 1)}
        onKeyDown={(e) => {
          if (e.key === "Enter") onFind(e.currentTarget.value, e.shiftKey ? -1 : 1);
          if (e.key === "Escape") onClose();
        }}
      />
      <span className="tk-findcount" aria-live="polite">
        {count ? `${current + 1}/${count}` : "0 kết quả"}
      </span>
      <ToolButton icon="up" label="Kết quả trước" onClick={() => onFind(q.current?.value ?? "", -1)} />
      <ToolButton icon="down" label="Kết quả sau" onClick={() => onFind(q.current?.value ?? "", 1)} />
      {showReplace && onReplace && (
        <>
          <input ref={r} className="tk-input" placeholder="Thay bằng" aria-label="Thay bằng" />
          <Button onClick={() => onReplace(q.current?.value ?? "", r.current?.value ?? "")}>Thay</Button>
          <Button onClick={() => onReplaceAll?.(q.current?.value ?? "", r.current?.value ?? "")} title={scopeLabel}>
            Thay tất cả{scopeLabel ? ` (${scopeLabel})` : ""}
          </Button>
        </>
      )}
      <ToolButton icon="close" label="Đóng tìm kiếm" onClick={onClose} />
    </div>
  );
}
