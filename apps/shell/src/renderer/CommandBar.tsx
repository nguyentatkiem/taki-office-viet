import { useEffect, useLayoutEffect, useRef, useState, type KeyboardEvent as ReactKeyboardEvent } from "react";
import { createPortal } from "react-dom";
import type { DocFormat } from "@taki/core";
import { t } from "@taki/i18n";
import { Icon } from "@taki/ui";
import { FileBadge } from "./FileBadge";
import { NEW_FORMATS } from "./state";

/** Thanh lệnh chung (UI-04): Tạo mới, Mở, Lưu, In, Xuất, Hoàn tác, Tìm, Cài đặt. */
export function CommandBar({ onHome, canSave, dirty, query, onQuery, onNew, run, printReason }: {
  printReason?: string;
  onHome: boolean;
  canSave: boolean;
  dirty: boolean;
  query: string;
  onQuery: (q: string) => void;
  onNew: (f: DocFormat) => void;
  run: (cmd: string) => void;
}) {
  return (
    <div className="cb" role="toolbar" aria-label="Lệnh chung">
      <NewMenu onNew={onNew} onTemplates={() => run("templates")} />
      <Cmd icon="folder" label="Mở…" kbd="Ctrl+O" onClick={() => run("open")} />
      <span className="cb-sep" />
      <Cmd icon="save" label={t("actions.save")} kbd="Ctrl+S" disabled={!canSave} onClick={() => run("save")} highlight={dirty} />
      <Cmd icon="copyDoc" label="Lưu thành" disabled={!canSave} onClick={() => run("save-as")} />
      <Cmd icon="print" label="In…" kbd="Ctrl+P" disabled={!canSave || !!printReason} onClick={() => run("print")} reason={printReason} />
      <Cmd icon="export" label="Xuất…" disabled={!canSave} onClick={() => run("export")} />
      <span className="cb-sep" />
      <Cmd icon="undo" label={t("actions.undo")} disabled={!canSave} onClick={() => run("undo")} />
      <Cmd icon="redo" label={t("actions.redo")} disabled={!canSave} onClick={() => run("redo")} />
      <Cmd icon="search" label="Tìm…" kbd="Ctrl+F" disabled={!canSave} onClick={() => run("find")} />
      <span className="cb-spacer" />
      {!onHome && (
        <button type="button" className="cb-search cb-palette" onClick={() => run("palette")} aria-label="Tìm lệnh (Alt+Q)">
          <Icon name="search" size={16} />
          <span>Tìm lệnh…</span>
          <kbd className="tk-kbd">Alt+Q</kbd>
        </button>
      )}
      {onHome && (
        <label className="cb-search">
          <Icon name="search" size={16} />
          <input value={query} onChange={(e) => onQuery(e.target.value)} placeholder="Tìm tệp gần đây…" aria-label="Tìm tệp gần đây" />
        </label>
      )}
      <Cmd icon="settings" label={t("actions.settings")} onClick={() => run("settings")} />
    </div>
  );
}

function Cmd({ icon, label, kbd, disabled, onClick, highlight, reason }: { icon: string; label: string; kbd?: string; disabled?: boolean; onClick: () => void; highlight?: boolean; reason?: string }) {
  return (
    <button type="button" className={`cb-btn ${highlight ? "is-hl" : ""}`} disabled={disabled} onClick={onClick} title={reason ?? (kbd ? `${label} (${kbd})` : label)}>
      <Icon name={icon} size={18} />
      <span>{label}</span>
      {kbd && <span className="cb-kbd">{kbd}</span>}
    </button>
  );
}

export function NewMenu({ onNew, onTemplates, compact }: { onNew: (f: DocFormat) => void; onTemplates?: () => void; compact?: boolean }) {
  const [open, setOpen] = useState(false);
  const [pos, setPos] = useState<{ top: number; left: number } | null>(null);
  const ref = useRef<HTMLDivElement>(null);
  const menuRef = useRef<HTMLDivElement>(null);
  const btnRef = useRef<HTMLButtonElement>(null);
  const items = () => [...(menuRef.current?.querySelectorAll<HTMLButtonElement>('[role="menuitem"]') ?? [])];
  // Đóng menu; nếu con trỏ bàn phím đang trong menu thì trả về nút (menu nằm cuối <body> nên không trả thì focus bị mất).
  const closeMenu = () => {
    if (menuRef.current?.contains(document.activeElement)) btnRef.current?.focus();
    setOpen(false);
  };
  useEffect(() => {
    if (!open) return;
    const close = (e: MouseEvent) => {
      const target = e.target as Node;
      if (!ref.current?.contains(target) && !menuRef.current?.contains(target)) setOpen(false);
    };
    const esc = (e: KeyboardEvent) => e.key === "Escape" && closeMenu();
    const dismiss = () => closeMenu();
    window.addEventListener("mousedown", close);
    window.addEventListener("keydown", esc);
    window.addEventListener("resize", dismiss);
    return () => {
      window.removeEventListener("mousedown", close);
      window.removeEventListener("keydown", esc);
      window.removeEventListener("resize", dismiss);
    };
  }, [open]);
  // Menu nằm trong portal (position: fixed) để không bị thanh lệnh/thanh tab (overflow) che mất.
  useLayoutEffect(() => {
    if (!open) {
      setPos(null);
      return;
    }
    const btn = ref.current?.getBoundingClientRect();
    const menu = menuRef.current;
    if (!btn || !menu) return;
    const margin = 8;
    const w = menu.offsetWidth;
    const h = menu.offsetHeight;
    let left = btn.left;
    if (left + w > window.innerWidth - margin) left = Math.max(margin, btn.right - w);
    left = Math.max(margin, Math.min(left, window.innerWidth - w - margin));
    let top = btn.bottom + 4;
    if (top + h > window.innerHeight - margin) top = Math.max(margin, btn.top - h - 4);
    setPos({ top, left });
  }, [open]);
  // Menu nằm cuối <body> (portal) nên Tab từ nút không tới được: khi menu đã hiện thì đưa con trỏ vào mục đầu.
  useEffect(() => {
    if (open && pos) items()[0]?.focus();
  }, [open, pos]);
  const onMenuKey = (e: ReactKeyboardEvent<HTMLDivElement>) => {
    const list = items();
    const i = list.indexOf(document.activeElement as HTMLButtonElement);
    const go = (n: number) => {
      e.preventDefault();
      list[(n + list.length) % list.length]?.focus();
    };
    if (e.key === "ArrowDown") go(i + 1);
    else if (e.key === "ArrowUp") go(i < 0 ? -1 : i - 1);
    else if (e.key === "Home") go(0);
    else if (e.key === "End") go(-1);
    else if (e.key === "Tab") {
      // Tab/Shift+Tab: đi vòng trong menu thay vì rơi xuống cuối trang.
      go(e.shiftKey ? i - 1 : i + 1);
    }
  };
  return (
    <div className="cb-menu-wrap" ref={ref}>
      {compact ? (
        <button ref={btnRef} type="button" className="tb-new" aria-label="Tạo tài liệu mới" aria-haspopup="menu" aria-expanded={open} onClick={() => setOpen(!open)}>
          <Icon name="plus" size={18} />
        </button>
      ) : (
        <button ref={btnRef} type="button" className="cb-btn" aria-haspopup="menu" aria-expanded={open} onClick={() => setOpen(!open)}>
          <Icon name="plus" size={18} />
          <span>Tạo mới</span>
          <Icon name="chevronDown" size={14} />
        </button>
      )}
      {open && createPortal(
        <div
          ref={menuRef}
          className="cb-menu"
          role="menu"
          onKeyDown={onMenuKey}
          style={{ position: "fixed", top: pos?.top ?? 0, left: pos?.left ?? 0, visibility: pos ? "visible" : "hidden" }}
        >
          {NEW_FORMATS.filter((f) => f.format !== "pdf").map((f) => (
            <button
              key={f.format}
              role="menuitem"
              type="button"
              onClick={() => {
                setOpen(false);
                onNew(f.format);
              }}
            >
              <FileBadge format={f.format} size={20} />
              <span>{f.label}</span>
              <small>{f.hint}</small>
            </button>
          ))}
          {onTemplates && (
            <button
              role="menuitem"
              type="button"
              onClick={() => {
                setOpen(false);
                onTemplates();
              }}
            >
              <Icon name="template" size={20} />
              <span>Từ kho mẫu…</span>
            </button>
          )}
        </div>,
        document.body,
      )}
    </div>
  );
}
