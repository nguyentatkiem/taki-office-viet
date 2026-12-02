import { useEffect, useMemo, useRef, useState } from "react";
import { Icon, isComposing } from "@taki/ui";
import { vnIncludes } from "@taki/vn-tools";

export interface PaletteCommand {
  id: string;
  label: string;
  group: string;
  icon?: string;
  shortcut?: string;
  /** Lý do khi lệnh không dùng được trong ngữ cảnh hiện tại. */
  disabledReason?: string;
  keywords?: string;
  run: () => void;
}

/** Bảng lệnh (CORE-12): tìm lệnh có/không dấu, phản ánh đúng ngữ cảnh. */
export function CommandPalette({ commands, onClose }: { commands: PaletteCommand[]; onClose: () => void }) {
  const [q, setQ] = useState("");
  const [sel, setSel] = useState(0);
  const input = useRef<HTMLInputElement>(null);
  const list = useRef<HTMLDivElement>(null);
  const prevFocus = useRef<HTMLElement | null>(null);
  useEffect(() => {
    prevFocus.current = document.activeElement as HTMLElement | null;
    input.current?.focus();
    return () => prevFocus.current?.focus?.();
  }, []);
  const shown = useMemo(() => {
    const words = q.trim().split(/\s+/).filter(Boolean);
    const m = commands.filter((c) => words.every((w) => vnIncludes(`${c.label} ${c.group} ${c.keywords ?? ""}`, w)));
    // Lệnh dùng được lên trước
    return [...m.filter((c) => !c.disabledReason), ...m.filter((c) => c.disabledReason)].slice(0, 60);
  }, [q, commands]);
  useEffect(() => setSel(0), [q]);
  useEffect(() => {
    list.current?.querySelector<HTMLElement>(`[data-idx="${sel}"]`)?.scrollIntoView({ block: "nearest" });
  }, [sel]);
  const exec = (c?: PaletteCommand) => {
    if (!c || c.disabledReason) return;
    onClose();
    setTimeout(() => c.run(), 0);
  };
  return (
    <div className="tk-backdrop cp-backdrop" onMouseDown={(e) => e.target === e.currentTarget && onClose()}>
      <div className="cp" role="dialog" aria-modal="true" aria-label="Bảng lệnh">
        <div className="cp-search">
          <Icon name="search" size={18} />
          <input
            ref={input}
            value={q}
            onChange={(e) => setQ(e.target.value)}
            placeholder="Tìm lệnh (gõ có dấu hoặc không dấu)…"
            aria-label="Tìm lệnh"
            role="combobox"
            aria-expanded="true"
            aria-controls="cp-list"
            aria-activedescendant={shown[sel] ? `cp-${shown[sel].id}` : undefined}
            onKeyDown={(e) => {
              if (isComposing(e)) return;
              if (e.key === "ArrowDown") {
                e.preventDefault();
                setSel((s) => Math.min(shown.length - 1, s + 1));
              } else if (e.key === "ArrowUp") {
                e.preventDefault();
                setSel((s) => Math.max(0, s - 1));
              } else if (e.key === "Enter") {
                e.preventDefault();
                exec(shown[sel]);
              } else if (e.key === "Escape") {
                e.preventDefault();
                onClose();
              }
            }}
          />
          <kbd className="tk-kbd">Esc</kbd>
        </div>
        <div className="cp-list" id="cp-list" role="listbox" ref={list}>
          {!shown.length && <div className="cp-empty">Không có lệnh khớp “{q}”.</div>}
          {shown.map((c, i) => (
            <div
              key={c.id}
              id={`cp-${c.id}`}
              data-idx={i}
              role="option"
              aria-selected={i === sel}
              aria-disabled={!!c.disabledReason}
              className={`cp-item ${i === sel ? "is-sel" : ""} ${c.disabledReason ? "is-off" : ""}`}
              onMouseEnter={() => setSel(i)}
              onClick={() => exec(c)}
              title={c.disabledReason}
            >
              <span className="cp-icon">
                <Icon name={c.icon ?? "more"} size={16} />
              </span>
              <span className="cp-label">
                {c.label}
                {c.disabledReason && <span className="cp-reason">{c.disabledReason}</span>}
              </span>
              <span className="cp-group">{c.group}</span>
              {c.shortcut && <kbd className="tk-kbd">{c.shortcut}</kbd>}
            </div>
          ))}
        </div>
      </div>
    </div>
  );
}
