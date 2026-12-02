import { useEffect, useState } from "react";
import { Icon, type ToastKind } from "@taki/ui";

export interface Toast {
  id: number;
  kind: ToastKind;
  message: string;
  actions?: { label: string; run: () => void }[];
  sticky?: boolean;
}

let seq = 1;
const listeners = new Set<(t: Toast[]) => void>();
let toasts: Toast[] = [];

function emit() {
  listeners.forEach((l) => l(toasts));
}

export function toast(message: string, kind: ToastKind = "info", actions?: Toast["actions"], sticky = false) {
  const t: Toast = { id: seq++, kind, message, actions, sticky: sticky || kind === "error" };
  toasts = [...toasts.slice(-4), t];
  emit();
  if (!t.sticky) setTimeout(() => dismiss(t.id), actions?.length ? 9000 : 4500);
}

export function dismiss(id: number) {
  toasts = toasts.filter((t) => t.id !== id);
  emit();
}

export function Toasts() {
  const [list, setList] = useState<Toast[]>(toasts);
  useEffect(() => {
    listeners.add(setList);
    return () => void listeners.delete(setList);
  }, []);
  return (
    <div className="sh-toasts" aria-live="polite">
      {list.map((t) => (
        <div key={t.id} className={`sh-toast sh-toast-${t.kind}`} role={t.kind === "error" ? "alert" : "status"}>
          <Icon name={t.kind === "success" ? "check" : t.kind === "info" ? "info" : "warning"} size={16} />
          <div className="sh-toast-msg">{t.message}</div>
          {t.actions?.map((a) => (
            <button
              key={a.label}
              type="button"
              className="sh-toast-act"
              onClick={() => {
                a.run();
                dismiss(t.id);
              }}
            >
              {a.label}
            </button>
          ))}
          <button type="button" className="tk-tool" aria-label="Đóng thông báo" onClick={() => dismiss(t.id)}>
            <Icon name="close" size={14} />
          </button>
        </div>
      ))}
    </div>
  );
}
