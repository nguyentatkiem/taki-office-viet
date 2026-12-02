import type React from "react";

/** Có đang trong IME composition (Telex/VNI)? Không chạy phím tắt lúc này (VN-01, CORE-08). */
export function isComposing(e: KeyboardEvent | React.KeyboardEvent): boolean {
  const ne = "nativeEvent" in e ? (e.nativeEvent as KeyboardEvent) : e;
  return ne.isComposing || ne.keyCode === 229;
}

export const isMac = typeof navigator !== "undefined" && /Mac/i.test(navigator.platform);

/** Cmd trên Mac, Ctrl trên Win/Linux. */
export function mod(e: KeyboardEvent | React.KeyboardEvent): boolean {
  return isMac ? e.metaKey : e.ctrlKey;
}

export function escapeHtml(s: string): string {
  return s.replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]!);
}

export function debounce<A extends unknown[]>(fn: (...a: A) => void, ms: number) {
  let t: ReturnType<typeof setTimeout> | undefined;
  const d = (...a: A) => {
    clearTimeout(t);
    t = setTimeout(() => fn(...a), ms);
  };
  d.cancel = () => clearTimeout(t);
  return d;
}

/** Khung HTML in A4 tự chứa (không script, CSP chặn mạng) dùng cho xuất PDF. */
export function printDocument(body: string, opts: { title?: string; css?: string; page?: string } = {}): string {
  return `<!doctype html><html lang="vi"><head><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src data: blob:; style-src 'unsafe-inline'; font-src data:"><title>${escapeHtml(opts.title ?? "")}</title><style>@page{size:${opts.page ?? "A4"};margin:0}html,body{margin:0;padding:0}body{font-family:"Times New Roman","Noto Serif","DejaVu Serif",serif;color:#000;-webkit-print-color-adjust:exact;print-color-adjust:exact}${opts.css ?? ""}</style></head><body>${body}</body></html>`;
}
