import { en } from "./en";
import { vi, type Dict } from "./vi";

export { vi, en };
export type { Dict };
export type Locale = "vi" | "en";

let current: Locale = "vi";
const listeners = new Set<() => void>();

export function setLocale(l: Locale) {
  current = l;
  listeners.forEach((f) => f());
}
export function getLocale(): Locale {
  return current;
}
export function onLocaleChange(f: () => void): () => void {
  listeners.add(f);
  return () => listeners.delete(f);
}

function lookup(obj: unknown, path: string[]): unknown {
  let cur: unknown = obj;
  for (const p of path) {
    if (cur && typeof cur === "object" && p in (cur as Record<string, unknown>)) cur = (cur as Record<string, unknown>)[p];
    else return undefined;
  }
  return cur;
}

/** Dịch khóa dạng "home.title", thay {tham_số}. Thiếu khóa ở locale hiện tại thì dùng tiếng Việt. */
export function t(key: string, params?: Record<string, string | number>): string {
  const path = key.split(".");
  let v = current === "en" ? lookup(en, path) : undefined;
  if (typeof v !== "string") v = lookup(vi, path);
  if (typeof v !== "string") return key;
  if (!params) return v;
  return v.replace(/\{(\w+)\}/g, (_, k: string) => (k in params ? String(params[k]) : `{${k}}`));
}

export function formatBytes(n: number): string {
  if (n < 1024) return `${n} B`;
  if (n < 1024 * 1024) return `${(n / 1024).toFixed(1).replace(".", ",")} KB`;
  return `${(n / 1024 / 1024).toFixed(1).replace(".", ",")} MB`;
}

export function formatDateTime(ms: number): string {
  return new Intl.DateTimeFormat(current === "vi" ? "vi-VN" : "en-GB", { dateStyle: "short", timeStyle: "short" }).format(new Date(ms));
}
