import type { EditorKind } from "@taki/core";
import type { EditorModule } from "@taki/ui";

/** Nạp trễ từng trình biên tập để Home khởi động nhanh (NFR-02). */
const loaders: Record<EditorKind, () => Promise<EditorModule>> = {
  docs: () => import("@taki/app-docs").then((m) => m.docsEditor),
  sheets: () => import("@taki/app-sheets").then((m) => m.sheetsEditor),
  slides: () => import("@taki/app-slides").then((m) => m.slidesEditor),
  pdf: () => import("@taki/app-pdf").then((m) => m.pdfEditor),
  html: () => import("@taki/app-html").then((m) => m.htmlEditor),
  markdown: () => import("@taki/app-markdown").then((m) => m.markdownEditor),
};

const cache = new Map<EditorKind, Promise<EditorModule>>();
export function loadEditor(kind: EditorKind): Promise<EditorModule> {
  let p = cache.get(kind);
  if (!p) {
    p = loaders[kind]();
    cache.set(kind, p);
    p.catch(() => cache.delete(kind));
  }
  return p;
}
