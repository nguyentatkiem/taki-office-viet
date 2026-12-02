import * as pdfjs from "pdfjs-dist";
import workerUrl from "pdfjs-dist/build/pdf.worker.min.mjs?url";
import type { PDFDocumentProxy, PDFPageProxy, RenderTask } from "pdfjs-dist";

pdfjs.GlobalWorkerOptions.workerSrc = workerUrl;

export { pdfjs };
export type { PDFDocumentProxy, PDFPageProxy };

/** pdf.js có thể chiếm (detach) ArrayBuffer — luôn truyền bản sao. */
export async function loadPdf(bytes: Uint8Array): Promise<PDFDocumentProxy> {
  const task = pdfjs.getDocument({ data: bytes.slice(), isEvalSupported: false, enableXfa: false, stopAtErrors: false });
  return task.promise;
}

export interface PageSize {
  width: number;
  height: number;
}

export async function pageSizes(doc: PDFDocumentProxy): Promise<PageSize[]> {
  const out: PageSize[] = [];
  for (let i = 1; i <= doc.numPages; i++) {
    const p = await doc.getPage(i);
    const vp = p.getViewport({ scale: 1 });
    out.push({ width: vp.width, height: vp.height });
  }
  return out;
}

/** Vẽ trang vào canvas; trả hàm hủy. */
export function renderPage(page: PDFPageProxy, canvas: HTMLCanvasElement, scale: number): { promise: Promise<void>; cancel: () => void } {
  const dpr = Math.min(window.devicePixelRatio || 1, 2);
  const vp = page.getViewport({ scale: scale * dpr });
  canvas.width = Math.floor(vp.width);
  canvas.height = Math.floor(vp.height);
  canvas.style.width = `${Math.floor(vp.width / dpr)}px`;
  canvas.style.height = `${Math.floor(vp.height / dpr)}px`;
  const ctx = canvas.getContext("2d");
  if (!ctx) return { promise: Promise.resolve(), cancel: () => undefined };
  let task: RenderTask | null = page.render({ canvasContext: ctx, viewport: vp });
  return {
    promise: task.promise.then(
      () => undefined,
      (e: { name?: string }) => {
        if (e?.name !== "RenderingCancelledException") throw e;
      },
    ),
    cancel: () => {
      task?.cancel();
      task = null;
    },
  };
}
