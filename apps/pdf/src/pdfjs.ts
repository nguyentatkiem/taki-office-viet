import * as pdfjs from "pdfjs-dist";
import workerUrl from "pdfjs-dist/build/pdf.worker.min.mjs?url";
import type { PDFDocumentProxy, PDFPageProxy, RenderTask } from "pdfjs-dist";

pdfjs.GlobalWorkerOptions.workerSrc = workerUrl;

export { pdfjs };
export type { PDFDocumentProxy, PDFPageProxy };

/** pdf.js có thể chiếm (detach) ArrayBuffer — luôn truyền bản sao. Mật khẩu chỉ giữ trong bộ nhớ, không ghi log/nháp. */
export async function loadPdf(bytes: Uint8Array, password?: string): Promise<PDFDocumentProxy> {
  const task = pdfjs.getDocument({ data: bytes.slice(), isEvalSupported: false, enableXfa: false, stopAtErrors: false, password });
  return task.promise;
}

/** Lỗi mật khẩu của pdf.js: "need" (chưa nhập) hoặc "incorrect" (sai). */
export function passwordError(e: unknown): "need" | "incorrect" | null {
  const err = e as { name?: string; code?: number };
  if (err?.name !== "PasswordException") return null;
  return err.code === pdfjs.PasswordResponses.INCORRECT_PASSWORD ? "incorrect" : "need";
}

export interface PdfPermissions {
  print: boolean;
  copy: boolean;
  modify: boolean;
  annotate: boolean;
  fillForms: boolean;
}

/** Quyền theo cờ của tệp (null từ pdf.js = không giới hạn). */
export async function readPermissions(doc: PDFDocumentProxy): Promise<PdfPermissions> {
  const flags = await doc.getPermissions().catch(() => null);
  if (!flags) return { print: true, copy: true, modify: true, annotate: true, fillForms: true };
  const F = pdfjs.PermissionFlag;
  const has = (f: number) => flags.includes(f);
  return {
    print: has(F.PRINT) || has(F.PRINT_HIGH_QUALITY),
    copy: has(F.COPY) || has(F.COPY_FOR_ACCESSIBILITY),
    modify: has(F.MODIFY_CONTENTS) || has(F.ASSEMBLE),
    annotate: has(F.MODIFY_ANNOTATIONS),
    fillForms: has(F.FILL_INTERACTIVE_FORMS) || has(F.MODIFY_ANNOTATIONS),
  };
}

/** Dựng trang ra canvas ở mật độ cho trước (dpi), theo hướng hiển thị (đã áp /Rotate). Dùng cho OCR và che dữ liệu. */
export async function rasterize(doc: PDFDocumentProxy, index: number, dpi: number, opts: { annotations?: boolean } = {}): Promise<{ canvas: HTMLCanvasElement; viewport: ReturnType<PDFPageProxy["getViewport"]> }> {
  const page = await doc.getPage(index + 1);
  const viewport = page.getViewport({ scale: dpi / 72 });
  const canvas = document.createElement("canvas");
  canvas.width = Math.floor(viewport.width);
  canvas.height = Math.floor(viewport.height);
  const ctx = canvas.getContext("2d")!;
  ctx.fillStyle = "#fff";
  ctx.fillRect(0, 0, canvas.width, canvas.height);
  await page.render({ canvasContext: ctx, viewport, annotationMode: opts.annotations === false ? pdfjs.AnnotationMode.DISABLE : pdfjs.AnnotationMode.ENABLE }).promise;
  return { canvas, viewport };
}

export function canvasToPng(canvas: HTMLCanvasElement): Promise<Uint8Array> {
  return new Promise((resolve, reject) =>
    canvas.toBlob((b) => (b ? b.arrayBuffer().then((ab) => resolve(new Uint8Array(ab)), reject) : reject(new Error("toBlob"))), "image/png"),
  );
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
