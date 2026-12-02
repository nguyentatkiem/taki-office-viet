/// <reference lib="webworker" />
import { estimateSkew } from "../../../packages/pdf-ops/src/deskew";

/** Ước lượng góc nghiêng trang scan trong Web Worker — không chặn giao diện (PDF-05). */
self.onmessage = (e: MessageEvent<{ id: number; gray: Uint8Array; w: number; h: number }>) => {
  const { id, gray, w, h } = e.data;
  try {
    (self as unknown as Worker).postMessage({ id, ok: true, result: estimateSkew(gray, w, h) });
  } catch (err) {
    (self as unknown as Worker).postMessage({ id, ok: false, error: String((err as Error)?.message ?? err) });
  }
};
