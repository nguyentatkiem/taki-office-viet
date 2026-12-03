/// <reference lib="webworker" />
import { handleVectorRequest, type VectorRequest } from "../../../packages/docx-engine/src/emf";

/**
 * DOC-01 · Chuyển ảnh EMF/WMF → SVG trong Web Worker: tệp độc (vòng lặp bản ghi dài) không làm treo trình soạn;
 * luồng chính `terminate()` worker khi quá hạn (xem `convertVectorJobs`). Không dùng Node/fs.
 */
self.onmessage = (e: MessageEvent<VectorRequest>) => {
  (self as unknown as Worker).postMessage(handleVectorRequest(e.data));
};
