/// <reference lib="webworker" />
import { applyPdfEdits, listPageObjects } from "../../../packages/pdf-ops/src/edit";

/**
 * PDF-04 · Đọc đối tượng trang và áp chỉnh sửa trong Web Worker: tệp PDF lớn/độc hại (luồng nội dung dài, CMap
 * khổng lồ) không làm treo giao diện; luồng chính có thể hủy worker khi quá hạn.
 */
type Req =
  | { id: number; op: "list"; bytes: Uint8Array; page: number }
  | { id: number; op: "apply"; bytes: Uint8Array; page: number; edits: Parameters<typeof applyPdfEdits>[2]; contentHash: string; fallbackFont: Uint8Array; monoFont?: Uint8Array };

self.onmessage = async (e: MessageEvent<Req>) => {
  const r = e.data;
  const post = (m: unknown, transfer: Transferable[] = []) => (self as unknown as Worker).postMessage(m, transfer);
  try {
    if (r.op === "list") post({ id: r.id, ok: true, result: await listPageObjects(r.bytes, r.page) });
    else {
      const res = await applyPdfEdits(r.bytes, r.page, r.edits, { contentHash: r.contentHash, fallbackFont: r.fallbackFont, monoFont: r.monoFont });
      post({ id: r.id, ok: true, result: res }, [res.bytes.buffer]);
    }
  } catch (err) {
    const x = err as { code?: string; detail?: string; message?: string };
    post({ id: r.id, ok: false, error: { code: x?.code, detail: x?.detail, message: String(x?.message ?? err) } });
  }
};
