import { promises as fsp } from "node:fs";
import { TakiError, type ErrorCode } from "@taki/core";
import { assertImageSize, imageInfo, ImageBatch, MAX_BATCH_BYTES, requiresDecode, type ImageInfo } from "@taki/pdf-ops";

/**
 * Một lần mở ảnh → PDF (PDF-05), chạy trong worker_threads (image-worker.cjs) để giải mã/đặt ảnh không bao giờ
 * làm treo tiến trình Main. Ảnh được đọc TỪNG TỆP MỘT, đặt vào PDF ngay rồi bỏ; có ngân sách byte và điểm ảnh.
 */
export type ImageJobRequest =
  | { op: "begin"; title?: string }
  | { op: "add"; path: string }
  | { op: "addDecoded"; png: Uint8Array; dpiX?: number; dpiY?: number }
  | { op: "finish" };

export type ImageJobReply =
  | { ok: true; kind: "added"; width: number; height: number; pages?: number }
  | { ok: true; kind: "needsDecode"; bytes: Uint8Array; mime: string; info: ImageInfo }
  | { ok: true; kind: "done"; bytes: Uint8Array }
  | { ok: true; kind: "begun" }
  | { ok: false; code: ErrorCode; detail?: string };

const MIME: Record<string, string> = { png: "image/png", jpeg: "image/jpeg", webp: "image/webp", gif: "image/gif", bmp: "image/bmp" };

export class ImageJob {
  private batch: ImageBatch | null = null;
  private bytesRead = 0;

  async handle(req: ImageJobRequest): Promise<ImageJobReply> {
    try {
      switch (req.op) {
        case "begin":
          this.batch = new ImageBatch({ title: req.title });
          this.bytesRead = 0;
          return { ok: true, kind: "begun" };
        case "add": {
          const batch = this.need();
          const st = await fsp.stat(req.path);
          if (!st.isFile()) throw new TakiError("INVALID_FILE", "image.corrupt");
          if (this.bytesRead + st.size > MAX_BATCH_BYTES) throw new TakiError("FORMAT_UNSUPPORTED", "image.batchTooLarge");
          this.bytesRead += st.size;
          const bytes = new Uint8Array(await fsp.readFile(req.path));
          const info = imageInfo(bytes);
          assertImageSize(info);
          // TIFF (một hoặc nhiều trang): bộ đọc riêng có giới hạn, giải mã ngay trong worker này.
          if (info.kind === "tiff") {
            const sizes = await batch.addTiff(bytes);
            return { ok: true, kind: "added", ...sizes[0], pages: sizes.length };
          }
          batch.reserve(info.width, info.height);
          if (requiresDecode(info)) return { ok: true, kind: "needsDecode", bytes, mime: MIME[info.kind] ?? "image/png", info };
          const size = await batch.add({ bytes });
          return { ok: true, kind: "added", ...size };
        }
        case "addDecoded": {
          const size = await this.need().add({ bytes: req.png, info: { dpiX: req.dpiX, dpiY: req.dpiY, orientation: 1 } });
          return { ok: true, kind: "added", ...size };
        }
        case "finish": {
          const bytes = await this.need().finish();
          this.batch = null;
          return { ok: true, kind: "done", bytes };
        }
      }
    } catch (e) {
      const err = e instanceof TakiError ? e : new TakiError("INVALID_FILE", "image.corrupt");
      return { ok: false, code: err.code, detail: err.detail };
    }
  }

  private need(): ImageBatch {
    if (!this.batch) throw new TakiError("PROCESS_FAILED", "image.noBatch");
    return this.batch;
  }
}
