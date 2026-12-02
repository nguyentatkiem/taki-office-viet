/**
 * Tiến trình tiện ích (utilityProcess) ảnh → PDF: đọc, kiểm, đặt ảnh vào PDF trong TIẾN TRÌNH riêng của hệ điều hành
 * (giới hạn heap/RSS/thời gian do Main đặt) — ảnh lớn/hỏng/động không làm treo hay làm chết Main.
 */
import { ImageJob, type ImageJobRequest } from "./image-job";
import { serveUtility } from "./utility-child";

const job = new ImageJob();
serveUtility((req: ImageJobRequest) => job.handle(req));
