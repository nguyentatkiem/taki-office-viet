/**
 * Luồng worker ảnh → PDF: đọc, kiểm, đặt ảnh vào PDF ngoài luồng chính của Main (giới hạn heap do Main đặt),
 * để ảnh lớn/hỏng/động không làm treo ứng dụng.
 */
import { parentPort } from "node:worker_threads";
import { ImageJob, type ImageJobReply, type ImageJobRequest } from "./image-job";

const job = new ImageJob();
parentPort?.on("message", async (msg: { id: number; req: ImageJobRequest }) => {
  const reply: ImageJobReply = await job.handle(msg.req);
  const transfer = reply.ok && (reply.kind === "needsDecode" || reply.kind === "done") ? [reply.bytes.buffer as ArrayBuffer] : [];
  parentPort!.postMessage({ id: msg.id, reply }, transfer);
});
