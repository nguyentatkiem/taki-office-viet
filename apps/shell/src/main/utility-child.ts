/**
 * Phía tiến trình tiện ích (utilityProcess): nhận {id, req} từ Main, trả {id, reply}.
 * Không import "electron" — tệp này được bundle vào legacy-worker.cjs / image-worker.cjs.
 *
 * Cờ `--max-old-space-size` không áp được cho utilityProcess, nên việc thật chạy trong một luồng worker_threads (cùng
 * tệp bundle) có `resourceLimits.maxOldGenerationSizeMb`: hết heap → luồng bị V8 dừng → tiến trình thoát mã 134, Main
 * báo "quá lớn". Bộ nhớ ngoài heap (ArrayBuffer) vẫn do Main canh RSS.
 */
import { isMainThread, parentPort as threadPort, Worker } from "node:worker_threads";

type ParentPort = { on(ev: "message", cb: (e: { data: unknown }) => void): void; postMessage(m: unknown): void };
type Msg = { id: number; req: never };

/** Mã thoát khi luồng phân tích hết heap (Main hiểu là "quá lớn"). */
export const EXIT_OOM = 134;

export function serveUtility(handler: (req: never) => Promise<unknown>): void {
  if (!isMainThread) {
    // Luồng phân tích.
    threadPort!.on("message", async ({ id, req }: Msg) => {
      const reply = await handler(req);
      threadPort!.postMessage({ id, reply });
    });
    return;
  }
  const port = (process as unknown as { parentPort?: ParentPort }).parentPort;
  if (!port) throw new Error("serveUtility: không chạy trong utilityProcess");
  const arg = process.argv.find((a) => a.startsWith("--taki-heap-mb="));
  const heapMb = Math.max(64, Math.min(Number(arg?.split("=")[1]) || 2048, 8192));
  let worker: Worker;
  try {
    worker = new Worker(__filename, { resourceLimits: { maxOldGenerationSizeMb: heapMb, maxYoungGenerationSizeMb: 64 } });
  } catch (e) {
    // Không tạo được luồng (môi trường lạ): chạy ngay trong tiến trình con — Main vẫn canh RSS và thời gian.
    process.stderr.write(`worker_threads không dùng được: ${String(e)}\n`);
    port.on("message", async (ev) => {
      const { id, req } = ev.data as Msg;
      port.postMessage({ id, reply: await handler(req) });
    });
    return;
  }
  worker.on("message", (m) => port.postMessage(m));
  worker.on("error", (e: Error & { code?: string }) => {
    const oom = e.code === "ERR_WORKER_OUT_OF_MEMORY";
    process.stderr.write(`${oom ? "Reached heap limit" : "worker error"}: ${e.message}\n`);
    process.exit(oom ? EXIT_OOM : 1);
  });
  worker.on("exit", (code) => process.exit(code || 1));
  port.on("message", (ev) => worker.postMessage(ev.data));
}
