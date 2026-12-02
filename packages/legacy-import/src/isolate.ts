/**
 * Chạy chuyển đổi trong worker_threads riêng: giới hạn heap + thời gian, kết thúc cứng khi quá hạn.
 * Dùng chung cho ứng dụng (apps/shell/out/legacy-worker.cjs) và CLI/MCP (chính tệp bundle CLI chạy ở chế độ worker).
 */
import { fork } from "node:child_process";
import { parentPort, Worker } from "node:worker_threads";
import { TakiError, type ErrorCode } from "@taki/core";
import { convertLegacy, type ConversionResult } from "./index";

export const ISOLATE_DEFAULTS = { timeoutMs: 120_000, heapMb: 2048 };

type Reply = { ok: true; value: ConversionResult } | { ok: false; code: ErrorCode; detail?: string };

export function runIsolated(file: string | URL, bytes: Uint8Array, name: string, opts: { timeoutMs?: number; heapMb?: number; workerData?: unknown } = {}): Promise<ConversionResult> {
  const timeoutMs = opts.timeoutMs ?? ISOLATE_DEFAULTS.timeoutMs;
  const heapMb = opts.heapMb ?? ISOLATE_DEFAULTS.heapMb;
  return new Promise<ConversionResult>((resolve, reject) => {
    const w = new Worker(file, { resourceLimits: { maxOldGenerationSizeMb: heapMb, maxYoungGenerationSizeMb: 64 }, workerData: opts.workerData, stdout: false, stderr: false });
    let settled = false;
    const done = (fn: () => void) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      void w.terminate();
      fn();
    };
    const timer = setTimeout(() => done(() => reject(new TakiError("PROCESS_FAILED", "legacy.timeout"))), timeoutMs);
    w.on("message", (m: Reply) => done(() => (m.ok ? resolve({ ...m.value, bytes: new Uint8Array(m.value.bytes) }) : reject(new TakiError(m.code, m.detail)))));
    w.on("error", (e: Error & { code?: string }) =>
      done(() => reject(e?.code === "ERR_WORKER_OUT_OF_MEMORY" ? new TakiError("FORMAT_UNSUPPORTED", "legacy.tooLarge") : new TakiError("INVALID_FILE", "legacy.corrupt"))),
    );
    w.on("exit", (code) => done(() => reject(new TakiError("PROCESS_FAILED", code ? "legacy.corrupt" : "legacy.timeout"))));
    const copy = bytes.slice();
    w.postMessage({ bytes: copy, name }, [copy.buffer]);
  });
}

/** Phía worker: nhận {bytes, name}, chuyển đổi, trả kết quả (chuyển quyền sở hữu bộ đệm, không sao chép). */
export function serveLegacyWorker(): void {
  parentPort?.once("message", async (msg: { bytes: Uint8Array; name: string }) => {
    try {
      const r = await convertLegacy(msg.bytes, msg.name);
      parentPort!.postMessage({ ok: true, value: r } satisfies Reply, [r.bytes.buffer as ArrayBuffer]);
    } catch (e) {
      const err = e instanceof TakiError ? e : new TakiError("INVALID_FILE", "legacy.corrupt");
      parentPort!.postMessage({ ok: false, code: err.code, detail: err.detail } satisfies Reply);
    }
  });
}

/**
 * Như runIsolated nhưng trong TIẾN TRÌNH con (CLI/MCP): giới hạn heap đặt bằng cờ của chính tiến trình con, không bị
 * NODE_OPTIONS của người gọi nâng lên (cờ V8 trong NODE_OPTIONS áp cho mọi luồng của tiến trình, kể cả worker);
 * tiến trình con chết vì hết bộ nhớ/quá hạn không kéo theo máy chủ MCP. Phía con: `serveLegacyChild()`.
 */
export function runIsolatedProcess(file: string, bytes: Uint8Array, name: string, opts: { timeoutMs?: number; heapMb?: number } = {}): Promise<ConversionResult> {
  const timeoutMs = opts.timeoutMs ?? ISOLATE_DEFAULTS.timeoutMs;
  const heapMb = opts.heapMb ?? ISOLATE_DEFAULTS.heapMb;
  const env: NodeJS.ProcessEnv = { ...process.env, TAKI_LEGACY_CHILD: "1" };
  delete env.NODE_OPTIONS;
  return new Promise<ConversionResult>((resolve, reject) => {
    const child = fork(file, [], {
      execArgv: [`--max-old-space-size=${heapMb}`],
      env,
      serialization: "advanced",
      stdio: ["ignore", "ignore", "pipe", "ipc"],
    });
    let settled = false;
    let stderr = "";
    child.stderr?.on("data", (d: Buffer) => {
      if (stderr.length < 16384) stderr += d.toString("utf8");
    });
    const done = (fn: () => void) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      if (child.exitCode === null && child.signalCode === null) child.kill("SIGKILL");
      fn();
    };
    const timer = setTimeout(() => done(() => reject(new TakiError("PROCESS_FAILED", "legacy.timeout"))), timeoutMs);
    child.on("message", (m: Reply) => done(() => (m.ok ? resolve({ ...m.value, bytes: new Uint8Array(m.value.bytes) }) : reject(new TakiError(m.code, m.detail)))));
    child.on("error", () => done(() => reject(new TakiError("PROCESS_FAILED", "legacy.corrupt"))));
    child.on("exit", (code, signal) =>
      done(() => {
        const oom = /heap out of memory|Reached heap limit|allocation failed/i.test(stderr) || signal === "SIGABRT" || signal === "SIGTRAP" || code === 134;
        reject(oom ? new TakiError("FORMAT_UNSUPPORTED", "legacy.tooLarge") : new TakiError("PROCESS_FAILED", "legacy.corrupt"));
      }),
    );
    child.send({ bytes, name });
  });
}

/** Phía tiến trình con của runIsolatedProcess: nhận một yêu cầu, trả kết quả rồi thoát. */
export function serveLegacyChild(): void {
  process.once("message", async (msg: { bytes: Uint8Array; name: string }) => {
    let reply: Reply;
    try {
      reply = { ok: true, value: await convertLegacy(new Uint8Array(msg.bytes), msg.name) };
    } catch (e) {
      const err = e instanceof TakiError ? e : new TakiError("INVALID_FILE", "legacy.corrupt");
      reply = { ok: false, code: err.code, detail: err.detail };
    }
    process.send?.(reply, () => process.exit(0));
  });
}
