import { app, utilityProcess, type UtilityProcess } from "electron";
import { TakiError } from "@taki/core";

/**
 * Chạy việc phân tích tệp không tin cậy (tệp cũ/ODF, ảnh) trong một TIẾN TRÌNH tiện ích riêng của Electron
 * (utilityProcess), không phải luồng trong Main: ảnh/tệp “nổ” bộ nhớ ngoài heap V8 (ArrayBuffer) chỉ làm chết tiến trình
 * con, Main và các tài liệu đang mở không bị ảnh hưởng.
 *
 * - Heap V8: `--max-old-space-size` KHÔNG có tác dụng với utilityProcess (cờ V8 không được áp), nên việc phân tích chạy
 *   trong một luồng `worker_threads` bên trong tiến trình con với `resourceLimits.maxOldGenerationSizeMb = heapMb`
 *   (utility-child.ts); luồng hết heap → tiến trình con thoát mã 134 → báo "quá lớn".
 * - Bộ nhớ thường trú (RSS, gồm cả ArrayBuffer ngoài heap) được theo dõi qua `app.getAppMetrics()`; vượt trần → dừng cứng.
 * - Mỗi lệnh có hạn giờ (tính từ lúc gửi); quá hạn → dừng cứng tiến trình, mọi lệnh còn chờ báo lỗi.
 * - Tối đa MAX_CHILDREN tiến trình con chạy cùng lúc (mọi loại việc): mở 200 tệp một lúc thì xếp hàng, không sinh 200 tiến trình.
 * - Tiến trình con chỉ nhận biến môi trường tối thiểu (không khóa API, token…).
 */

export interface UtilityOptions {
  /** Tên hiển thị trong trình quản lý tác vụ. */
  name: string;
  heapMb: number;
  /** Trần bộ nhớ thường trú của tiến trình con (MB). */
  rssMb: number;
  opTimeoutMs: number;
  /** Mã lỗi (detail) khi quá hạn / hết bộ nhớ / tiến trình chết. */
  errors: { timeout: string; tooLarge: string; died: string };
}

export interface UtilityRpc {
  call<T>(req: unknown): Promise<T>;
  close(): void;
  /** Tiến trình con đã chết/bị dừng (mọi lệnh sau đều lỗi). */
  isDead(): boolean;
}

const RSS_POLL_MS = 250;
/** Số tiến trình con chạy cùng lúc tối đa (chung cho chuyển tệp cũ và ảnh). */
export const MAX_CHILDREN = 3;

// ---------------- Hàng đợi tiến trình con ----------------

let running = 0;
const waiting: (() => void)[] = [];
function acquire(): Promise<void> {
  if (running < MAX_CHILDREN) {
    running++;
    return Promise.resolve();
  }
  return new Promise((resolve) => waiting.push(resolve));
}
function release(): void {
  const next = waiting.shift();
  if (next) next();
  else running = Math.max(0, running - 1);
}
/** Cho kiểm thử: số tiến trình con đang giữ chỗ / đang chờ. */
export const utilityLoad = () => ({ running, waiting: waiting.length });

/** Biến môi trường tối thiểu cho tiến trình con: không chuyển khóa API, token, NODE_OPTIONS hay biến ứng dụng. */
export function childEnv(
  env: NodeJS.ProcessEnv = process.env,
): NodeJS.ProcessEnv {
  const keep = [
    "PATH",
    "SystemRoot",
    "SYSTEMROOT",
    "windir",
    "TEMP",
    "TMP",
    "TMPDIR",
    "HOME",
    "USERPROFILE",
    "LANG",
    "LC_ALL",
    "TZ",
  ];
  const out: NodeJS.ProcessEnv = {};
  for (const k of keep) if (env[k] !== undefined) out[k] = env[k];
  return out;
}

export function startUtility(file: string, opts: UtilityOptions): UtilityRpc {
  // Móc kiểm thử (chỉ bản chưa đóng gói): hạ trần RSS / heap để kiểm đường dừng cứng.
  const testRss = !app.isPackaged
    ? Number(process.env.TAKI_E2E_UTIL_RSS_MB)
    : NaN;
  if (testRss > 0) opts = { ...opts, rssMb: testRss };
  const testHeap = !app.isPackaged
    ? Number(process.env.TAKI_E2E_UTIL_HEAP_MB)
    : NaN;
  if (testHeap > 0) opts = { ...opts, heapMb: testHeap };
  let seq = 0;
  let dead: TakiError | null = null;
  let closed = false;
  const queue: {
    id: number;
    req: unknown;
    resolve: (r: unknown) => void;
    reject: (e: TakiError) => void;
  }[] = [];
  let live: ReturnType<typeof spawn> | null = null;
  // Giữ chỗ trong hàng đợi chung rồi mới sinh tiến trình; lệnh gửi trước đó được giữ lại.
  const ready = acquire().then(() => {
    if (closed) {
      release();
      return;
    }
    live = spawn();
    for (const q of queue.splice(0))
      live.send(q.id, q.req, q.resolve, q.reject);
  });
  void ready;
  const spawn = () => {
    const child: UtilityProcess = utilityProcess.fork(
      file,
      [`--taki-heap-mb=${opts.heapMb}`],
      {
        serviceName: opts.name,
        stdio: ["ignore", "ignore", "pipe"],
        env: childEnv(),
      },
    );
    let released = false;
    const free = () => {
      if (!released) {
        released = true;
        release();
      }
    };
    let stderr = "";
    child.stderr?.on("data", (d: Buffer) => {
      if (stderr.length < 16384) stderr += d.toString("utf8");
    });
    let killedFor: string | null = null;
    const pending = new Map<
      number,
      {
        resolve: (r: unknown) => void;
        reject: (e: TakiError) => void;
        timer: NodeJS.Timeout;
      }
    >();
    const failAll = (e: TakiError) => {
      dead ??= e;
      for (const p of pending.values()) {
        clearTimeout(p.timer);
        p.reject(dead);
      }
      pending.clear();
    };
    const kill = (reason: string) => {
      killedFor ??= reason;
      failAll(
        new TakiError(
          reason === opts.errors.timeout
            ? "PROCESS_FAILED"
            : "FORMAT_UNSUPPORTED",
          reason,
        ),
      );
      child.kill();
    };
    // Theo dõi RSS: ArrayBuffer không tính vào heap V8 nên --max-old-space-size không chặn được.
    const watch = setInterval(() => {
      const pid = child.pid;
      if (!pid) return;
      const m = app.getAppMetrics().find((x) => x.pid === pid);
      // workingSetSize tính theo KB.
      if (m && m.memory.workingSetSize / 1024 > opts.rssMb)
        kill(opts.errors.tooLarge);
    }, RSS_POLL_MS);
    child.on("message", (m: { id: number; reply: unknown }) => {
      const p = pending.get(m?.id);
      if (!p) return;
      pending.delete(m.id);
      clearTimeout(p.timer);
      p.resolve(m.reply);
    });
    child.on("exit", (code) => {
      clearInterval(watch);
      free();
      if (killedFor)
        return failAll(new TakiError("FORMAT_UNSUPPORTED", killedFor));
      const oom =
        /heap out of memory|Reached heap limit|allocation failed|Array buffer allocation/i.test(
          stderr,
        ) ||
        code === 134 ||
        code === 133;
      failAll(
        new TakiError(
          oom ? "FORMAT_UNSUPPORTED" : "PROCESS_FAILED",
          oom ? opts.errors.tooLarge : opts.errors.died,
        ),
      );
    });
    return {
      send(
        id: number,
        req: unknown,
        resolve: (r: unknown) => void,
        reject: (e: TakiError) => void,
      ) {
        if (dead) return reject(dead);
        // Hạn giờ tính từ lúc gửi (không tính thời gian xếp hàng).
        const timer = setTimeout(
          () => kill(opts.errors.timeout),
          opts.opTimeoutMs,
        );
        pending.set(id, { resolve, reject, timer });
        child.postMessage({ id, req });
      },
      close() {
        clearInterval(watch);
        if (!dead) dead = new TakiError("PROCESS_FAILED", opts.errors.died);
        failAll(dead);
        child.kill();
        free();
      },
    };
  };
  return {
    call<T>(req: unknown): Promise<T> {
      if (dead) return Promise.reject(dead);
      const id = ++seq;
      return new Promise<T>((resolve, reject) => {
        const res = resolve as (r: unknown) => void;
        if (live) live.send(id, req, res, reject);
        else queue.push({ id, req, resolve: res, reject });
      });
    },
    isDead: () => dead !== null,
    close() {
      if (closed) return;
      closed = true;
      if (live) live.close();
      else {
        dead ??= new TakiError("PROCESS_FAILED", opts.errors.died);
        for (const q of queue.splice(0)) q.reject(dead);
      }
    },
  };
}
