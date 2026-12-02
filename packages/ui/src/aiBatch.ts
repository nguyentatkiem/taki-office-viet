import type { AiRequest, AiResult, AiService } from "./ai";

/**
 * AG-07 · Luồng AI hàng loạt: chạy một lệnh AI trên nhiều mục (đoạn văn, khối Markdown, ô bảng tính)
 * với giới hạn đồng thời, thử lại có giãn cách khi nhà cung cấp giới hạn tốc độ, hủy giữa chừng,
 * và tiếp tục chạy phần còn lại (kết quả đã có không gửi lại).
 *
 * Mỗi mục là MỘT lần gọi ai.run — Main vẫn kiểm tra chính sách, đồng ý gửi đám mây, khóa API cho từng lần.
 */

/** Tối đa số mục trong một lượt (Main cũng chặn theo `batch.total`). */
export const AI_BATCH_MAX_ITEMS = 300;
/** Tối đa tổng ký tự gửi đi trong một lượt. */
export const AI_BATCH_MAX_CHARS = 300_000;
/** Tối đa ký tự mỗi mục (giống giới hạn một yêu cầu đơn). */
export const AI_BATCH_MAX_ITEM_CHARS = 20_000;

export interface AiBatchItem {
  /** Khóa ổn định do editor đặt (vị trí đoạn, địa chỉ ô…). */
  id: string;
  /** Nhãn hiển thị: "Đoạn 3", "Ô B5"… */
  label: string;
  /** Đúng nội dung sẽ gửi cho mục này. */
  text: string;
}

export type AiBatchState = "pending" | "running" | "done" | "error" | "canceled" | "skipped";

export interface AiBatchEntry {
  item: AiBatchItem;
  state: AiBatchState;
  result?: AiResult;
  error?: string;
  attempts: number;
}

export interface AiBatchPlan {
  items: AiBatchItem[];
  /** Mục bị bỏ vì rỗng hoặc quá dài — không gửi. */
  skipped: { item: AiBatchItem; reason: "empty" | "tooLong" }[];
  totalChars: number;
  /** Lý do không chạy được (vượt giới hạn) — null nếu chạy được. */
  blocked: null | "tooMany" | "tooLarge" | "empty";
}

/** Lập kế hoạch: lọc mục rỗng/quá dài, kiểm giới hạn số mục và tổng dung lượng TRƯỚC khi gửi bất cứ gì. */
export function planAiBatch(items: AiBatchItem[], opts: { maxItems?: number; maxChars?: number; maxItemChars?: number } = {}): AiBatchPlan {
  const maxItems = opts.maxItems ?? AI_BATCH_MAX_ITEMS;
  const maxChars = opts.maxChars ?? AI_BATCH_MAX_CHARS;
  const maxItem = opts.maxItemChars ?? AI_BATCH_MAX_ITEM_CHARS;
  const keep: AiBatchItem[] = [];
  const skipped: AiBatchPlan["skipped"] = [];
  let total = 0;
  for (const it of items) {
    if (!it.text.trim()) skipped.push({ item: it, reason: "empty" });
    else if (it.text.length > maxItem) skipped.push({ item: it, reason: "tooLong" });
    else {
      keep.push(it);
      total += it.text.length;
    }
  }
  const blocked = !keep.length ? "empty" : keep.length > maxItems ? "tooMany" : total > maxChars ? "tooLarge" : null;
  return { items: keep, skipped, totalChars: total, blocked };
}

/** Lỗi đáng thử lại: giới hạn tốc độ, hết giờ, mất kết nối, lỗi 5xx. */
export function isRetryableAiError(e: unknown): boolean {
  const x = e as { retryable?: boolean; detail?: string } | null;
  if (x && typeof x === "object" && typeof x.retryable === "boolean") return x.retryable;
  return /giới hạn số yêu cầu|Hết thời gian|Không kết nối/.test(String((e as Error)?.message ?? e));
}

export function isRateLimitError(e: unknown): boolean {
  const x = e as { detail?: string } | null;
  return (!!x && typeof x === "object" && (x.detail === "aiRateLimited" || x.detail === "aiLocalRateLimited")) || /giới hạn số yêu cầu/.test(String((e as Error)?.message ?? e));
}

/** Trần chờ theo Retry-After ở phía chạy hàng loạt (khớp trần của Main). */
export const AI_BATCH_RETRY_AFTER_CAP_MS = 120_000;
/** Thời gian máy chủ yêu cầu chờ (Retry-After) mang theo lỗi, đã chặn trần. */
export function retryAfterOf(e: unknown): number | undefined {
  const v = (e as { retryAfterMs?: unknown } | null)?.retryAfterMs;
  return typeof v === "number" && Number.isFinite(v) && v >= 0 ? Math.min(v, AI_BATCH_RETRY_AFTER_CAP_MS) : undefined;
}

export interface RunAiBatchOptions {
  ai: AiService;
  /** Lệnh dùng chung cho mọi mục (task, kind, instruction, context). */
  request: Omit<AiRequest, "content" | "scopeLabel" | "batch">;
  /** Mã lượt (Main đếm số mục/ký tự theo mã này). */
  batchId: string;
  /** Tổng số mục của lượt — Main từ chối vượt số này. */
  total: number;
  /** Mã lượt do Main cấp (beginBatch). */
  token?: string;
  signal?: AbortSignal;
  concurrency?: number;
  maxRetries?: number;
  /** Giãn cách cơ sở (ms) cho lần thử lại thứ nhất; nhân đôi mỗi lần, có nhiễu. */
  baseDelayMs?: number;
  onUpdate?: (entry: AiBatchEntry, index: number) => void;
  /** Cho test: thay setTimeout. */
  sleep?: (ms: number, signal?: AbortSignal) => Promise<void>;
  random?: () => number;
  now?: () => number;
}

const defaultSleep = (ms: number, signal?: AbortSignal) =>
  new Promise<void>((resolve) => {
    if (signal?.aborted) return resolve();
    const t = setTimeout(done, ms);
    function done() {
      clearTimeout(t);
      signal?.removeEventListener("abort", done);
      resolve();
    }
    signal?.addEventListener("abort", done, { once: true });
  });

/**
 * Chạy (hoặc chạy tiếp) các mục chưa xong. `entries` được cập nhật tại chỗ để gọi lại sau khi Dừng
 * chỉ gửi các mục pending/error/canceled — mục đã có kết quả không bao giờ gửi lại.
 */
export async function runAiBatch(entries: AiBatchEntry[], opts: RunAiBatchOptions): Promise<AiBatchEntry[]> {
  const concurrency = Math.max(1, Math.min(opts.concurrency ?? 2, 4));
  const maxRetries = opts.maxRetries ?? 3;
  const base = opts.baseDelayMs ?? 1000;
  const sleep = opts.sleep ?? defaultSleep;
  const rnd = opts.random ?? Math.random;
  const todo = entries.map((e, i) => ({ e, i })).filter(({ e }) => e.state === "pending" || e.state === "error" || e.state === "canceled");
  let next = 0;
  // Khi bị giới hạn tốc độ: mọi luồng cùng chờ (không dồn thêm yêu cầu).
  let pauseUntil = 0;
  const now = opts.now ?? (() => Date.now());

  const worker = async () => {
    while (!opts.signal?.aborted) {
      const job = todo[next++];
      if (!job) return;
      const { e, i } = job;
      e.state = "running";
      e.error = undefined;
      opts.onUpdate?.(e, i);
      for (let attempt = 0; ; attempt++) {
        const wait = pauseUntil - now();
        if (wait > 0) await sleep(wait, opts.signal);
        if (opts.signal?.aborted) {
          e.state = "canceled";
          break;
        }
        e.attempts++;
        try {
          e.result = await opts.ai.run(
            { ...opts.request, content: e.item.text, scopeLabel: e.item.label, batch: { id: opts.batchId, index: i, total: opts.total, ...(opts.token ? { token: opts.token } : {}) } },
            opts.signal,
          );
          e.state = "done";
          break;
        } catch (err) {
          if (opts.signal?.aborted) {
            e.state = "canceled";
            break;
          }
          if (attempt < maxRetries && isRetryableAiError(err)) {
            const ra = retryAfterOf(err);
            // Máy chủ nói rõ phải chờ bao lâu (Retry-After) → chờ ít nhất chừng đó.
            const delay = Math.max(Math.round(base * 2 ** attempt * (0.75 + rnd() * 0.5)), ra ?? 0);
            // Giới hạn tốc độ: mọi luồng cùng tạm dừng (chờ ở đầu vòng lặp); lỗi khác: chỉ mục này chờ.
            if (isRateLimitError(err) || ra !== undefined) pauseUntil = Math.max(pauseUntil, now() + delay);
            else await sleep(delay, opts.signal);
            continue;
          }
          e.state = "error";
          e.error = String((err as Error)?.message ?? err);
          break;
        }
      }
      opts.onUpdate?.(e, i);
    }
  };
  await Promise.all(Array.from({ length: Math.min(concurrency, todo.length) }, worker));
  // Dừng: các mục chưa tới lượt giữ nguyên pending (chạy tiếp được).
  for (const e of entries) if (e.state === "running") e.state = "canceled";
  return entries;
}

export function newBatchEntries(items: AiBatchItem[]): AiBatchEntry[] {
  return items.map((item) => ({ item, state: "pending", attempts: 0 }));
}

/** Mục có đề xuất khác nội dung gốc (mặc định được chọn để áp dụng). */
export function batchChanged(e: AiBatchEntry): boolean {
  return e.state === "done" && !!e.result && e.result.text.trim() !== e.item.text.trim();
}

let batchSeq = 0;
export function nextAiBatchId(): string {
  return `b${Date.now().toString(36)}${(++batchSeq).toString(36)}`;
}
