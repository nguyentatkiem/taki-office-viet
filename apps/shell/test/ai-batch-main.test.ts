import { mkdtempSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { describe, expect, it } from "vitest";
import { NO_POLICY, parsePolicy, type AiConfig, type PolicyState } from "@taki/core";
import { mapHttpError, parseRetryAfter, RETRY_AFTER_CAP_MS, runAi, type FetchLike } from "@taki/ai-provider";
import {
  AI_RATE_MAX_REQUESTS,
  AI_UNMARKED_MAX_WHEN_BATCH_OFF,
  AiManager,
  AiRateLimiter,
  BATCH_ATTEMPT_CHAR_BUDGET,
  BATCH_MAX_ATTEMPTS,
  BATCH_MAX_CHARS,
  BATCH_MAX_ITEMS,
  BatchLedgerBook,
  type SecretBox,
} from "../src/main/ai";

const box: SecretBox = { isEncryptionAvailable: () => true, encryptString: (s) => Buffer.from(s), decryptString: (b) => b.toString() };
const HOST = "127.0.0.1:11434";

function mk(policy: PolicyState = NO_POLICY, conf: Partial<AiConfig> = {}, now?: () => number) {
  const dir = mkdtempSync(path.join(os.tmpdir(), "aib-"));
  const calls: string[] = [];
  const fetchFn: FetchLike = async (url, init) => {
    calls.push(String(init.body ?? url));
    return { ok: true, status: 200, json: async () => ({ message: { content: "đã sửa" } }), text: async () => "" };
  };
  let cfg: AiConfig = { enabled: true, provider: "ollama", baseUrl: "http://127.0.0.1:11434", model: "qwen2.5", cloudConsent: false, ...conf };
  const m = new AiManager(path.join(dir, "k.bin"), box, async () => cfg, fetchFn, () => policy, now);
  return { m, calls, setCfg: (c: Partial<AiConfig>) => (cfg = { ...cfg, ...c }) };
}
const req = (i: number, total: number, token: string | undefined, content = "xin chao", id = "b1") => ({
  task: "fix" as const,
  scopeLabel: `Đoạn ${i + 1}`,
  content,
  kind: "prose" as const,
  batch: { id, index: i, total, ...(token ? { token } : {}) },
});

describe("AI hàng loạt trong Main (AG-07)", () => {
  it("lượt phải được mở (mã lượt) — mỗi mục là một lần gọi bình thường", async () => {
    const { m, calls } = mk();
    const { token } = await m.beginBatch({ id: "b1", total: 3, chars: 24, host: HOST });
    for (let i = 0; i < 3; i++) await m.run(`r${i}`, req(i, 3, token));
    expect(calls.length).toBe(3);
  });

  it("thiếu/sai mã lượt → từ chối, không gửi gì", async () => {
    const { m, calls } = mk();
    await expect(m.run("r0", req(0, 1, undefined))).rejects.toMatchObject({ detail: "aiBatchNoToken" });
    await m.beginBatch({ id: "b1", total: 1, chars: 8, host: HOST });
    await expect(m.run("r1", req(0, 1, "0".repeat(32)))).rejects.toMatchObject({ detail: "aiBatchNoToken" });
    expect(calls.length).toBe(0);
  });

  it("máy chủ người dùng đã đồng ý khác máy chủ hiện tại (đổi cấu hình giữa chừng) → từ chối", async () => {
    const { m, calls, setCfg } = mk();
    await expect(m.beginBatch({ id: "b0", total: 1, chars: 8, host: "khac.vidu.example" })).rejects.toMatchObject({ detail: "aiBatchHostChanged" });
    const { token } = await m.beginBatch({ id: "b1", total: 2, chars: 16, host: HOST });
    await m.run("r0", req(0, 2, token));
    setCfg({ baseUrl: "http://localhost:11500" });
    await expect(m.run("r1", req(1, 2, token))).rejects.toMatchObject({ detail: "aiBatchHostChanged" });
    expect(calls.length).toBe(1);
  });

  it("tổ chức tắt AG-07 → Main từ chối mở lượt và mọi yêu cầu hàng loạt; yêu cầu đơn vẫn chạy", async () => {
    const { m, calls } = mk(parsePolicy(JSON.stringify({ features: { disabled: ["AG-07"] } })));
    await expect(m.beginBatch({ id: "b1", total: 2, chars: 16, host: HOST })).rejects.toMatchObject({ detail: "aiBatchOrgDisabled" });
    await expect(m.run("r1", req(0, 2, "a".repeat(32)))).rejects.toMatchObject({ detail: "aiBatchOrgDisabled" });
    expect(calls.length).toBe(0);
    const { batch: _b, ...single } = req(0, 1, undefined);
    await m.run("r2", single);
    expect(calls.length).toBe(1);
    expect((await m.status()).batchDisabled).toBeTruthy();
  });

  it("AG-07 tắt: yêu cầu KHÔNG gắn nhãn nhưng dồn dập như chạy hàng loạt cũng bị chặn ở Main", async () => {
    const { m, calls } = mk(parsePolicy(JSON.stringify({ features: { disabled: ["AG-07"] } })));
    const { batch: _b, ...single } = req(0, 1, undefined);
    for (let i = 0; i < AI_UNMARKED_MAX_WHEN_BATCH_OFF; i++) await m.run(`s${i}`, single);
    await expect(m.run("over", single)).rejects.toMatchObject({ detail: "aiBatchOrgDisabled" });
    expect(calls.length).toBe(AI_UNMARKED_MAX_WHEN_BATCH_OFF);
  });

  it("không vượt số mục khai báo, không đổi `total` giữa chừng, không vượt giới hạn cứng", () => {
    const book = new BatchLedgerBook();
    const t = book.begin({ id: "x", total: 2, chars: 20, host: HOST });
    book.admit({ id: "x", index: 0, total: 2, token: t }, 10, HOST);
    book.admit({ id: "x", index: 1, total: 2, token: t }, 10, HOST);
    expect(() => book.admit({ id: "x", index: 2, total: 2, token: t }, 10, HOST)).toThrow();
    expect(() => book.admit({ id: "x", index: 1, total: 5, token: t }, 10, HOST)).toThrow();
    expect(() => book.begin({ id: "y", total: BATCH_MAX_ITEMS + 1, chars: 1, host: HOST })).toThrow();
    expect(() => book.begin({ id: "y", total: 1, chars: BATCH_MAX_CHARS + 1, host: HOST })).toThrow();
    expect(() => book.begin({ id: "x", total: 2, chars: 20, host: HOST })).toThrow(); // mã lượt dùng một lần
  });

  it("hồi quy: gửi lại cùng chỉ số với nội dung khác/lớn hơn KHÔNG còn miễn phí — mỗi lần gửi đều được tính", () => {
    const book = new BatchLedgerBook();
    const t = book.begin({ id: "x", total: 1, chars: 1, host: HOST });
    book.admit({ id: "x", index: 0, total: 1, token: t }, 1, HOST);
    let admitted = 1;
    for (let i = 0; i < 50; i++) {
      try {
        book.admit({ id: "x", index: 0, total: 1, token: t }, 200_000, HOST);
        admitted += 200_000;
      } catch {
        /* bị chặn */
      }
    }
    expect(admitted).toBeLessThanOrEqual(BATCH_ATTEMPT_CHAR_BUDGET);
    // Nội dung lần gửi đầu không vượt số ký tự đã xem trước và đồng ý.
    const t2 = book.begin({ id: "z", total: 2, chars: 10, host: HOST });
    expect(() => book.admit({ id: "z", index: 0, total: 2, token: t2 }, 11, HOST)).toThrow();
    // Số lần thử mỗi mục có trần.
    const t3 = book.begin({ id: "w", total: 1, chars: 5, host: HOST });
    for (let i = 0; i < BATCH_MAX_ATTEMPTS; i++) book.admit({ id: "w", index: 0, total: 1, token: t3 }, 5, HOST);
    expect(() => book.admit({ id: "w", index: 0, total: 1, token: t3 }, 5, HOST)).toThrow();
  });

  it("lượt cũ hết hạn sau 1 giờ (sổ không phình)", () => {
    let t = 0;
    const book = new BatchLedgerBook(() => t);
    const tok = book.begin({ id: "old", total: 1, chars: 1, host: HOST });
    t = 2 * 3600_000;
    expect(() => book.admit({ id: "old", index: 0, total: 1, token: tok }, 1, HOST)).toThrow(/aiBatchNoToken/);
    book.begin({ id: "old", total: 3, chars: 3, host: HOST }); // đã bị xóa → mở lại được
  });

  it("giới hạn tốc độ của Main áp cho mọi yêu cầu (kể cả không nhãn), có Retry-After", () => {
    let t = 0;
    const rl = new AiRateLimiter(() => t);
    for (let i = 0; i < AI_RATE_MAX_REQUESTS; i++) rl.take(10, false, false);
    let err: { detail?: string; retryAfterMs?: number; retryable?: boolean } | undefined;
    try {
      rl.take(10, false, false);
    } catch (e) {
      err = e as typeof err;
    }
    expect(err).toMatchObject({ detail: "aiLocalRateLimited", retryable: true });
    expect(err!.retryAfterMs).toBeGreaterThan(0);
    t = 61_000;
    rl.take(10, false, false); // cửa sổ trượt đã qua
    expect(() => rl.take(1_000_000, false, false)).toThrow(); // trần ký tự/phút
  });
});

describe("Retry-After (429/503)", () => {
  it("đọc giây hoặc ngày HTTP, chặn trần, mang qua lỗi", () => {
    expect(parseRetryAfter("7")).toBe(7000);
    expect(parseRetryAfter("99999")).toBe(RETRY_AFTER_CAP_MS);
    expect(parseRetryAfter(new Date(10_000 + 5000).toUTCString(), 10_000)).toBe(5000);
    expect(parseRetryAfter("rác")).toBeUndefined();
    expect(mapHttpError(429, 3000).toPayload()).toMatchObject({ detail: "aiRateLimited", retryable: true, retryAfterMs: 3000 });
    expect(mapHttpError(429).toPayload()).not.toHaveProperty("retryAfterMs");
  });

  it("nhà cung cấp trả 429 + Retry-After → TakiError có retryAfterMs", async () => {
    const f: FetchLike = async () => ({ ok: false, status: 429, headers: new Headers({ "retry-after": "4" }), json: async () => ({}), text: async () => "" });
    await expect(runAi(f, { provider: "ollama", baseUrl: "http://127.0.0.1:11434", model: "m" }, { task: "fix", scopeLabel: "x", content: "a", kind: "prose" })).rejects.toMatchObject({
      detail: "aiRateLimited",
      retryAfterMs: 4000,
    });
  });

  it("phản hồi khai Content-Length quá lớn → từ chối, không đọc", async () => {
    let read = false;
    const f: FetchLike = async () => ({
      ok: true,
      status: 200,
      headers: new Headers({ "content-length": String(50 * 1024 * 1024) }),
      json: async () => ((read = true), {}),
      text: async () => "",
    });
    await expect(runAi(f, { provider: "ollama", baseUrl: "http://127.0.0.1:11434", model: "m" }, { task: "fix", scopeLabel: "x", content: "a", kind: "prose" })).rejects.toMatchObject({ detail: "aiBadResponse" });
    expect(read).toBe(false);
  });
});
