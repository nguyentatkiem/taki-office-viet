import { describe, expect, it } from "vitest";
import { buildMessages, isLocal, listModels, mapHttpError, parseOutput, runAi, RATIONALE_SEPARATOR, type FetchLike } from "../src/index";
import type { AiRequest } from "../../ui/src/ai";

const req: AiRequest = { task: "rewrite", scopeLabel: "Đoạn 1", content: "hiệu quả, ổn định và dễ sử dụng", kind: "prose" };

function fakeFetch(handler: (url: string, init: { headers: Record<string, string>; body?: string; signal?: AbortSignal }) => { status?: number; json?: unknown } | Promise<{ status?: number; json?: unknown }>) {
  const calls: { url: string; headers: Record<string, string>; body?: string }[] = [];
  const f: FetchLike = async (url, init) => {
    calls.push({ url, headers: init.headers, body: init.body });
    const r = await handler(url, init);
    return { ok: (r.status ?? 200) < 400, status: r.status ?? 200, json: async () => r.json, text: async () => JSON.stringify(r.json) };
  };
  return { f, calls };
}

describe("prompt", () => {
  it("dựng prompt tiếng Việt, chỉ chứa phạm vi được chọn", () => {
    const m = buildMessages({ ...req, context: "1. Mục tiêu", instruction: "giữ giọng văn" });
    expect(m[0].content).toContain("Chỉ trả về nội dung kết quả");
    expect(m[0].content).toContain(RATIONALE_SEPARATOR);
    expect(m[1].content).toContain("Nội dung (Đoạn 1):\nhiệu quả");
    expect(m[1].content).toContain("Ngữ cảnh");
  });
  it("tách lý do và bỏ khối ```", () => {
    expect(parseOutput("```\nhiện đại\n```\n---LÝ DO---\nRõ hơn.", "rewrite")).toEqual({ text: "hiện đại", rationale: "Rõ hơn." });
    expect(parseOutput("Công thức:\n=SUM(A1:A3)\n", "formula").text).toBe("=SUM(A1:A3)");
  });
});

describe("providers", () => {
  it("ollama: gọi /api/chat, trả kết quả và lý do", async () => {
    const { f, calls } = fakeFetch(() => ({ json: { message: { content: "hiện đại, ổn định\n---LÝ DO---\nDiễn đạt rõ hơn" } } }));
    const r = await runAi(f, { provider: "ollama", model: "qwen2.5" }, req);
    expect(calls[0].url).toBe("http://127.0.0.1:11434/api/chat");
    expect(r).toMatchObject({ text: "hiện đại, ổn định", rationale: "Diễn đạt rõ hơn", provider: "Ollama", model: "qwen2.5" });
  });
  it("anthropic: header x-api-key và anthropic-version, system tách riêng", async () => {
    const { f, calls } = fakeFetch(() => ({ json: { content: [{ type: "text", text: "Kết quả" }] } }));
    const r = await runAi(f, { provider: "anthropic", apiKey: "sk-test" }, req);
    expect(calls[0].url).toBe("https://api.anthropic.com/v1/messages");
    expect(calls[0].headers["x-api-key"]).toBe("sk-test");
    expect(calls[0].headers["anthropic-version"]).toBe("2023-06-01");
    const body = JSON.parse(calls[0].body!);
    expect(body.model).toBe("claude-sonnet-5-5");
    expect(typeof body.system).toBe("string");
    expect(body.messages.every((m: { role: string }) => m.role !== "system")).toBe(true);
    expect(r.text).toBe("Kết quả");
  });
  it("anthropic không có khóa → PERMISSION_DENIED, không gọi mạng", async () => {
    const { f, calls } = fakeFetch(() => ({ json: {} }));
    await expect(runAi(f, { provider: "anthropic" }, req)).rejects.toMatchObject({ code: "PERMISSION_DENIED" });
    expect(calls).toHaveLength(0);
  });
  it("openai-compatible: Bearer và /chat/completions", async () => {
    const { f, calls } = fakeFetch(() => ({ json: { choices: [{ message: { content: "OK" } }] } }));
    await runAi(f, { provider: "openai-compatible", baseUrl: "http://localhost:1234/v1/", model: "m", apiKey: "k" }, req);
    expect(calls[0].url).toBe("http://localhost:1234/v1/chat/completions");
    expect(calls[0].headers.authorization).toBe("Bearer k");
  });
  it("ánh xạ lỗi HTTP", async () => {
    expect(mapHttpError(401).code).toBe("PERMISSION_DENIED");
    expect(mapHttpError(404).code).toBe("FEATURE_UNAVAILABLE");
    expect(mapHttpError(500)).toMatchObject({ code: "PROCESS_FAILED", retryable: true });
    const { f } = fakeFetch(() => ({ status: 401, json: {} }));
    await expect(runAi(f, { provider: "ollama", model: "m" }, req)).rejects.toMatchObject({ code: "PERMISSION_DENIED" });
  });
  it("nội dung quá dài bị từ chối trước khi gửi", async () => {
    const { f, calls } = fakeFetch(() => ({ json: {} }));
    await expect(runAi(f, { provider: "ollama", model: "m" }, { ...req, content: "a".repeat(20001) })).rejects.toMatchObject({ code: "FEATURE_UNAVAILABLE", detail: "aiTooLong" });
    expect(calls).toHaveLength(0);
  });
  it("thiếu mô hình → FEATURE_UNAVAILABLE", async () => {
    const { f } = fakeFetch(() => ({ json: {} }));
    await expect(runAi(f, { provider: "ollama" }, req)).rejects.toMatchObject({ detail: "aiNoModel" });
  });
  it("hủy bằng AbortSignal → CANCELED", async () => {
    const ctl = new AbortController();
    const f: FetchLike = (_url, init) =>
      new Promise((_res, rej) => {
        init.signal?.addEventListener("abort", () => rej(new Error("aborted")));
      });
    const p = runAi(f, { provider: "ollama", model: "m" }, req, ctl.signal);
    ctl.abort();
    await expect(p).rejects.toMatchObject({ code: "CANCELED" });
  });
  it("hết thời gian → PROCESS_FAILED aiTimeout", async () => {
    const f: FetchLike = (_u, init) => new Promise((_r, rej) => init.signal?.addEventListener("abort", () => rej(new Error("x"))));
    await expect(runAi(f, { provider: "ollama", model: "m", timeoutMs: 20 }, req)).rejects.toMatchObject({ detail: "aiTimeout" });
  });
  it("danh sách mô hình và nhận diện local", async () => {
    const { f } = fakeFetch(() => ({ json: { models: [{ name: "qwen2.5:7b" }, { name: "llama3.1" }] } }));
    expect(await listModels(f, { provider: "ollama" })).toEqual(["qwen2.5:7b", "llama3.1"]);
    expect(isLocal({ provider: "ollama" })).toBe(true);
    expect(isLocal({ provider: "openai-compatible", baseUrl: "http://127.0.0.1:1234/v1" })).toBe(true);
    expect(isLocal({ provider: "anthropic" })).toBe(false);
    expect(isLocal({ provider: "openai-compatible", baseUrl: "https://api.example.com/v1" })).toBe(false);
  });
});
