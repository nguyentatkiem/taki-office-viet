import { TakiError } from "@taki/core";
import type { AiProviderId } from "@taki/core";
import type { AiRequest, AiResult } from "../../ui/src/ai";
import { buildMessages, MAX_CONTENT_CHARS, parseOutput, type ChatMessage } from "./prompt";

export interface ProviderConfig {
  provider: AiProviderId;
  baseUrl?: string;
  model?: string;
  /** Khóa API (chỉ trong tiến trình Main; không bao giờ ghi log). */
  apiKey?: string;
  timeoutMs?: number;
}

export type FetchLike = (url: string, init: { method: string; headers: Record<string, string>; body?: string; signal?: AbortSignal }) => Promise<{
  ok: boolean;
  status: number;
  json(): Promise<unknown>;
  text(): Promise<string>;
}>;

export const DEFAULTS: Record<AiProviderId, { baseUrl: string; model: string }> = {
  ollama: { baseUrl: "http://127.0.0.1:11434", model: "" },
  "openai-compatible": { baseUrl: "http://127.0.0.1:1234/v1", model: "" },
  anthropic: { baseUrl: "https://api.anthropic.com", model: "claude-sonnet-5-5" },
};

export const PROVIDER_LABEL: Record<AiProviderId, string> = {
  ollama: "Ollama",
  "openai-compatible": "Tương thích OpenAI",
  anthropic: "Anthropic Claude",
};

function baseOf(cfg: ProviderConfig): string {
  return (cfg.baseUrl?.trim() || DEFAULTS[cfg.provider].baseUrl).replace(/\/+$/, "");
}

/** Nhà cung cấp chạy trên máy: Ollama, hoặc URL trỏ tới localhost/127.0.0.1/::1. */
export function isLocal(cfg: { provider: AiProviderId; baseUrl?: string }): boolean {
  let host = "";
  try {
    host = new URL(cfg.baseUrl?.trim() || DEFAULTS[cfg.provider].baseUrl).hostname;
  } catch {
    return false;
  }
  return host === "localhost" || host === "127.0.0.1" || host === "::1" || host === "[::1]";
}

export function hostOf(cfg: { provider: AiProviderId; baseUrl?: string }): string {
  try {
    return new URL(cfg.baseUrl?.trim() || DEFAULTS[cfg.provider].baseUrl).host;
  } catch {
    return "";
  }
}

/** Ánh xạ lỗi HTTP sang mã nghiệp vụ; chi tiết không chứa nội dung tài liệu hay khóa. */
export function mapHttpError(status: number): TakiError {
  if (status === 401 || status === 403) return new TakiError("PERMISSION_DENIED", "aiAuth");
  if (status === 404) return new TakiError("FEATURE_UNAVAILABLE", "aiModelNotFound");
  if (status === 413) return new TakiError("FEATURE_UNAVAILABLE", "aiTooLong");
  if (status === 429) return new TakiError("PROCESS_FAILED", "aiRateLimited", { retryable: true });
  return new TakiError("PROCESS_FAILED", `aiHttp${status}`, { retryable: status >= 500 });
}

function withTimeout(signal: AbortSignal | undefined, ms: number): { signal: AbortSignal; done: () => void; timedOut: () => boolean } {
  const ctl = new AbortController();
  let timed = false;
  const t = setTimeout(() => {
    timed = true;
    ctl.abort();
  }, ms);
  const onAbort = () => ctl.abort();
  if (signal) {
    if (signal.aborted) ctl.abort();
    else signal.addEventListener("abort", onAbort, { once: true });
  }
  return {
    signal: ctl.signal,
    done: () => {
      clearTimeout(t);
      signal?.removeEventListener("abort", onAbort);
    },
    timedOut: () => timed,
  };
}

async function call(fetchFn: FetchLike, url: string, init: { method: string; headers: Record<string, string>; body?: string }, cfg: ProviderConfig, signal?: AbortSignal): Promise<unknown> {
  const w = withTimeout(signal, cfg.timeoutMs ?? 60000);
  try {
    let res;
    try {
      res = await fetchFn(url, { ...init, signal: w.signal });
    } catch (e) {
      if (w.timedOut()) throw new TakiError("PROCESS_FAILED", "aiTimeout", { retryable: true });
      if (signal?.aborted) throw new TakiError("CANCELED");
      throw new TakiError("PROCESS_FAILED", "aiConnect", { retryable: true, cause: e });
    }
    if (!res.ok) throw mapHttpError(res.status);
    try {
      return await res.json();
    } catch (e) {
      if (signal?.aborted) throw new TakiError("CANCELED");
      throw new TakiError("PROCESS_FAILED", "aiBadResponse", { cause: e });
    }
  } finally {
    w.done();
  }
}

function needModel(cfg: ProviderConfig): string {
  const m = cfg.model?.trim() || DEFAULTS[cfg.provider].model;
  if (!m) throw new TakiError("FEATURE_UNAVAILABLE", "aiNoModel");
  return m;
}

async function chat(fetchFn: FetchLike, cfg: ProviderConfig, messages: ChatMessage[], signal?: AbortSignal): Promise<string> {
  const base = baseOf(cfg);
  const model = needModel(cfg);
  if (cfg.provider === "ollama") {
    const j = (await call(fetchFn, `${base}/api/chat`, { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({ model, messages, stream: false, options: { temperature: 0.3 } }) }, cfg, signal)) as { message?: { content?: string } };
    return j.message?.content ?? "";
  }
  if (cfg.provider === "openai-compatible") {
    const headers: Record<string, string> = { "content-type": "application/json" };
    if (cfg.apiKey) headers.authorization = `Bearer ${cfg.apiKey}`;
    const j = (await call(fetchFn, `${base}/chat/completions`, { method: "POST", headers, body: JSON.stringify({ model, messages, temperature: 0.3 }) }, cfg, signal)) as { choices?: { message?: { content?: string } }[] };
    return j.choices?.[0]?.message?.content ?? "";
  }
  // anthropic
  if (!cfg.apiKey) throw new TakiError("PERMISSION_DENIED", "aiNoKey");
  const system = messages.filter((m) => m.role === "system").map((m) => m.content).join("\n\n");
  const rest = messages.filter((m) => m.role !== "system").map((m) => ({ role: m.role, content: m.content }));
  const j = (await call(
    fetchFn,
    `${base}/v1/messages`,
    { method: "POST", headers: { "content-type": "application/json", "x-api-key": cfg.apiKey, "anthropic-version": "2023-06-01" }, body: JSON.stringify({ model, max_tokens: 4096, system, messages: rest }) },
    cfg,
    signal,
  )) as { content?: { type: string; text?: string }[] };
  return (j.content ?? []).filter((c) => c.type === "text").map((c) => c.text ?? "").join("");
}

/** Chạy một yêu cầu AI. Nội dung > MAX_CONTENT_CHARS bị từ chối trước khi gửi. */
export async function runAi(fetchFn: FetchLike, cfg: ProviderConfig, req: AiRequest, signal?: AbortSignal): Promise<AiResult> {
  if (req.content.length > MAX_CONTENT_CHARS) throw new TakiError("FEATURE_UNAVAILABLE", "aiTooLong");
  if (!req.content.trim() && req.task !== "custom") throw new TakiError("FEATURE_UNAVAILABLE", "aiEmpty");
  const raw = await chat(fetchFn, cfg, buildMessages(req), signal);
  if (signal?.aborted) throw new TakiError("CANCELED");
  const { text, rationale } = parseOutput(raw, req.task);
  if (!text) throw new TakiError("PROCESS_FAILED", "aiEmptyResponse", { retryable: true });
  return { text, rationale, provider: PROVIDER_LABEL[cfg.provider], model: needModel(cfg) };
}

/** Danh sách mô hình (Ollama: /api/tags; tương thích OpenAI: /models). Anthropic trả về mô hình mặc định. */
export async function listModels(fetchFn: FetchLike, cfg: ProviderConfig, signal?: AbortSignal): Promise<string[]> {
  const base = baseOf(cfg);
  if (cfg.provider === "ollama") {
    const j = (await call(fetchFn, `${base}/api/tags`, { method: "GET", headers: {} }, cfg, signal)) as { models?: { name?: string }[] };
    return (j.models ?? []).map((m) => m.name ?? "").filter(Boolean);
  }
  if (cfg.provider === "openai-compatible") {
    const headers: Record<string, string> = {};
    if (cfg.apiKey) headers.authorization = `Bearer ${cfg.apiKey}`;
    const j = (await call(fetchFn, `${base}/models`, { method: "GET", headers }, cfg, signal)) as { data?: { id?: string }[] };
    return (j.data ?? []).map((m) => m.id ?? "").filter(Boolean);
  }
  return [DEFAULTS.anthropic.model];
}

/** Kiểm tra kết nối bằng một yêu cầu rất ngắn (không gửi nội dung tài liệu). */
export async function testConnection(fetchFn: FetchLike, cfg: ProviderConfig, signal?: AbortSignal): Promise<{ ok: true; model: string }> {
  if (cfg.provider !== "anthropic") {
    const models = await listModels(fetchFn, cfg, signal);
    const m = cfg.model?.trim();
    if (m && models.length && !models.includes(m)) throw new TakiError("FEATURE_UNAVAILABLE", "aiModelNotFound");
    return { ok: true, model: m || models[0] || "" };
  }
  const r = await chat(fetchFn, { ...cfg, timeoutMs: cfg.timeoutMs ?? 20000 }, [{ role: "user", content: "Trả lời đúng một chữ: OK" }], signal);
  void r;
  return { ok: true, model: needModel(cfg) };
}
