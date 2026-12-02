import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { describe, expect, it } from "vitest";
import type { AiConfig } from "@taki/core";
import type { FetchLike } from "@taki/ai-provider";
import { AiManager, applyAiConfigPatch, normalizeKeyFile, type SecretBox } from "../src/main/ai";
import { migrateAi } from "../src/main/stores";

const box = (available = true): SecretBox => ({
  isEncryptionAvailable: () => available,
  encryptString: (s) => Buffer.from(Buffer.from(s).toString("base64").split("").reverse().join("")),
  decryptString: (b) => Buffer.from(b.toString().split("").reverse().join(""), "base64").toString(),
});
const req = { task: "rewrite" as const, scopeLabel: "Đoạn 1", content: "xin chào", kind: "prose" as const };

function setup(cfg: Partial<AiConfig>, available = true) {
  const dir = mkdtempSync(path.join(os.tmpdir(), "ai-"));
  const calls: string[] = [];
  const fetchFn: FetchLike = async (url) => {
    calls.push(url);
    return { ok: true, status: 200, json: async () => ({ content: [{ type: "text", text: "chào bạn" }], message: { content: "chào bạn" } }), text: async () => "" };
  };
  const conf: AiConfig = { enabled: true, provider: "anthropic", model: "claude-sonnet-5-5", cloudConsent: false, ...cfg };
  return { m: new AiManager(path.join(dir, "ai-keys.bin"), box(available), async () => conf, fetchFn), calls, dir, conf };
}

describe("AiManager", () => {
  it("đám mây chưa đồng ý → từ chối trong Main, không gửi gì", async () => {
    const { m, calls } = setup({});
    await m.setKey("anthropic", "sk-ant-test-123");
    const st = await m.status();
    expect(st).toMatchObject({ enabled: false, local: false, needsConsent: true, hasKey: true, host: "api.anthropic.com" });
    await expect(m.run("r1", req)).rejects.toMatchObject({ code: "PERMISSION_DENIED" });
    expect(calls).toHaveLength(0);
  });
  it("đã đồng ý + có khóa → chạy được", async () => {
    const { m, calls } = setup({ cloudConsent: true, consentOrigin: "https://api.anthropic.com" });
    await m.setKey("anthropic", "sk-ant-test-123");
    expect((await m.status()).enabled).toBe(true);
    expect((await m.run("r2", req)).text).toBe("chào bạn");
    expect(calls).toEqual(["https://api.anthropic.com/v1/messages"]);
  });
  it("khóa lưu dạng mã hóa, không có trong status", async () => {
    const { m, dir } = setup({ cloudConsent: true });
    await m.setKey("anthropic", "sk-ant-secret-xyz");
    expect(readFileSync(path.join(dir, "ai-keys.bin"), "utf8")).not.toContain("sk-ant-secret-xyz");
    expect(JSON.stringify(await m.status())).not.toContain("sk-ant-secret-xyz");
    await m.setKey("anthropic", null);
    expect(await m.hasKey("anthropic")).toBe(false);
  });
  it("không có kho bảo mật → từ chối lưu khóa", async () => {
    const { m } = setup({}, false);
    await expect(m.setKey("anthropic", "sk-ant-test-123")).rejects.toMatchObject({ code: "PERMISSION_DENIED", detail: "aiNoSecureStore" });
  });
  it("Ollama trên máy: không cần đồng ý; tắt thì không chạy", async () => {
    const { m } = setup({ provider: "ollama", model: "qwen2.5", baseUrl: "http://127.0.0.1:11434" });
    expect(await m.status()).toMatchObject({ enabled: true, local: true });
    const off = setup({ provider: "ollama", model: "qwen2.5", enabled: false });
    await expect(off.m.run("r3", req)).rejects.toBeTruthy();
    expect(off.calls).toHaveLength(0);
  });
  it("Ollama ở máy khác trong mạng LAN được coi là đám mây (cần đồng ý)", async () => {
    const { m } = setup({ provider: "ollama", model: "q", baseUrl: "http://192.168.1.20:11434" });
    expect(await m.status()).toMatchObject({ enabled: false, local: false, needsConsent: true });
  });
});

describe("AiManager mã lỗi", () => {
  it("AI tắt → FEATURE_UNAVAILABLE", async () => {
    const { m } = setup({ provider: "ollama", model: "q", enabled: false });
    await expect(m.run("x", req)).rejects.toMatchObject({ code: "FEATURE_UNAVAILABLE" });
  });
});

const ANT = "https://api.anthropic.com";
type Sent = { url: string; headers: Record<string, string> };
/** Máy chủ giả: ghi lại URL + header của mọi yêu cầu (để chứng minh khóa không rời origin đã lưu). */
function setupX(cfg: Partial<AiConfig>) {
  const dir = mkdtempSync(path.join(os.tmpdir(), "ai-"));
  const sent: Sent[] = [];
  const fetchFn: FetchLike = async (url, init) => {
    sent.push({ url, headers: { ...init.headers } });
    return { ok: true, status: 200, json: async () => ({ content: [{ type: "text", text: "ok" }], data: [{ id: "m1" }], models: [{ name: "m1" }], message: { content: "ok" }, choices: [{ message: { content: "ok" } }] }), text: async () => "" };
  };
  const conf: AiConfig = { enabled: true, provider: "anthropic", model: "claude-sonnet-5-5", cloudConsent: true, consentOrigin: ANT, ...cfg };
  const m = new AiManager(path.join(dir, "ai-keys.bin"), box(), async () => conf, fetchFn);
  return { m, sent, conf, dir };
}
const leaked = (sent: Sent[], secret: string) => sent.filter((s) => JSON.stringify(s.headers).includes(secret));

describe("Khóa API gắn với origin (chống rò khóa)", () => {
  const SECRET = "sk-ant-SECRET-0001";
  it("test/listModels tới origin khác: không gửi kèm khóa", async () => {
    const { m, sent } = setupX({});
    await m.setKey("anthropic", SECRET); // gắn với https://api.anthropic.com
    // Renderer bị chiếm quyền thử gửi khóa sang máy chủ lạ.
    await m.test({ provider: "anthropic", baseUrl: "https://evil.example", model: "x" }).catch(() => undefined);
    await m.listModels({ provider: "anthropic", baseUrl: "https://evil.example" }).catch(() => undefined);
    await m.test({ provider: "anthropic", baseUrl: "https://api.anthropic.com.evil.example" }).catch(() => undefined);
    await m.test({ provider: "anthropic", baseUrl: "https://api.anthropic.com:8443" }).catch(() => undefined);
    expect(leaked(sent, SECRET)).toEqual([]);
    expect(sent.every((s) => !s.url.startsWith(ANT + "/"))).toBe(true);
  });
  it("đổi nhà cung cấp (openai-compatible) với baseUrl lạ: không gửi khóa của nhà cung cấp khác", async () => {
    const { m, sent } = setupX({});
    await m.setKey("anthropic", SECRET);
    await m.setKey("openai-compatible", "sk-oai-SECRET-2", "https://llm.example.com/v1");
    await m.listModels({ provider: "openai-compatible", baseUrl: "https://evil.example/v1" }).catch(() => undefined);
    await m.test({ provider: "openai-compatible", baseUrl: "https://evil.example/v1", model: "m1" }).catch(() => undefined);
    expect(sent.map((s) => s.url)).toEqual(["https://evil.example/v1/models", "https://evil.example/v1/models"]);
    expect(leaked(sent, SECRET)).toEqual([]);
    expect(leaked(sent, "sk-oai-SECRET-2")).toEqual([]);
    sent.length = 0;
    await m.listModels({ provider: "openai-compatible", baseUrl: "https://llm.example.com/v1/" });
    expect(sent[0].headers.authorization).toBe("Bearer sk-oai-SECRET-2");
  });
  it("run với cấu hình trỏ tới origin khác: không gửi khóa (và bị chặn vì thiếu khóa/đồng ý)", async () => {
    const { m, sent, conf } = setupX({});
    await m.setKey("anthropic", SECRET);
    conf.baseUrl = "https://evil.example";
    conf.consentOrigin = "https://evil.example";
    await expect(m.run("r", req)).rejects.toMatchObject({ code: "PERMISSION_DENIED" });
    expect(sent).toEqual([]);
    conf.baseUrl = undefined;
    conf.consentOrigin = ANT;
    expect((await m.run("r2", req)).text).toBe("ok");
    expect(sent).toHaveLength(1);
    expect(sent[0].url).toBe(ANT + "/v1/messages");
    expect(sent[0].headers["x-api-key"]).toBe(SECRET);
  });
  it("http tới máy không phải loopback bị từ chối; các mẹo giả loopback không qua được", async () => {
    const { m, sent } = setupX({});
    await m.setKey("openai-compatible", "sk-oai-SECRET-3", "https://llm.example.com/v1");
    for (const baseUrl of ["http://evil.example/v1", "http://127.0.0.1.evil.com/v1", "http://localhost@evil.com/v1", "http://[::ffff:127.0.0.1]:1234/v1", "http://user:pw@127.0.0.1:1234/v1", "ftp://127.0.0.1/v1", "http://192.168.1.20:1234/v1"]) {
      await expect(m.listModels({ provider: "openai-compatible", baseUrl })).rejects.toMatchObject({ code: expect.stringMatching(/PERMISSION_DENIED|FEATURE_UNAVAILABLE/) });
    }
    expect(sent).toEqual([]);
    await expect(m.setKey("openai-compatible", "sk-oai-SECRET-4", "http://evil.example/v1")).rejects.toMatchObject({ detail: "aiInsecureHttp" });
    // Loopback thật vẫn dùng http được.
    await m.listModels({ provider: "openai-compatible", baseUrl: "http://127.0.0.5:1234/v1" });
    await m.listModels({ provider: "ollama", baseUrl: "http://[::1]:11434" });
    await m.listModels({ provider: "ollama", baseUrl: "http://localhost:11434" });
    expect(sent).toHaveLength(3);
  });
  it("status: http tới LAN → không bật, lý do yêu cầu https", async () => {
    const { m } = setupX({ provider: "ollama", model: "q", baseUrl: "http://192.168.1.20:11434", cloudConsent: true, consentOrigin: "http://192.168.1.20:11434" });
    expect(await m.status()).toMatchObject({ enabled: false, local: false });
    expect((await m.status()).reason).toMatch(/https/);
  });
  it("tệp khóa v1 → gắn với origin mặc định của nhà cung cấp", async () => {
    expect(normalizeKeyFile({ anthropic: "sk-1", "openai-compatible": "sk-2" })).toEqual({
      anthropic: { origin: ANT, key: "sk-1" },
      "openai-compatible": { origin: "http://127.0.0.1:1234", key: "sk-2" },
    });
    expect(normalizeKeyFile({ v: 2, keys: { anthropic: { key: "sk" } } })).toEqual({});
    const { m, dir, sent } = setupX({});
    writeFileSync(path.join(dir, "ai-keys.bin"), box().encryptString(JSON.stringify({ anthropic: "sk-legacy-1" })));
    expect(await m.hasKey("anthropic")).toBe(true);
    await m.test({ provider: "anthropic", baseUrl: "https://evil.example" }).catch(() => undefined);
    expect(leaked(sent, "sk-legacy-1")).toEqual([]);
  });
});

describe("Đồng ý gửi đám mây gắn với origin (Main)", () => {
  const base: AiConfig = { enabled: true, provider: "anthropic", model: "m", cloudConsent: false };
  it("bật đồng ý → Main gắn origin; renderer không tự đặt consentOrigin", () => {
    const a = applyAiConfigPatch(base, { ...base, cloudConsent: true, consentOrigin: "https://evil.example" });
    expect(a).toMatchObject({ cloudConsent: true, consentOrigin: ANT });
  });
  it("đổi máy chủ hoặc nhà cung cấp khi đang đồng ý → hủy đồng ý", () => {
    const on = applyAiConfigPatch(base, { ...base, cloudConsent: true });
    const moved = applyAiConfigPatch(on, { ...on, baseUrl: "https://evil.example" });
    expect(moved.cloudConsent).toBe(false);
    expect(moved.consentOrigin).toBeUndefined();
    const prov = applyAiConfigPatch(on, { ...on, provider: "openai-compatible", baseUrl: "https://api.anthropic.com" });
    expect(prov.cloudConsent).toBe(false);
    // Đổi thứ khác (mô hình) giữ đồng ý.
    expect(applyAiConfigPatch(on, { ...on, model: "m2" })).toMatchObject({ cloudConsent: true, consentOrigin: ANT });
    // Chỉ thêm dấu / cuối: cùng origin.
    expect(applyAiConfigPatch(on, { ...on, baseUrl: "https://api.anthropic.com/" }).cloudConsent).toBe(true);
  });
  it("status: đồng ý cho origin cũ không có hiệu lực với origin mới", async () => {
    const { m } = setupX({ baseUrl: "https://other.example", consentOrigin: ANT });
    await m.setKey("anthropic", "sk-abc-12345");
    expect(await m.status()).toMatchObject({ enabled: false, needsConsent: true });
  });
  it("migrateAi: đồng ý cũ gắn với máy chủ lúc đó; timeoutSec kẹp 30–600", () => {
    expect(migrateAi({ enabled: true, provider: "anthropic", cloudConsent: true })).toMatchObject({ consentOrigin: ANT });
    expect(migrateAi({ provider: "ollama", cloudConsent: false }).consentOrigin).toBeUndefined();
    expect(migrateAi({ provider: "ollama", timeoutSec: 5 }).timeoutSec).toBe(30);
    expect(migrateAi({ provider: "ollama", timeoutSec: 9999 }).timeoutSec).toBe(600);
  });
});

describe("Hủy và trùng id (run)", () => {
  it("Dừng ngay sau khi gọi (trước mọi await) → không gửi yêu cầu nào", async () => {
    const { m, sent } = setupX({});
    await m.setKey("anthropic", "sk-abc-12345");
    const p = m.run("c1", req);
    m.cancel("c1");
    await expect(p).rejects.toMatchObject({ code: "CANCELED" });
    expect(sent).toEqual([]);
  });
  it("id đang chạy bị trùng → từ chối, không ảnh hưởng lần chạy đầu", async () => {
    const { m, sent } = setupX({});
    await m.setKey("anthropic", "sk-abc-12345");
    const p1 = m.run("d1", req);
    await expect(m.run("d1", req)).rejects.toMatchObject({ detail: "aiDuplicateRun" });
    expect((await p1).text).toBe("ok");
    expect(sent).toHaveLength(1);
    // Xong rồi thì dùng lại id được.
    expect((await m.run("d1", req)).text).toBe("ok");
  });
  it("thời gian chờ: 180 s trên máy, 90 s đám mây, cấu hình được trong 30–600", async () => {
    const { timeoutMsFor } = await import("@taki/ai-provider");
    expect(timeoutMsFor(true)).toBe(180000);
    expect(timeoutMsFor(false)).toBe(90000);
    expect(timeoutMsFor(false, 10)).toBe(30000);
    expect(timeoutMsFor(true, 1000)).toBe(600000);
    expect(timeoutMsFor(true, 240)).toBe(240000);
  });
});
