import { mkdtempSync, readFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { describe, expect, it } from "vitest";
import type { AiConfig } from "@taki/core";
import type { FetchLike } from "@taki/ai-provider";
import { AiManager, type SecretBox } from "../src/main/ai";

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
    const { m, calls } = setup({ cloudConsent: true });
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
