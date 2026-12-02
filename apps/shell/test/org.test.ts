import { mkdtempSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { describe, expect, it } from "vitest";
import { isAvailable, listCapabilities, parsePolicy, setOrgDisabledCapabilities, type AiConfig, type PolicyState } from "@taki/core";
import type { FetchLike } from "@taki/ai-provider";
import { AiManager, assertAiConfigAllowed, type SecretBox } from "../src/main/ai";
import { applyOrgPolicyAtStartup, assertKvWriteAllowed, assertMcpRegisterAllowed, settingsPolicyHooks } from "../src/main/org";
import { SettingsStore } from "../src/main/stores";

const pol = (o: unknown): PolicyState => parsePolicy(JSON.stringify(o));
const box: SecretBox = { isEncryptionAvailable: () => true, encryptString: (s) => Buffer.from(s), decryptString: (b) => b.toString() };
const req = { task: "rewrite" as const, scopeLabel: "Đoạn 1", content: "xin chào", kind: "prose" as const };

function ai(cfg: Partial<AiConfig>, policy: PolicyState) {
  const calls: string[] = [];
  const fetchFn: FetchLike = async (url) => {
    calls.push(url);
    return { ok: true, status: 200, json: async () => ({ models: [{ name: "qwen" }], message: { content: "chào" }, content: [{ type: "text", text: "chào" }] }), text: async () => "" };
  };
  const conf: AiConfig = { enabled: true, provider: "ollama", baseUrl: "http://127.0.0.1:11434", model: "qwen", cloudConsent: false, ...cfg };
  const dir = mkdtempSync(path.join(os.tmpdir(), "org-ai-"));
  return { m: new AiManager(path.join(dir, "k.bin"), box, async () => conf, fetchFn, () => policy), calls };
}

describe("ORG-01 · AI trong Main", () => {
  it("tổ chức tắt AI → status tắt, run/test/listModels/setKey bị từ chối, không gọi mạng", async () => {
    const { m, calls } = ai({}, pol({ ai: { enabled: false } }));
    expect(await m.status()).toMatchObject({ enabled: false, reason: "Tổ chức của bạn đã tắt Trợ lý AI." });
    await expect(m.run("r", req)).rejects.toMatchObject({ code: "PERMISSION_DENIED", detail: "aiOrgDisabled" });
    await expect(m.test({ provider: "ollama" })).rejects.toMatchObject({ detail: "aiOrgDisabled" });
    await expect(m.listModels({ provider: "ollama" })).rejects.toMatchObject({ detail: "aiOrgDisabled" });
    await expect(m.setKey("anthropic", "sk-x")).rejects.toMatchObject({ detail: "aiOrgDisabled" });
    await m.setKey("anthropic", null); // xóa khóa vẫn được
    expect(calls).toEqual([]);
  });
  it("features.disabled AG-05 cũng tắt AI", async () => {
    const { m } = ai({}, pol({ features: { disabled: ["AG-05"] } }));
    await expect(m.run("r", req)).rejects.toMatchObject({ detail: "aiOrgDisabled" });
  });
  it("allowCloud:false chặn đám mây, cho phép máy chủ trên máy", async () => {
    const p = pol({ ai: { allowCloud: false } });
    const local = ai({}, p);
    expect((await local.m.run("r", req)).text).toBe("chào");
    const cloud = ai({ provider: "anthropic", baseUrl: undefined, model: "claude-sonnet-5-5", cloudConsent: true, consentOrigin: "https://api.anthropic.com" }, p);
    expect((await cloud.m.status()).enabled).toBe(false);
    await expect(cloud.m.run("r", req)).rejects.toMatchObject({ detail: "aiOrgBlocked" });
    expect(cloud.calls).toEqual([]);
  });
  it("allowedProviders + allowedOrigins (so khớp origin chuẩn hóa)", async () => {
    const p = pol({ ai: { allowedProviders: ["openai-compatible"], allowedOrigins: ["https://AI.vidu.local:443"] } });
    expect(() => assertAiConfigAllowed(p, { enabled: true, provider: "openai-compatible", baseUrl: "https://ai.vidu.local/v1", cloudConsent: false })).not.toThrow();
    expect(() => assertAiConfigAllowed(p, { enabled: true, provider: "openai-compatible", baseUrl: "https://khac.vidu.local/v1", cloudConsent: false })).toThrow(/aiOrgBlocked/);
    expect(() => assertAiConfigAllowed(p, { enabled: true, provider: "ollama", cloudConsent: false })).toThrow(/aiOrgBlocked/);
    // Tắt AI luôn ghi được, kể cả với nhà cung cấp bị cấm.
    expect(() => assertAiConfigAllowed(p, { enabled: false, provider: "ollama", cloudConsent: false })).not.toThrow();
  });
  it("không có chính sách → hành vi cũ", async () => {
    const { m } = ai({}, pol({}));
    expect((await m.run("r", req)).text).toBe("chào");
  });
});

describe("ORG-01 · cài đặt ép buộc", () => {
  it("phủ khi đọc, bỏ qua khi ghi, không lưu giá trị ép", async () => {
    let p = pol({ settings: { autosaveRecoverySeconds: 45, locale: "vi", outputFolder: "~/Xuat" } });
    const dir = mkdtempSync(path.join(os.tmpdir(), "org-set-"));
    const s = new SettingsStore(dir, settingsPolicyHooks(() => p));
    const r = await s.set({ autosaveRecoverySeconds: 10, locale: "en", theme: "dark" });
    expect(r).toMatchObject({ autosaveRecoverySeconds: 45, locale: "vi", theme: "dark", outputFolder: path.join(os.homedir(), "Xuat") });
    // Gỡ chính sách → giá trị người dùng trước đó (mặc định), không phải giá trị ép.
    p = pol({});
    expect(await s.get()).toMatchObject({ autosaveRecoverySeconds: 15, locale: "vi", theme: "dark", outputFolder: null });
    p = pol({ settings: { autosaveRecoverySeconds: 45 } });
    expect((await s.reset()).autosaveRecoverySeconds).toBe(45);
  });
});

describe("ORG-01 · kv, MCP, năng lực", () => {
  it("khóa hồ sơ chỉ chặn namespace profiles", () => {
    const p = pol({ profile: { locked: true } });
    expect(() => assertKvWriteAllowed(p, "profiles")).toThrow(/orgProfilesLocked/);
    expect(() => assertKvWriteAllowed(p, "recon-mappings")).not.toThrow();
    expect(() => assertKvWriteAllowed(pol({}), "profiles")).not.toThrow();
  });
  it("cấm đăng ký MCP", () => {
    expect(() => assertMcpRegisterAllowed(pol({ integrations: { allowMcpRegister: false } }))).toThrow(/orgMcpBlocked/);
    expect(() => assertMcpRegisterAllowed(pol({}))).not.toThrow();
  });
  it("features.disabled tắt năng lực trong registry", () => {
    applyOrgPolicyAtStartup(pol({ features: { disabled: ["VN-06", "PDF-05"] } }));
    try {
      expect(isAvailable("VN-06")).toBe(false);
      expect(isAvailable("VN-05")).toBe(true);
      expect(listCapabilities().find((c) => c.id === "PDF-05")).toMatchObject({ state: "unavailable", reasonKey: "capability.org" });
    } finally {
      setOrgDisabledCapabilities([]);
    }
    expect(isAvailable("VN-06")).toBe(true);
  });
});

describe("taki/policy.example.json", () => {
  it("hợp lệ, không cảnh báo", async () => {
    const { readFileSync } = await import("node:fs");
    const s = parsePolicy(readFileSync(path.join(__dirname, "../../../taki/policy.example.json"), "utf8"));
    expect(s.errors).toEqual([]);
    expect(s.warnings).toEqual([]);
    expect(s.policy.organization?.name).toBe("Công ty TNHH Ví Dụ");
  });
});
