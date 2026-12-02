import { promises as fsp } from "node:fs";
import path from "node:path";
import { TakiError, type AiConfig, type AiProviderId } from "@taki/core";
import { DEFAULTS, hostOf, isLocal, listModels, PROVIDER_LABEL, runAi, testConnection, type FetchLike, type ProviderConfig } from "@taki/ai-provider";
import type { AiRequest, AiResult, AiStatus } from "../../../../packages/ui/src/ai";
import { atomicWrite, withFileLock } from "./fs-utils";

/** Mã hóa bằng kho bảo mật của hệ điều hành (Electron safeStorage). */
export interface SecretBox {
  isEncryptionAvailable(): boolean;
  encryptString(s: string): Buffer;
  decryptString(b: Buffer): string;
}

/**
 * Trợ lý AI trong tiến trình Main (AG-04): khóa API lưu riêng (ai-keys.bin, mã hóa bằng safeStorage),
 * renderer không bao giờ nhận lại khóa. Nhà cung cấp đám mây bắt buộc đã đồng ý trước khi gửi.
 */
export class AiManager {
  private running = new Map<string, AbortController>();
  constructor(
    private file: string,
    private box: SecretBox,
    private getConfig: () => Promise<AiConfig>,
    private fetchFn: FetchLike = globalThis.fetch as unknown as FetchLike,
  ) {}

  private async readKeys(): Promise<Partial<Record<AiProviderId, string>>> {
    try {
      const buf = await fsp.readFile(this.file);
      if (!this.box.isEncryptionAvailable()) return {};
      return JSON.parse(this.box.decryptString(buf));
    } catch {
      return {};
    }
  }

  async hasKey(provider: AiProviderId): Promise<boolean> {
    return !!(await this.readKeys())[provider];
  }

  async setKey(provider: AiProviderId, key: string | null): Promise<void> {
    if (!this.box.isEncryptionAvailable()) throw new TakiError("PERMISSION_DENIED", "aiNoSecureStore");
    await withFileLock(this.file, async () => {
      const keys = await this.readKeys();
      if (key) keys[provider] = key;
      else delete keys[provider];
      await fsp.mkdir(path.dirname(this.file), { recursive: true });
      await atomicWrite(this.file, new Uint8Array(this.box.encryptString(JSON.stringify(keys))));
    });
  }

  private async providerConfig(cfg: { provider: AiProviderId; baseUrl?: string; model?: string }): Promise<ProviderConfig> {
    const keys = await this.readKeys();
    return { provider: cfg.provider, baseUrl: cfg.baseUrl, model: cfg.model, apiKey: keys[cfg.provider] };
  }

  async status(): Promise<AiStatus & { host: string; hasKey: boolean; secureStore: boolean; needsConsent: boolean }> {
    const c = await this.getConfig();
    const local = isLocal(c);
    const hasKey = await this.hasKey(c.provider);
    const base = { provider: PROVIDER_LABEL[c.provider], model: c.model || DEFAULTS[c.provider].model, local, host: hostOf(c), hasKey, secureStore: this.box.isEncryptionAvailable(), needsConsent: !local && !c.cloudConsent };
    if (!c.enabled) return { ...base, enabled: false, reason: "Trợ lý AI đang tắt. Bật trong Cài đặt → Trợ lý AI." };
    if (!base.model) return { ...base, enabled: false, reason: "Chưa chọn mô hình. Chọn trong Cài đặt → Trợ lý AI." };
    if (c.provider === "anthropic" && !hasKey) return { ...base, enabled: false, reason: "Chưa lưu khóa API. Nhập trong Cài đặt → Trợ lý AI." };
    if (base.needsConsent) return { ...base, enabled: false, reason: `Cần đồng ý gửi nội dung được chọn tới ${base.host} trong Cài đặt → Trợ lý AI.` };
    return { ...base, enabled: true };
  }

  async listModels(cfg: { provider: AiProviderId; baseUrl?: string }): Promise<string[]> {
    return listModels(this.fetchFn, await this.providerConfig(cfg));
  }

  async test(cfg: { provider: AiProviderId; baseUrl?: string; model?: string }): Promise<{ ok: true; model: string }> {
    return testConnection(this.fetchFn, await this.providerConfig(cfg));
  }

  async run(id: string, req: AiRequest): Promise<AiResult> {
    const st = await this.status();
    // Kiểm tra trong Main (không chỉ ở UI): tắt / thiếu khóa / chưa đồng ý gửi đám mây → không gửi gì.
    const c = await this.getConfig();
    if (!st.enabled) {
      const permission = c.enabled && (st.needsConsent || (c.provider === "anthropic" && !st.hasKey));
      throw new TakiError(permission ? "PERMISSION_DENIED" : "FEATURE_UNAVAILABLE", st.reason);
    }
    const ctl = new AbortController();
    this.running.set(id, ctl);
    try {
      return await runAi(this.fetchFn, await this.providerConfig(c), req, ctl.signal);
    } finally {
      this.running.delete(id);
    }
  }

  cancel(id: string) {
    this.running.get(id)?.abort();
  }
}
