import { promises as fsp } from "node:fs";
import { randomBytes } from "node:crypto";
import path from "node:path";
import { aiDisabledByOrg, aiPolicyVerdict, NO_POLICY, policyDisables, TakiError, type AiConfig, type AiProviderId, type PolicyState } from "@taki/core";
import { DEFAULTS, endpointOf, hostOf, listModels, PROVIDER_LABEL, runAi, testConnection, timeoutMsFor, type Endpoint, type FetchLike, type ProviderConfig } from "@taki/ai-provider";
import type { AiRequest, AiResult, AiStatus } from "../../../../packages/ui/src/ai";
import { atomicWrite, withFileLock } from "./fs-utils";

/** Mã hóa bằng kho bảo mật của hệ điều hành (Electron safeStorage). */
export interface SecretBox {
  isEncryptionAvailable(): boolean;
  encryptString(s: string): Buffer;
  decryptString(b: Buffer): string;
}

/** Khóa API gắn với đúng origin (scheme://host:port) lúc lưu; chỉ gửi kèm khi yêu cầu đi tới cùng origin. */
interface BoundKey {
  origin: string;
  key: string;
}
type KeyFile = Partial<Record<AiProviderId, BoundKey>>;
const PROVIDERS: AiProviderId[] = ["ollama", "openai-compatible", "anthropic"];

function originOrNull(cfg: { provider: AiProviderId; baseUrl?: string }): string | null {
  try {
    return endpointOf(cfg).origin;
  } catch {
    return null;
  }
}

/** Chuẩn hóa tệp khóa: v2 {v:2, keys:{p:{origin,key}}}; v1 {p:"key"} → gắn với origin mặc định của nhà cung cấp. */
export function normalizeKeyFile(raw: unknown): KeyFile {
  const out: KeyFile = {};
  if (!raw || typeof raw !== "object") return out;
  const r = raw as Record<string, unknown>;
  const v2 = r.v === 2 && r.keys && typeof r.keys === "object" ? (r.keys as Record<string, unknown>) : null;
  for (const p of PROVIDERS) {
    if (v2) {
      const e = v2[p] as Partial<BoundKey> | undefined;
      if (e && typeof e.key === "string" && e.key && typeof e.origin === "string" && e.origin) out[p] = { origin: e.origin, key: e.key };
    } else if (typeof r[p] === "string" && r[p]) {
      const origin = originOrNull({ provider: p });
      if (origin) out[p] = { origin, key: r[p] as string };
    }
  }
  return out;
}

/**
 * Áp bản vá aiConfig trong Main: đồng ý gửi đám mây gắn với origin (consentOrigin do Main đặt, không tin renderer).
 * Đổi nhà cung cấp hoặc origin khi đang có đồng ý → hủy đồng ý, người dùng phải đồng ý lại cho máy chủ mới.
 */
export function applyAiConfigPatch(prev: AiConfig, next: AiConfig): AiConfig {
  const prevOrigin = originOrNull(prev);
  const nextOrigin = originOrNull(next);
  const out: AiConfig = { ...next };
  delete out.consentOrigin;
  if (!next.cloudConsent || !nextOrigin) return { ...out, cloudConsent: false };
  if (prev.cloudConsent) {
    const changed = prev.provider !== next.provider || prevOrigin !== nextOrigin || (prev.consentOrigin !== undefined && prev.consentOrigin !== nextOrigin);
    if (changed) return { ...out, cloudConsent: false };
    return { ...out, consentOrigin: prev.consentOrigin ?? nextOrigin };
  }
  // Vừa bật đồng ý: gắn với máy chủ đang cấu hình.
  return { ...out, consentOrigin: nextOrigin };
}

/** Phán quyết chính sách cho một đích; URL hỏng → không phải lỗi chính sách (lỗi URL được báo riêng). */
export function policyVerdictFor(state: PolicyState, cfg: { provider: AiProviderId; baseUrl?: string }) {
  let origin: string | null = null;
  let local = false;
  try {
    const ep = endpointOf(cfg);
    origin = ep.origin;
    local = ep.local;
  } catch {
    if (aiDisabledByOrg(state)) return "aiOrgDisabled" as const;
    return null;
  }
  return aiPolicyVerdict(state, { provider: cfg.provider, origin, local });
}

/** Bản vá aiConfig từ renderer: bật AI tới đích bị chính sách cấm → từ chối (tắt thì luôn được). */
export function assertAiConfigAllowed(state: PolicyState, next: AiConfig): void {
  if (!next.enabled) return;
  const v = policyVerdictFor(state, next);
  if (v) throw new TakiError("PERMISSION_DENIED", v);
}

type ProviderCfg = { provider: AiProviderId; baseUrl?: string; model?: string };

/** AG-07: giới hạn một lượt hàng loạt do Main áp (renderer không vượt được bằng cách tự đặt số). */
export const BATCH_MAX_ITEMS = 300;
export const BATCH_MAX_CHARS = 300_000;
/** Mỗi mục được gửi tối đa chừng này lần trong một lượt (1 lần + thử lại). */
export const BATCH_MAX_ATTEMPTS = 5;
/** Tổng ký tự gửi đi của một lượt, TÍNH CẢ thử lại. */
export const BATCH_ATTEMPT_CHAR_BUDGET = BATCH_MAX_CHARS * 2;
const BATCH_TTL_MS = 60 * 60 * 1000;

interface BatchLedger {
  token: string;
  total: number;
  /** Số ký tự người dùng đã xem trước và đồng ý cho lượt này. */
  declared: number;
  host: string;
  /** Ký tự của lần gửi đầu từng mục (không được vượt `declared`). */
  firstChars: number;
  /** Ký tự đã gửi, tính mọi lần thử. */
  sentChars: number;
  attempts: Map<number, number>;
  at: number;
}

/**
 * Sổ lượt hàng loạt: lượt phải được MỞ trước (beginBatch: khai số mục, số ký tự, máy chủ đã đồng ý) và nhận mã lượt;
 * mỗi yêu cầu phải mang đúng mã, đúng máy chủ đã khai, không vượt số mục; mỗi LẦN gửi đều được tính
 * (thử lại cũng tính, có trần số lần mỗi mục) nên gửi lại cùng chỉ số không qua mặt được giới hạn ký tự.
 */
export class BatchLedgerBook {
  private book = new Map<string, BatchLedger>();
  constructor(private now: () => number = Date.now) {}
  private sweep(t: number) {
    for (const [k, v] of this.book) if (t - v.at > BATCH_TTL_MS) this.book.delete(k);
  }
  begin(b: { id: string; total: number; chars: number; host: string }): string {
    const t = this.now();
    this.sweep(t);
    if (b.total > BATCH_MAX_ITEMS || b.chars > BATCH_MAX_CHARS) throw new TakiError("FEATURE_UNAVAILABLE", "aiBatchTooLarge");
    if (this.book.has(b.id)) throw new TakiError("FEATURE_UNAVAILABLE", "aiDuplicateRun");
    const token = randomBytes(16).toString("hex");
    this.book.set(b.id, { token, total: b.total, declared: b.chars, host: b.host, firstChars: 0, sentChars: 0, attempts: new Map(), at: t });
    return token;
  }
  admit(b: { id: string; index: number; total: number; token?: string }, chars: number, host: string): void {
    const t = this.now();
    this.sweep(t);
    const l = this.book.get(b.id);
    if (!l || !b.token || b.token !== l.token) throw new TakiError("PERMISSION_DENIED", "aiBatchNoToken");
    if (host !== l.host) throw new TakiError("PERMISSION_DENIED", "aiBatchHostChanged");
    if (b.total !== l.total || b.index >= l.total) throw new TakiError("FEATURE_UNAVAILABLE", "aiBatchTooLarge");
    const n = l.attempts.get(b.index) ?? 0;
    if (n >= BATCH_MAX_ATTEMPTS) throw new TakiError("FEATURE_UNAVAILABLE", "aiBatchTooLarge");
    if (n === 0 && l.firstChars + chars > l.declared) throw new TakiError("FEATURE_UNAVAILABLE", "aiBatchTooLarge");
    if (l.sentChars + chars > BATCH_ATTEMPT_CHAR_BUDGET) throw new TakiError("FEATURE_UNAVAILABLE", "aiBatchTooLarge");
    l.attempts.set(b.index, n + 1);
    if (n === 0) l.firstChars += chars;
    l.sentChars += chars;
    l.at = t;
  }
}

/** Giới hạn tốc độ AI ở Main, KHÔNG dựa vào nhãn hàng loạt của renderer (cửa sổ trượt 60 giây). */
export const AI_RATE_WINDOW_MS = 60_000;
export const AI_RATE_MAX_REQUESTS = 120;
export const AI_RATE_MAX_CHARS = 1_000_000;
/** Khi tổ chức tắt AG-07: yêu cầu không nhãn dồn dập hơn mức này/phút bị coi là chạy hàng loạt. */
export const AI_UNMARKED_MAX_WHEN_BATCH_OFF = 12;

export class AiRateLimiter {
  private log: { at: number; chars: number; marked: boolean }[] = [];
  constructor(private now: () => number = Date.now) {}
  take(chars: number, marked: boolean, batchOff: boolean): void {
    const t = this.now();
    while (this.log.length && t - this.log[0].at >= AI_RATE_WINDOW_MS) this.log.shift();
    const retryAfterMs = this.log.length ? Math.max(1000, AI_RATE_WINDOW_MS - (t - this.log[0].at)) : 1000;
    if (batchOff && !marked && this.log.filter((x) => !x.marked).length >= AI_UNMARKED_MAX_WHEN_BATCH_OFF) throw new TakiError("PERMISSION_DENIED", "aiBatchOrgDisabled");
    const used = this.log.reduce((n, x) => n + x.chars, 0);
    if (this.log.length >= AI_RATE_MAX_REQUESTS || used + chars > AI_RATE_MAX_CHARS) throw new TakiError("PROCESS_FAILED", "aiLocalRateLimited", { retryable: true, retryAfterMs });
    this.log.push({ at: t, chars, marked });
  }
}

/**
 * Trợ lý AI trong tiến trình Main (AG-04): khóa API lưu riêng (ai-keys.bin, mã hóa bằng safeStorage),
 * renderer không bao giờ nhận lại khóa; khóa chỉ gửi tới origin đã lưu cùng nó.
 * Nhà cung cấp đám mây bắt buộc đã đồng ý (gắn với origin) trước khi gửi; http chỉ cho loopback.
 */
export class AiManager {
  private running = new Map<string, AbortController>();
  private batches: BatchLedgerBook;
  private rate: AiRateLimiter;
  constructor(
    private file: string,
    private box: SecretBox,
    private getConfig: () => Promise<AiConfig>,
    private fetchFn: FetchLike = globalThis.fetch as unknown as FetchLike,
    private getPolicy: () => PolicyState = () => NO_POLICY,
    now: () => number = Date.now,
  ) {
    this.batches = new BatchLedgerBook(now);
    this.rate = new AiRateLimiter(now);
  }

  /** Chính sách tổ chức (ORG-01): tắt AI → aiOrgDisabled; nhà cung cấp/máy chủ ngoài danh sách → aiOrgBlocked. */
  private assertPolicy(cfg: { provider: AiProviderId; baseUrl?: string }) {
    const v = policyVerdictFor(this.getPolicy(), cfg);
    if (v) throw new TakiError("PERMISSION_DENIED", v);
  }

  private async readKeys(): Promise<KeyFile> {
    try {
      const buf = await fsp.readFile(this.file);
      if (!this.box.isEncryptionAvailable()) return {};
      return normalizeKeyFile(JSON.parse(this.box.decryptString(buf)));
    } catch {
      return {};
    }
  }

  private async keyFor(provider: AiProviderId, origin: string): Promise<string | undefined> {
    const e = (await this.readKeys())[provider];
    return e && e.origin === origin ? e.key : undefined;
  }

  /** Có khóa dùng được cho máy chủ đang cấu hình (hoặc baseUrl truyền vào) của nhà cung cấp. */
  async hasKey(provider: AiProviderId, baseUrl?: string): Promise<boolean> {
    const origin = originOrNull({ provider, baseUrl: baseUrl ?? (await this.currentBaseUrl(provider)) });
    return !!origin && !!(await this.keyFor(provider, origin));
  }

  private async currentBaseUrl(provider: AiProviderId): Promise<string | undefined> {
    const c = await this.getConfig();
    return c.provider === provider ? c.baseUrl : undefined;
  }

  /** Lưu khóa gắn với origin của baseUrl (mặc định: máy chủ đang cấu hình cho nhà cung cấp này). */
  async setKey(provider: AiProviderId, key: string | null, baseUrl?: string): Promise<void> {
    if (!this.box.isEncryptionAvailable()) throw new TakiError("PERMISSION_DENIED", "aiNoSecureStore");
    // Xóa khóa luôn được phép (kể cả khi tổ chức tắt AI); lưu khóa mới phải qua chính sách.
    if (key) this.assertPolicy({ provider, baseUrl: baseUrl ?? (await this.currentBaseUrl(provider)) });
    const origin = key ? endpointOf({ provider, baseUrl: baseUrl ?? (await this.currentBaseUrl(provider)) }).origin : "";
    await withFileLock(this.file, async () => {
      const keys = await this.readKeys();
      if (key) keys[provider] = { origin, key };
      else delete keys[provider];
      await fsp.mkdir(path.dirname(this.file), { recursive: true });
      await atomicWrite(this.file, new Uint8Array(this.box.encryptString(JSON.stringify({ v: 2, keys }))));
    });
  }

  /** Cấu hình gửi đi: kiểm tra URL (https hoặc loopback), khóa chỉ khi origin khớp, thời gian chờ theo cục bộ/đám mây. */
  private async providerConfig(cfg: ProviderCfg, timeoutSec?: number): Promise<ProviderConfig> {
    const ep = endpointOf(cfg);
    return { provider: cfg.provider, baseUrl: cfg.baseUrl, model: cfg.model, apiKey: await this.keyFor(cfg.provider, ep.origin), timeoutMs: timeoutMsFor(ep.local, timeoutSec) };
  }

  async status(cfg?: AiConfig): Promise<AiStatus & { host: string; hasKey: boolean; secureStore: boolean; needsConsent: boolean }> {
    const c = cfg ?? (await this.getConfig());
    let ep: Endpoint | null = null;
    let urlProblem = "";
    try {
      ep = endpointOf(c);
    } catch (e) {
      urlProblem = e instanceof TakiError && e.detail === "aiInsecureHttp" ? "Máy chủ không phải trên máy phải dùng https://. Sửa trong Cài đặt → Trợ lý AI." : "Địa chỉ máy chủ không hợp lệ. Sửa trong Cài đặt → Trợ lý AI.";
    }
    const local = !!ep?.local;
    const hasKey = !!ep && !!(await this.keyFor(c.provider, ep.origin));
    const needsConsent = !local && !(ep && c.cloudConsent && c.consentOrigin === ep.origin);
    const base = { provider: PROVIDER_LABEL[c.provider], model: c.model || DEFAULTS[c.provider].model, local, host: hostOf(c), hasKey, secureStore: this.box.isEncryptionAvailable(), needsConsent };
    const org = policyVerdictFor(this.getPolicy(), c);
    if (org === "aiOrgDisabled") return { ...base, enabled: false, reason: "Tổ chức của bạn đã tắt Trợ lý AI." };
    if (!c.enabled) return { ...base, enabled: false, reason: "Trợ lý AI đang tắt. Bật trong Cài đặt → Trợ lý AI." };
    if (policyDisables(this.getPolicy(), "AG-07")) Object.assign(base, { batchDisabled: "Tổ chức của bạn đã tắt chạy AI hàng loạt." });
    if (org === "aiOrgBlocked") return { ...base, enabled: false, reason: `Tổ chức của bạn không cho phép gửi tới ${base.host || "máy chủ này"}. Chọn nhà cung cấp khác trong Cài đặt → Trợ lý AI.` };
    if (urlProblem) return { ...base, enabled: false, reason: urlProblem };
    if (!base.model) return { ...base, enabled: false, reason: "Chưa chọn mô hình. Chọn trong Cài đặt → Trợ lý AI." };
    if (c.provider === "anthropic" && !hasKey) return { ...base, enabled: false, reason: `Chưa lưu khóa API cho ${base.host}. Nhập trong Cài đặt → Trợ lý AI.` };
    if (needsConsent) return { ...base, enabled: false, reason: `Cần đồng ý gửi nội dung được chọn tới ${base.host} trong Cài đặt → Trợ lý AI.` };
    return { ...base, enabled: true };
  }

  async listModels(cfg: { provider: AiProviderId; baseUrl?: string }): Promise<string[]> {
    this.assertPolicy(cfg);
    return listModels(this.fetchFn, await this.providerConfig(cfg, (await this.getConfig()).timeoutSec));
  }

  async test(cfg: ProviderCfg): Promise<{ ok: true; model: string }> {
    this.assertPolicy(cfg);
    return testConnection(this.fetchFn, await this.providerConfig(cfg, (await this.getConfig()).timeoutSec));
  }

  async run(id: string, req: AiRequest): Promise<AiResult> {
    // Đăng ký bộ hủy NGAY (trước mọi await) để Dừng sớm vẫn có tác dụng; trùng id → từ chối.
    if (this.running.has(id)) throw new TakiError("FEATURE_UNAVAILABLE", "aiDuplicateRun");
    const ctl = new AbortController();
    this.running.set(id, ctl);
    try {
      // Đọc cấu hình MỘT lần: trạng thái, chính sách và yêu cầu gửi đi dùng cùng một bản (không đổi giữa chừng).
      const c = await this.getConfig();
      const st = await this.status(c);
      // Kiểm tra trong Main (không chỉ ở UI): tắt / thiếu khóa / chưa đồng ý gửi đám mây → không gửi gì.
      this.assertPolicy(c);
      if (!st.enabled) {
        const permission = c.enabled && (st.needsConsent || (c.provider === "anthropic" && !st.hasKey));
        throw new TakiError(permission ? "PERMISSION_DENIED" : "FEATURE_UNAVAILABLE", st.reason);
      }
      const batchOff = policyDisables(this.getPolicy(), "AG-07");
      if (req.batch) {
        // AG-07 ở Main: tổ chức tắt chạy hàng loạt; lượt phải được mở (mã lượt), đúng máy chủ đã đồng ý, trong giới hạn.
        if (batchOff) throw new TakiError("PERMISSION_DENIED", "aiBatchOrgDisabled");
        this.batches.admit(req.batch, req.content.length, hostOf(c));
      }
      // Giới hạn tốc độ của Main áp cho MỌI yêu cầu (có nhãn hay không), tính cả thử lại.
      this.rate.take(req.content.length + (req.context?.length ?? 0) + (req.instruction?.length ?? 0), !!req.batch, batchOff);
      const pc = await this.providerConfig(c, c.timeoutSec);
      if (ctl.signal.aborted) throw new TakiError("CANCELED");
      return await runAi(this.fetchFn, pc, req, ctl.signal);
    } finally {
      if (this.running.get(id) === ctl) this.running.delete(id);
    }
  }

  /** AG-07: mở lượt hàng loạt. Kiểm như một yêu cầu (bật, chính sách, đồng ý đám mây) + máy chủ trùng máy chủ người dùng đã xem. */
  async beginBatch(b: { id: string; total: number; chars: number; host: string }): Promise<{ token: string }> {
    const c = await this.getConfig();
    const st = await this.status(c);
    this.assertPolicy(c);
    if (!st.enabled) throw new TakiError("PERMISSION_DENIED", st.reason);
    if (policyDisables(this.getPolicy(), "AG-07")) throw new TakiError("PERMISSION_DENIED", "aiBatchOrgDisabled");
    if (b.host !== hostOf(c)) throw new TakiError("PERMISSION_DENIED", "aiBatchHostChanged");
    return { token: this.batches.begin(b) };
  }

  cancel(id: string) {
    this.running.get(id)?.abort();
  }
}
