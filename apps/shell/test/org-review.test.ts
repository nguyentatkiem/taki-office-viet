import { mkdtempSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { describe, expect, it } from "vitest";
import { DEFAULT_SETTINGS, parsePolicy, type PolicyState, type UserSettings } from "@taki/core";
import { collabConfigFrom } from "../src/main/locks";
import { assertKvWriteAllowed, assertMcpRegisterAllowed, settingsPolicyHooks } from "../src/main/org";
import { SyncService } from "../src/main/sync";
import { defaultAdapters } from "../src/main/sync/adapters";

/** Hồi quy cho đợt rà soát ORG-01 (P2). Dữ liệu hư cấu. */
class MemKv {
  m = new Map<string, unknown>();
  async get(ns: string) {
    return this.m.has(ns) ? structuredClone(this.m.get(ns)) : null;
  }
  async set(ns: string, v: unknown) {
    this.m.set(ns, structuredClone(v));
  }
}
class MemSettings {
  s: UserSettings = structuredClone(DEFAULT_SETTINGS);
  async get() {
    return structuredClone(this.s);
  }
  async set(p: Partial<UserSettings>) {
    this.s = { ...this.s, ...p };
    return this.s;
  }
}
const tmp = () => mkdtempSync(path.join(os.tmpdir(), "taki-orgrv-"));
const prof = (id: string, name: string) => ({ id, version: 1, name, taxCode: "0100000000", address: "Số 1 Phố Hư Cấu", phone: "", email: "", signer: "", signerTitle: "", color: "#1A5FD6", logo: null, updatedAt: 1 });
const pol = (o: unknown): PolicyState => parsePolicy(JSON.stringify(o));

describe("review ORG #1 · đồng bộ tôn trọng profile.locked / VN-04", () => {
  it("defaultAdapters bỏ namespace hồ sơ khi không cho phép", () => {
    const kv = new MemKv();
    const s = new MemSettings();
    expect(defaultAdapters(kv, s).map((a) => a.ns)).toContain("profiles");
    expect(defaultAdapters(kv, s, undefined, { profiles: false }).map((a) => a.ns)).not.toContain("profiles");
  });
  for (const [label, locked] of [
    ["profile.locked", { profile: { locked: true } }],
    ["features VN-04", { features: { disabled: ["VN-04"] } }],
  ] as const) {
    it(`máy B bị khóa (${label}): không nhận hồ sơ chèn từ thư mục, hồ sơ riêng không bị xóa`, async () => {
      const folder = tmp();
      const a = { kv: new MemKv(), settings: new MemSettings() };
      const A = new SyncService({ userData: tmp(), kv: a.kv, settings: a.settings, getPolicy: () => pol({}) , hostname: "MAY-A" });
      await a.kv.set("profiles", { version: 1, profiles: [prof("x1", "Injected")], defaultId: "x1" });
      await A.setFolder(folder);
      await A.syncNow();
      const b = { kv: new MemKv(), settings: new MemSettings() };
      await b.kv.set("profiles", { version: 1, profiles: [prof("b1", "Của B")], defaultId: "b1" });
      const policyB = pol({ ...locked, sync: { enabled: true, folder } });
      const B = new SyncService({ userData: tmp(), kv: b.kv, settings: b.settings, getPolicy: () => policyB, hostname: "MAY-B" });
      await B.syncNow();
      const got = (await b.kv.get("profiles")) as { profiles: { name: string }[] };
      expect(got.profiles.map((p) => p.name)).toEqual(["Của B"]);
    });
  }
});

describe("review ORG #5 · tắt năng lực được thực thi ở Main", () => {
  it("COLLAB-01 trong features.disabled tắt khóa cộng tác", () => {
    expect(collabConfigFrom(pol({ features: { disabled: ["COLLAB-01"] } }).policy).enabled).toBe(false);
    expect(collabConfigFrom(pol({}).policy).enabled).toBe(true);
  });
  it("VN-04/VN-06 chặn ghi kv của công cụ; AG-03 chặn đăng ký MCP", () => {
    expect(() => assertKvWriteAllowed(pol({ features: { disabled: ["VN-04"] } }), "profiles")).toThrow(/orgFeatureDisabled/);
    expect(() => assertKvWriteAllowed(pol({ features: { disabled: ["VN-06"] } }), "recon.mappings")).toThrow(/orgFeatureDisabled/);
    expect(() => assertKvWriteAllowed(pol({ features: { disabled: ["VN-06"] } }), "profiles")).not.toThrow();
    expect(() => assertMcpRegisterAllowed(pol({ features: { disabled: ["AG-03"] } }))).toThrow(/orgMcpBlocked/);
    expect(() => assertMcpRegisterAllowed(pol({}))).not.toThrow();
  });
});

describe("review ORG #7 · thư mục ép buộc không mở rộng an toàn được", () => {
  it("outputFolder có '..' → về mặc định (null), không lấy giá trị người dùng", () => {
    const hooks = settingsPolicyHooks(() => pol({ settings: { outputFolder: "/srv/../etc" } }));
    expect(hooks.overlay({ ...DEFAULT_SETTINGS, outputFolder: "/home/u/Riêng" }).outputFolder).toBeNull();
  });
  it("thư mục đồng bộ ép buộc có '..' → đồng bộ tắt", async () => {
    const S = new SyncService({ userData: tmp(), kv: new MemKv(), settings: new MemSettings(), getPolicy: () => pol({ sync: { enabled: true, folder: "/srv/../etc" } }) });
    const st = await S.status();
    expect(st.enabled).toBe(false);
    expect(st.canChangeFolder).toBe(false);
  });
});
