import { mkdtempSync, promises as fsp, readdirSync, writeFileSync, mkdirSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { describe, expect, it } from "vitest";
import { DEFAULT_SETTINGS, NO_POLICY, parsePolicy, type PolicyState, type UserSettings } from "@taki/core";
import { emptyState, encodeId, listConflicts, nodeSyncFs, SYNC_DIR_NAME, syncOnce, TOMBSTONE_TTL_MS, type SyncFs, type SyncState } from "../src/main/sync/engine";
import { defaultAdapters, profilesAdapter, recordAdapter, settingsAdapter } from "../src/main/sync/adapters";
import { SyncService } from "../src/main/sync";

class MemKv {
  m = new Map<string, unknown>();
  writes = 0;
  async get(ns: string) {
    return this.m.has(ns) ? structuredClone(this.m.get(ns)) : null;
  }
  async set(ns: string, v: unknown) {
    this.writes++;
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

const tmp = () => mkdtempSync(path.join(os.tmpdir(), "taki-sync-"));
const prof = (id: string, name: string, t = 1) => ({ id, version: 1, name, taxCode: "0100000000", address: "Số 1 Phố Hư Cấu", phone: "", email: "", signer: "", signerTitle: "", color: "#1A5FD6", logo: null, updatedAt: t });

/** Một "máy" dùng chung thư mục đồng bộ. */
class Device {
  kv = new MemKv();
  settings = new MemSettings();
  state: SyncState = emptyState();
  clock: number;
  lastReport: Awaited<ReturnType<typeof syncOnce>>["report"] | null = null;
  constructor(public id: string, public folder: string, clock = 1_000_000, public fs: SyncFs = nodeSyncFs) {
    this.clock = clock;
  }
  async sync() {
    const { state, report } = await syncOnce({ folder: this.folder, deviceId: this.id, deviceName: `Máy ${this.id}`, adapters: defaultAdapters(this.kv, this.settings), fs: this.fs, now: () => this.clock }, this.state);
    this.state = state;
    this.lastReport = report;
    this.clock += 1000;
    return report;
  }
  async profiles() {
    return ((await this.kv.get("profiles")) as { profiles: { id: string; name: string }[]; defaultId: string | null } | null) ?? { profiles: [], defaultId: null };
  }
  async setProfiles(list: ReturnType<typeof prof>[], defaultId: string | null = list[0]?.id ?? null) {
    await this.kv.set("profiles", { version: 1, profiles: list, defaultId });
  }
}

describe("SYNC-01 · bộ máy đồng bộ", () => {
  it("tạo bố cục thư mục đúng đặc tả và đẩy hồ sơ sang máy khác", async () => {
    const f = tmp();
    const a = new Device("a", f);
    const b = new Device("b", f);
    await a.setProfiles([prof("p1", "Công ty Hư Cấu A")]);
    const r1 = await a.sync();
    expect(r1.pushed).toBeGreaterThan(0);
    const root = path.join(f, SYNC_DIR_NAME);
    expect(JSON.parse(await fsp.readFile(path.join(root, "format.json"), "utf8"))).toMatchObject({ format: "taki-sync", version: 1, folderId: expect.stringMatching(/^[a-z0-9-]{8,80}$/) });
    expect(readdirSync(path.join(root, "items", "profiles"))).toContain("p1.json");
    expect(readdirSync(path.join(root, "devices"))).toEqual(["a.json"]);
    const r2 = await b.sync();
    expect(r2.pulled).toBeGreaterThan(0);
    expect(r2.changedNamespaces).toContain("profiles");
    expect((await b.profiles()).profiles.map((p) => p.name)).toEqual(["Công ty Hư Cấu A"]);
    expect((await b.profiles()).defaultId).toBe("p1");
    expect(r2.devices.map((d) => d.deviceId).sort()).toEqual(["a", "b"]);
    // Lượt sau không còn gì thay đổi
    const r3 = await a.sync();
    expect(r3.pushed + r3.pulled).toBe(0);
  });

  it("sửa một phía → bên kia nhận; xóa → tombstone lan sang", async () => {
    const f = tmp();
    const a = new Device("a", f);
    const b = new Device("b", f);
    await a.setProfiles([prof("p1", "A1"), prof("p2", "A2")]);
    await a.sync();
    await b.sync();
    await b.setProfiles([prof("p1", "A1 sửa")]);
    await b.sync();
    await a.sync();
    expect((await a.profiles()).profiles.map((p) => p.name)).toEqual(["A1 sửa"]);
    const tomb = JSON.parse(await fsp.readFile(path.join(f, SYNC_DIR_NAME, "items", "profiles", "p2.json"), "utf8"));
    expect(tomb.deleted).toBe(true);
    expect(tomb.data).toBeUndefined();
  });

  it("cùng sửa một mục: bản revision lớn hơn thắng, bản thua lưu vào conflicts/", async () => {
    const f = tmp();
    const a = new Device("a", f, 1_000_000);
    const b = new Device("b", f, 1_000_000);
    await a.setProfiles([prof("p1", "Gốc")]);
    await a.sync();
    await b.sync();
    await a.setProfiles([prof("p1", "Sửa ở A")]);
    await b.setProfiles([prof("p1", "Sửa ở B")]);
    b.clock = a.clock + 5000; // B sửa sau (cùng seq Lamport → thời gian phân xử)
    await a.sync();
    const rb = await b.sync();
    expect(rb.conflicts).toEqual([{ ns: "profiles", id: "p1", winner: "local" }]);
    await a.sync();
    expect((await a.profiles()).profiles[0].name).toBe("Sửa ở B");
    const c = await listConflicts(f);
    expect(c.length).toBe(1);
    expect(c[0]).toMatchObject({ ns: "profiles", id: "p1", device: "a" });
    expect(JSON.parse(await fsp.readFile(c[0].file, "utf8")).data.name).toBe("Sửa ở A");
  });

  it("đồng hồ lệch: sửa sau khi đã thấy bản khác vẫn thắng nhờ seq Lamport", async () => {
    const f = tmp();
    const a = new Device("a", f, 9_000_000_000); // đồng hồ A chạy nhanh
    const b = new Device("b", f, 1_000_000); // đồng hồ B chậm
    await a.setProfiles([prof("p1", "A viết")]);
    await a.sync();
    await b.sync();
    await b.setProfiles([prof("p1", "B viết sau")]);
    const rb = await b.sync();
    expect(rb.conflicts).toEqual([]);
    await a.sync();
    expect((await a.profiles()).profiles[0].name).toBe("B viết sau");
  });

  it("xóa ở A, sửa ở B cùng lúc: sửa thắng, không mất dữ liệu", async () => {
    const f = tmp();
    const a = new Device("a", f);
    const b = new Device("b", f);
    await a.setProfiles([prof("p1", "Gốc")]);
    await a.sync();
    await b.sync();
    await a.setProfiles([]);
    await b.setProfiles([prof("p1", "B sửa")]);
    await a.sync();
    await b.sync();
    await a.sync();
    expect((await a.profiles()).profiles.map((p) => p.name)).toEqual(["B sửa"]);
    expect((await b.profiles()).profiles.map((p) => p.name)).toEqual(["B sửa"]);
    // và chiều ngược lại: A sửa, B xóa
    await a.setProfiles([prof("p1", "A sửa")]);
    await b.setProfiles([]);
    await b.sync();
    await a.sync();
    await b.sync();
    expect((await b.profiles()).profiles.map((p) => p.name)).toEqual(["A sửa"]);
  });

  it("tạo lại mục sau khi đã xóa (hồi sinh tombstone)", async () => {
    const f = tmp();
    const a = new Device("a", f);
    const b = new Device("b", f);
    await a.setProfiles([prof("p1", "Một")]);
    await a.sync();
    await b.sync();
    await a.setProfiles([]);
    await a.sync();
    await b.sync();
    expect((await b.profiles()).profiles).toEqual([]);
    await b.setProfiles([prof("p1", "Tạo lại")]);
    await b.sync();
    await a.sync();
    expect((await a.profiles()).profiles.map((p) => p.name)).toEqual(["Tạo lại"]);
  });

  it("tombstone quá 90 ngày được thu gom", async () => {
    const f = tmp();
    const a = new Device("a", f);
    await a.setProfiles([prof("p1", "Một"), prof("p2", "Hai")]);
    await a.sync();
    await a.setProfiles([prof("p2", "Hai")]);
    await a.sync();
    expect(readdirSync(path.join(f, SYNC_DIR_NAME, "items", "profiles"))).toContain("p1.json");
    a.clock += TOMBSTONE_TTL_MS + 1;
    const r = await a.sync();
    expect(r.gcRemoved).toBe(1);
    expect(readdirSync(path.join(f, SYNC_DIR_NAME, "items", "profiles"))).not.toContain("p1.json");
  });

  it("bỏ qua bản sao xung đột của ứng dụng đám mây, tệp dở dang, tệp quá lớn — không hỏng dữ liệu cục bộ", async () => {
    const f = tmp();
    const a = new Device("a", f);
    const b = new Device("b", f);
    await a.setProfiles([prof("p1", "Thật")]);
    await a.sync();
    const dir = path.join(f, SYNC_DIR_NAME, "items", "profiles");
    const good = await fsp.readFile(path.join(dir, "p1.json"), "utf8");
    const fake = good.replace("Thật", "Giả");
    writeFileSync(path.join(dir, "p1 (1).json"), fake);
    writeFileSync(path.join(dir, "p1 (Máy A's conflicted copy).json"), fake);
    writeFileSync(path.join(dir, "p1-conflict-20261202.json"), fake);
    writeFileSync(path.join(dir, "p9.json"), '{"ns":"profiles","id":"p9","rev":'); // tải dở
    writeFileSync(path.join(dir, "big.json"), JSON.stringify({ ns: "profiles", id: "big", rev: { time: 1, device: "x", seq: 1 }, data: { name: "x".repeat(1024 * 1024 + 10) } }));
    const r = await b.sync();
    expect((await b.profiles()).profiles.map((p) => p.name)).toEqual(["Thật"]);
    const reasons = Object.fromEntries(r.skipped.map((s) => [path.basename(s.file), s.reason]));
    expect(reasons["p1 (1).json"]).toBe("conflictCopy");
    expect(reasons["p1 (Máy A's conflicted copy).json"]).toBe("conflictCopy");
    expect(reasons["p1-conflict-20261202.json"]).toBe("conflictCopy");
    expect(reasons["p9.json"]).toBe("invalidJson");
    expect(reasons["big.json"]).toBe("tooLarge");
  });

  it("tệp mục đang tải dở: không ghi đè, không xóa cục bộ; lượt sau khi tệp đủ thì nhận", async () => {
    const f = tmp();
    const a = new Device("a", f);
    const b = new Device("b", f);
    await a.setProfiles([prof("p1", "Một")]);
    await a.sync();
    await b.sync();
    const file = path.join(f, SYNC_DIR_NAME, "items", "profiles", "p1.json");
    await a.setProfiles([prof("p1", "Hai")]);
    await a.sync();
    const full = await fsp.readFile(file, "utf8");
    writeFileSync(file, full.slice(0, 20));
    await b.setProfiles([prof("p1", "B sửa")]); // B cũng sửa trong lúc tệp đang dở
    await b.sync();
    expect(await fsp.readFile(file, "utf8")).toBe(full.slice(0, 20)); // không ghi đè
    expect((await b.profiles()).profiles[0].name).toBe("B sửa");
    writeFileSync(file, full);
    const r = await b.sync();
    expect(r.conflicts.length).toBe(1);
  });

  it("lỗi ghi giữa chừng (mất mạng tới NAS) không làm hỏng trạng thái — lượt sau hoàn tất", async () => {
    const f = tmp();
    let fail = true;
    const flaky: SyncFs = { ...nodeSyncFs, writeFile: async (p, d) => (fail && p.includes(`${path.sep}items${path.sep}`) ? Promise.reject(new Error("EIO")) : nodeSyncFs.writeFile(p, d)) };
    const a = new Device("a", f, 1_000_000, flaky);
    await a.setProfiles([prof("p1", "Một")]);
    const before = a.state;
    await expect(a.sync()).rejects.toThrow("EIO");
    expect(a.state).toBe(before); // caller giữ trạng thái cũ
    fail = false;
    const r = await a.sync();
    expect(r.pushed).toBeGreaterThan(0);
    const b = new Device("b", f);
    await b.sync();
    expect((await b.profiles()).profiles.map((p) => p.name)).toEqual(["Một"]);
  });

  it("thư mục của phiên bản mới hơn hoặc không phải của TAKI: từ chối", async () => {
    const f = tmp();
    mkdirSync(path.join(f, SYNC_DIR_NAME));
    writeFileSync(path.join(f, SYNC_DIR_NAME, "format.json"), JSON.stringify({ format: "taki-sync", version: 2 }));
    await expect(new Device("a", f).sync()).rejects.toMatchObject({ code: "formatNewer" });
    writeFileSync(path.join(f, SYNC_DIR_NAME, "format.json"), JSON.stringify({ format: "khac" }));
    await expect(new Device("a", f).sync()).rejects.toMatchObject({ code: "formatForeign" });
  });

  it("lần đầu nối thư mục: dữ liệu trong thư mục thắng, cài đặt mặc định không tạo xung đột", async () => {
    const f = tmp();
    const a = new Device("a", f);
    a.settings.s.theme = "dark";
    a.settings.s.autosaveRecoverySeconds = 30;
    await a.sync();
    const b = new Device("b", f);
    const r = await b.sync();
    expect(b.settings.s.theme).toBe("dark");
    expect(b.settings.s.autosaveRecoverySeconds).toBe(30);
    expect(r.conflicts).toEqual([]);
    // Máy đã có hồ sơ khác cùng id: bản thư mục thắng, bản cục bộ vào conflicts/
    const c = new Device("c", f);
    await a.setProfiles([prof("p1", "Của A")]);
    await a.sync();
    await c.setProfiles([prof("p1", "Của C")]);
    const rc = await c.sync();
    expect((await c.profiles()).profiles[0].name).toBe("Của A");
    expect(rc.conflicts).toEqual([{ ns: "profiles", id: "p1", winner: "remote" }]);
  });

  it("không bao giờ đồng bộ khóa AI, cấu hình AI, đường dẫn", async () => {
    const f = tmp();
    const a = new Device("a", f);
    a.settings.s.outputFolder = "/home/nv/Bí mật";
    a.settings.s.aiConfig = { ...a.settings.s.aiConfig, enabled: true, baseUrl: "https://ai.vd.local" };
    await a.kv.set("ai-keys", { k: "sk-bi-mat" });
    await a.kv.set("recent", ["/home/nv/a.docx"]);
    await a.sync();
    const all = JSON.stringify(await readAll(path.join(f, SYNC_DIR_NAME)));
    expect(all).not.toContain("Bí mật");
    expect(all).not.toContain("ai.vd.local");
    expect(all).not.toContain("sk-bi-mat");
    expect(all).not.toContain("a.docx");
  });

  it("mã hóa id an toàn cho hệ thống tệp không phân biệt hoa/thường", () => {
    expect(encodeId("p1")).toBe("p1");
    expect(encodeId("A")).not.toBe(encodeId("a"));
    expect(encodeId("../x")).not.toContain("/");
    expect(encodeId("x".repeat(200)).startsWith("h-")).toBe(true);
    expect(encodeId("Tên có dấu (1).json")).toMatch(/^[a-z0-9_~-]+$/);
  });

  it("ánh xạ đối soát: mỗi khóa một mục, khóa dài dùng băm", async () => {
    const f = tmp();
    const a = new Device("a", f);
    const sig = "mã đơn hàng|ngày|số tiền|" + "cột phụ|".repeat(30);
    await a.kv.set("recon.mappings", { [sig]: { schemaId: "shopee-orders" } });
    await a.sync();
    const b = new Device("b", f);
    await b.sync();
    expect(await b.kv.get("recon.mappings")).toEqual({ [sig]: { schemaId: "shopee-orders" } });
  });
});

describe("SYNC-01 · bộ chuyển đổi", () => {
  it("hồ sơ: giữ thứ tự hiện có, hồ sơ mới thêm cuối, defaultId hợp lệ", async () => {
    const kv = new MemKv();
    await kv.set("profiles", { version: 1, profiles: [prof("b", "B"), prof("a", "A")], defaultId: "a" });
    const ad = profilesAdapter(kv);
    await ad.apply([
      { id: "c", data: prof("c", "C", 5) },
      { id: "a", data: undefined },
      { id: "b", data: prof("b", "B2") },
    ]);
    const s = (await kv.get("profiles")) as { profiles: { id: string; name: string }[]; defaultId: string };
    expect(s.profiles.map((p) => p.name)).toEqual(["B2", "C"]);
    // defaultId không bị tự "sửa" (hồ sơ có thể chưa về tới); nơi đọc tự rơi về hồ sơ đầu tiên.
    expect(s.defaultId).toBe("a");
  });
  it("cài đặt: chỉ nhận giá trị hợp lệ trong danh sách trắng, bỏ khóa bị chính sách ép", async () => {
    const st = new MemSettings();
    const ad = settingsAdapter(st, { locked: () => new Set(["locale"]) });
    expect([...(await ad.read()).keys()].sort()).toEqual(["autosaveRecoverySeconds", "locale", "restoreSession", "theme"]);
    expect(ad.skip?.("locale")).toBe(true);
    await ad.apply([
      { id: "theme", data: "neon" },
      { id: "autosaveRecoverySeconds", data: 20 },
      { id: "locale", data: "en" },
      { id: "aiConfig", data: { enabled: true } },
    ]);
    expect(st.s.theme).toBe("system");
    expect(st.s.autosaveRecoverySeconds).toBe(20);
    expect(st.s.locale).toBe("vi");
    expect(st.s.aiConfig.enabled).toBe(false);
  });
  it("record adapter bỏ giá trị null", async () => {
    const kv = new MemKv();
    await kv.set("recon.mappings", { a: 1, b: null });
    expect([...(await recordAdapter(kv, "recon.mappings").read()).keys()]).toEqual(["a"]);
  });
});

describe("SYNC-01 · dịch vụ và chính sách", () => {
  const svc = (policy: PolicyState = NO_POLICY, onApplied?: (ns: string[]) => void) => {
    const kv = new MemKv();
    const settings = new MemSettings();
    const s = new SyncService({ userData: tmp(), kv, settings, getPolicy: () => policy, onApplied, hostname: "KT-02" });
    return { s, kv, settings };
  };

  it("chưa chọn thư mục: tắt; chọn thư mục: đồng bộ, có trạng thái và danh sách máy", async () => {
    const { s, kv } = svc();
    expect((await s.status()).enabled).toBe(false);
    await kv.set("profiles", { version: 1, profiles: [prof("p1", "Một")], defaultId: "p1" });
    const f = tmp();
    await s.setFolder(f);
    await s.syncNow();
    const st = await s.status();
    expect(st).toMatchObject({ enabled: true, folder: f, folderSource: "user", canChangeFolder: true, error: null, deviceName: "KT-02" });
    expect(st.lastSync).not.toBeNull();
    expect(st.devices.length).toBe(1);
    expect(st.devices[0].self).toBe(true);
    expect(st.itemCount).toBeGreaterThan(0);
    await s.setFolder(null);
    expect((await s.status()).enabled).toBe(false);
  });

  it("thư mục không truy cập được: báo lỗi, không ném", async () => {
    const { s } = svc();
    const f = tmp();
    await s.setFolder(f);
    await s.syncNow();
    await fsp.rm(f, { recursive: true });
    await s.syncNow();
    expect((await s.status()).error?.code).toBe("folderUnreachable");
    await expect(s.setFolder(path.join(f, "khong-co"))).rejects.toMatchObject({ code: "folderUnreachable" });
  });

  it("chính sách tắt đồng bộ / ép thư mục / cấm tự chọn", async () => {
    const off = svc(parsePolicy(JSON.stringify({ sync: { enabled: false } })));
    expect(await off.s.status()).toMatchObject({ enabled: false, disabledByPolicy: true, canChangeFolder: false });
    await expect(off.s.setFolder(tmp())).rejects.toMatchObject({ code: "policyLocked" });

    const f = tmp();
    const forced = svc(parsePolicy(JSON.stringify({ sync: { enabled: true, folder: f } })));
    expect(await forced.s.status()).toMatchObject({ enabled: true, folder: f, folderSource: "policy", canChangeFolder: false });
    await expect(forced.s.setFolder(null)).rejects.toMatchObject({ code: "policyLocked" });

    const noUser = svc(parsePolicy(JSON.stringify({ sync: { allowUserFolder: false } })));
    expect(await noUser.s.status()).toMatchObject({ enabled: false, canChangeFolder: false, disabledByPolicy: false });

    const feat = svc(parsePolicy(JSON.stringify({ features: { disabled: ["SYNC-01"] } })));
    expect((await feat.s.status()).disabledByPolicy).toBe(true);

    // Chính sách hỏng → đóng (tắt đồng bộ)
    const broken = svc(parsePolicy("{"));
    expect((await broken.s.status()).disabledByPolicy).toBe(true);
  });

  it("cài đặt bị chính sách ép không được đẩy/nhận", async () => {
    const f = tmp();
    const a = svc(parsePolicy(JSON.stringify({ settings: { autosaveRecoverySeconds: 60 } })));
    a.settings.s.autosaveRecoverySeconds = 60;
    a.settings.s.theme = "dark";
    await a.s.setFolder(f);
    await a.s.syncNow();
    const names = readdirSync(path.join(f, SYNC_DIR_NAME, "items", "settings"));
    expect(names).toContain("theme.json");
    expect(names.some((n) => n.startsWith("autosave"))).toBe(false);
  });

  it("gọi chồng gộp lại; nhận dữ liệu → báo namespace đã đổi; ghi khi áp không kích hoạt vòng lặp", async () => {
    const f = tmp();
    const a = svc();
    await a.kv.set("profiles", { version: 1, profiles: [prof("p1", "Một")], defaultId: "p1" });
    await a.s.setFolder(f);
    await a.s.syncNow();
    const changed: string[][] = [];
    const b = svc(NO_POLICY, (ns) => changed.push(ns));
    await b.s.setFolder(f);
    await Promise.all([b.s.syncNow(), b.s.syncNow(), b.s.syncNow()]);
    expect(changed).toEqual([["profiles"]]);
    expect(((await b.kv.get("profiles")) as { profiles: unknown[] }).profiles.length).toBe(1);
  });

  it("thiết bị giữ id ổn định giữa các lần khởi động", async () => {
    const ud = tmp();
    const mk = () => new SyncService({ userData: ud, kv: new MemKv(), settings: new MemSettings(), getPolicy: () => NO_POLICY });
    const id1 = (await mk().status()).deviceId;
    expect((await mk().status()).deviceId).toBe(id1);
  });
});

async function readAll(dir: string): Promise<string[]> {
  const out: string[] = [];
  for (const e of await fsp.readdir(dir, { withFileTypes: true })) {
    const p = path.join(dir, e.name);
    if (e.isDirectory()) out.push(...(await readAll(p)));
    else out.push(await fsp.readFile(p, "utf8"));
  }
  return out;
}
