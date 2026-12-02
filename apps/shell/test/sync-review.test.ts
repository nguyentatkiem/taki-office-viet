import { mkdtempSync, promises as fsp, readdirSync, rmSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { describe, expect, it } from "vitest";
import { DEFAULT_SETTINGS, NO_POLICY, type UserSettings } from "@taki/core";
import { emptyState, encodeId, listConflicts, nodeSyncFs, SYNC_DIR_NAME, syncOnce, TOMBSTONE_TTL_MS, type SyncAdapter, type SyncFs, type SyncState } from "../src/main/sync/engine";
import { catalogsAdapter, defaultAdapters, profilesAdapter, sanitizeProfile } from "../src/main/sync/adapters";
import { SyncService } from "../src/main/sync";
import { KvStore } from "../src/main/stores";

/** Hồi quy các lỗi rà soát SYNC-01 (vòng tự kiểm tra P2). */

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
const tmp = () => mkdtempSync(path.join(os.tmpdir(), "taki-syncr-"));
const prof = (id: string, name: string, t = 1) => ({ id, version: 1, name, taxCode: "0100000000", address: "Số 1 Phố Hư Cấu", phone: "", email: "", signer: "", signerTitle: "", color: "#1A5FD6", logo: null, updatedAt: t });
const DAY = 24 * 3600 * 1000;

class Device {
  kv = new MemKv();
  settings = new MemSettings();
  state: SyncState = emptyState();
  /** Lần sửa cục bộ gần nhất theo namespace (như SyncService ghi lại trong markDirty). */
  dirty: Record<string, { time: number; seq: number }> = {};
  wrap?: (ads: SyncAdapter[]) => SyncAdapter[];
  constructor(public id: string, public folder: string, public clock = 1_000_000_000_000, public fs: SyncFs = nodeSyncFs) {}
  async sync() {
    const ads = defaultAdapters(this.kv, this.settings);
    const dirty = this.dirty;
    const { state, report } = await syncOnce(
      { folder: this.folder, deviceId: this.id, deviceName: this.id, adapters: this.wrap ? this.wrap(ads) : ads, fs: this.fs, now: () => this.clock, localChange: (ns) => dirty[ns] },
      this.state,
    );
    this.state = state;
    this.dirty = {};
    this.clock += 1000;
    return report;
  }
  /** Người dùng sửa: ghi dữ liệu + ghi lại thời điểm/seq lúc sửa. */
  async edit(ns: string, v: unknown) {
    await this.kv.set(ns, v);
    this.dirty[ns] = { time: this.clock, seq: this.state.maxSeq + 1 };
  }
  async profiles() {
    return ((await this.kv.get("profiles")) as { profiles: { id: string; name: string }[]; defaultId: string | null } | null) ?? { profiles: [], defaultId: null };
  }
}
const itemsDir = (f: string, ns: string) => path.join(f, SYNC_DIR_NAME, "items", encodeId(ns));

describe("SYNC-01 · hồi quy rà soát", () => {
  it("tệp tên băm (khóa dài) đang tải dở: không bị máy khác ghi đè bằng bản cũ", async () => {
    const f = tmp();
    const a = new Device("a", f);
    const b = new Device("b", f);
    const key = "Mã đơn hàng|Ngày|Số tiền|".repeat(8); // > 100 ký tự mã hóa → tên "h-…"
    await a.edit("recon.mappings", { [key]: { v: 1 } });
    await a.sync();
    await b.sync();
    expect(await b.kv.get("recon.mappings")).toEqual({ [key]: { v: 1 } });
    await a.edit("recon.mappings", { [key]: { v: 2 } });
    await a.sync();
    const file = path.join(itemsDir(f, "recon.mappings"), `${encodeId(key)}.json`);
    expect(path.basename(file).startsWith("h-")).toBe(true);
    const full = await fsp.readFile(file, "utf8");
    writeFileSync(file, full.slice(0, 15));
    await b.sync();
    expect(await fsp.readFile(file, "utf8")).toBe(full.slice(0, 15)); // B không ghi lại bản v1
    writeFileSync(file, full);
    await b.sync();
    expect(await b.kv.get("recon.mappings")).toEqual({ [key]: { v: 2 } });
    await a.sync();
    expect(await a.kv.get("recon.mappings")).toEqual({ [key]: { v: 2 } });
  });

  it("tệp quá lớn hoặc stat lỗi cũng chặn id đó (không coi là 'đã mất')", async () => {
    const f = tmp();
    const a = new Device("a", f);
    await a.edit("profiles", { version: 1, profiles: [prof("p1", "Một")], defaultId: "p1" });
    await a.sync();
    const file = path.join(itemsDir(f, "profiles"), "p1.json");
    const before = await fsp.readFile(file, "utf8");
    let statFails = true;
    const b = new Device("b", f, 1_000_000_000_000, { ...nodeSyncFs, size: async (p) => (statFails && p === file ? null : nodeSyncFs.size(p)) });
    b.state = structuredClone(a.state); // B đã có cơ sở p1 như A
    await b.kv.set("profiles", structuredClone(await a.kv.get("profiles")));
    const r = await b.sync();
    expect(r.skipped.some((s) => s.reason === "unreadable")).toBe(true);
    expect(await fsp.readFile(file, "utf8")).toBe(before);
    statFails = false;
    writeFileSync(file, before.replace('"data"', `"pad":"${"x".repeat(1024 * 1024)}","data"`));
    const r2 = await b.sync();
    expect(r2.skipped.some((s) => s.reason === "tooLarge")).toBe(true);
    expect((await fsp.readFile(file, "utf8")).length).toBeGreaterThan(1024 * 1024);
  });

  it("máy xóa có đồng hồ chậm 91 ngày: tombstone không bị thu gom sớm, mục không hồi sinh", async () => {
    const f = tmp();
    const now = 1_800_000_000_000;
    const a = new Device("a", f, now - 91 * DAY);
    const b = new Device("b", f, now);
    const c = new Device("c", f, now);
    await a.edit("profiles", { version: 1, profiles: [prof("p1", "Một"), prof("p2", "Hai")], defaultId: "p2" });
    await a.sync();
    await b.sync();
    await c.sync();
    await a.edit("profiles", { version: 1, profiles: [prof("p2", "Hai")], defaultId: "p2" });
    await a.sync();
    await b.sync();
    b.clock += 5 * 60 * 1000;
    const r = await b.sync();
    expect(r.gcRemoved).toBe(0);
    await c.sync();
    await a.sync();
    await b.sync();
    for (const d of [a, b, c]) expect((await d.profiles()).profiles.map((p) => p.id)).toEqual(["p2"]);
    // Sau 90 ngày tính từ lúc B thấy tombstone thì mới thu gom; B không tự khôi phục mục.
    b.clock += TOMBSTONE_TTL_MS + 1;
    expect((await b.sync()).gcRemoved).toBe(1);
    expect(readdirSync(itemsDir(f, "profiles"))).not.toContain("p1.json");
    await b.sync();
    expect(readdirSync(itemsDir(f, "profiles"))).not.toContain("p1.json");
  });

  it("người dùng sửa giữa lượt (sau read, trước apply): không bị đè; lượt sau xử lý như xung đột, không mất bản nào", async () => {
    const f = tmp();
    const a = new Device("a", f);
    const b = new Device("b", f);
    await a.edit("profiles", { version: 1, profiles: [prof("p1", "Gốc")], defaultId: "p1" });
    await a.sync();
    await b.sync();
    await a.edit("profiles", { version: 1, profiles: [prof("p1", "A sửa")], defaultId: "p1" });
    await a.sync();
    // B: ngay trước khi áp, người dùng lưu p1.
    b.wrap = (ads) =>
      ads.map((ad) =>
        ad.ns !== "profiles"
          ? ad
          : {
              ...ad,
              apply: async (c) => {
                await b.edit("profiles", { version: 1, profiles: [prof("p1", "B sửa giữa lượt")], defaultId: "p1" });
                return ad.apply(c);
              },
            },
      );
    const r = await b.sync();
    b.wrap = undefined;
    expect(r.retry).toBe(true);
    expect((await b.profiles()).profiles[0].name).toBe("B sửa giữa lượt");
    const r2 = await b.sync();
    expect(r2.conflicts.length).toBe(1);
    await a.sync();
    const names = [(await a.profiles()).profiles[0].name, (await b.profiles()).profiles[0].name];
    expect(names[0]).toBe(names[1]);
    const lost = names[0] === "A sửa" ? "B sửa giữa lượt" : "A sửa";
    const conflicts = await listConflicts(f);
    const texts = await Promise.all(conflicts.map((c) => fsp.readFile(c.file, "utf8")));
    expect(texts.some((t) => t.includes(lost))).toBe(true);
  });

  it("KvStore.update giữ khóa qua đọc-ghi: một set đồng thời không chen giữa; adapter dùng update", async () => {
    const kv = new KvStore(tmp());
    await kv.set("profiles", { version: 1, profiles: [prof("p1", "Một")], defaultId: "p1" });
    let userSet: Promise<void> | null = null;
    const order: string[] = [];
    const ad = profilesAdapter({
      get: (ns) => kv.get(ns),
      set: (ns, v) => kv.set(ns, v),
      update: (ns, fn) =>
        kv.update(ns, (cur) => {
          // Người dùng thêm p3 đúng lúc đang áp (sau khi đã đọc)
          userSet ??= kv.set("profiles", { version: 1, profiles: [prof("p1", "Một"), prof("p3", "Ba")], defaultId: "p1" }).then(() => void order.push("user"));
          order.push("sync-read");
          return fn(cur);
        }),
    });
    await ad.apply([{ id: "p2", data: prof("p2", "Hai") }]);
    order.push("sync-done");
    await userSet;
    expect(order).toEqual(["sync-read", "sync-done", "user"]);
    // Ghi của người dùng chạy SAU (không bị lượt đồng bộ đè mất): p3 còn.
    expect(((await kv.get("profiles")) as { profiles: { id: string }[] }).profiles.map((p) => p.id)).toContain("p3");
  });

  it("revision lấy theo lúc sửa: bản sửa sau thắng dù máy đó đồng bộ trước", async () => {
    const f = tmp();
    const a = new Device("a", f, 2_000_000_000_000);
    const b = new Device("b", f, 2_000_000_000_000);
    await a.edit("profiles", { version: 1, profiles: [prof("p1", "Gốc")], defaultId: "p1" });
    await a.sync();
    await b.sync();
    await b.edit("profiles", { version: 1, profiles: [prof("p1", "B sửa sớm")], defaultId: "p1" });
    a.clock += 10_000_000;
    await a.edit("profiles", { version: 1, profiles: [prof("p1", "A sửa muộn")], defaultId: "p1" });
    await a.sync(); // A đồng bộ trước
    b.clock += 20_000_000;
    const r = await b.sync(); // B đồng bộ sau nhưng sửa sớm hơn → thua
    expect(r.conflicts).toEqual([{ ns: "profiles", id: "p1", winner: "remote" }]);
    expect((await b.profiles()).profiles[0].name).toBe("A sửa muộn");
  });

  it("defaultId trỏ tới hồ sơ chưa về: giữ nguyên, không tự đổi và không đẩy ngược", async () => {
    const f = tmp();
    const a = new Device("a", f);
    const b = new Device("b", f);
    await a.edit("profiles", { version: 1, profiles: [prof("p1", "Một")], defaultId: "p1" });
    await a.sync();
    await b.sync();
    await a.edit("profiles", { version: 1, profiles: [prof("p1", "Một"), prof("p3", "Ba", 9)], defaultId: "p3" });
    await a.sync();
    const p3 = path.join(itemsDir(f, "profiles"), "p3.json");
    const full = await fsp.readFile(p3, "utf8");
    writeFileSync(p3, full.slice(0, 10));
    await b.sync();
    expect((await b.profiles()).defaultId).toBe("p3");
    const r = await b.sync();
    expect(r.pushed).toBe(0);
    writeFileSync(p3, full);
    await b.sync();
    await a.sync();
    expect((await a.profiles()).defaultId).toBe("p3");
    expect((await b.profiles()).profiles.map((p) => p.id)).toEqual(["p1", "p3"]);
  });

  it("seq quá lớn (1e300) bị coi là mục không hợp lệ, không phá thứ tự", async () => {
    const f = tmp();
    const a = new Device("a", f);
    await a.edit("profiles", { version: 1, profiles: [prof("p1", "Một")], defaultId: "p1" });
    await a.sync();
    writeFileSync(path.join(itemsDir(f, "profiles"), "px.json"), JSON.stringify({ ns: "profiles", id: "px", rev: { time: 1, device: "x", seq: 1e300 }, data: prof("px", "Giả") }));
    const r = await a.sync();
    expect(r.skipped.find((s) => s.file.endsWith("px.json"))?.reason).toBe("invalidItem");
    expect(a.state.maxSeq).toBeLessThan(1000);
  });

  it("thư mục bị thay bằng thư mục đồng bộ khác cùng đường dẫn: nhận ra, xử lý như nối lần đầu (giữ bản cục bộ trong conflicts/)", async () => {
    const f = tmp();
    const a = new Device("a", f);
    await a.edit("profiles", { version: 1, profiles: [prof("p1", "Bản của A")], defaultId: "p1" });
    await a.sync();
    // Liên kết lại ứng dụng đám mây: thư mục cùng đường dẫn nhưng là của bộ dữ liệu khác.
    const other = tmp();
    const z = new Device("z", other);
    await z.edit("profiles", { version: 1, profiles: [prof("p1", "Bản thư mục khác")], defaultId: "p1" });
    await z.sync();
    rmSync(path.join(f, SYNC_DIR_NAME), { recursive: true });
    await fsp.cp(path.join(other, SYNC_DIR_NAME), path.join(f, SYNC_DIR_NAME), { recursive: true });
    const r = await a.sync();
    expect(r.folderReplaced).toBe(true);
    expect((await a.profiles()).profiles[0].name).toBe("Bản thư mục khác");
    const texts = await Promise.all((await listConflicts(f)).map((c) => fsp.readFile(c.file, "utf8")));
    expect(texts.some((t) => t.includes("Bản của A"))).toBe(true);
  });

  it("danh mục mẫu: mỗi URL một mục — hai máy cùng thêm danh mục khác nhau đều giữ cả hai; mục cũ 'all' được gộp", async () => {
    const f = tmp();
    const a = new Device("a", f);
    const b = new Device("b", f);
    const cat = (url: string, name: string) => ({ url, name, addedAt: 1 });
    await a.sync();
    await b.sync();
    await a.edit("template-catalogs", { v: 1, catalogs: [cat("https://mau.vd.example/a/catalog.json", "A")] });
    await b.edit("template-catalogs", { v: 1, catalogs: [cat("https://mau.vd.example/b/catalog.json", "B")] });
    await a.sync();
    await b.sync();
    await a.sync();
    for (const d of [a, b]) expect(((await d.kv.get("template-catalogs")) as { catalogs: { name: string }[] }).catalogs.map((c) => c.name).sort()).toEqual(["A", "B"]);
    // Thư mục có mục "all" của bản cũ
    const c = new Device("c", f);
    writeFileSync(path.join(itemsDir(f, "template-catalogs"), "all.json"), JSON.stringify({ ns: "template-catalogs", id: "all", rev: { time: 1, device: "old", seq: 1 }, data: { v: 1, catalogs: [cat("https://mau.vd.example/cu/catalog.json", "Cũ"), { url: "javascript:alert(1)", name: "x" }] } }));
    await c.sync();
    const names = ((await c.kv.get("template-catalogs")) as { catalogs: { name: string }[] }).catalogs.map((x) => x.name).sort();
    expect(names).toEqual(["A", "B", "Cũ"]);
    // Danh mục không hợp lệ từ thư mục bị loại
    const ad = catalogsAdapter(new MemKv());
    expect(await ad.apply([{ id: "http://x y", data: { url: "http://x y", name: "x" } }])).toEqual({ deferred: [], rejected: ["http://x y"] });
  });

  it("format.json không đọc được vì lỗi khác 'không tồn tại' (EACCES…): báo lỗi, không ghi đè", async () => {
    const f = tmp();
    const a = new Device("a", f);
    await a.sync();
    const fmt = path.join(f, SYNC_DIR_NAME, "format.json");
    const before = await fsp.readFile(fmt, "utf8");
    const b = new Device("b", f, 1_000_000_000_000, {
      ...nodeSyncFs,
      readFile: async (p) => {
        if (p === fmt) throw Object.assign(new Error("EACCES"), { code: "EACCES" });
        return nodeSyncFs.readFile(p);
      },
    });
    await expect(b.sync()).rejects.toThrow("EACCES");
    expect(await fsp.readFile(fmt, "utf8")).toBe(before);
  });

  it("hồ sơ từ thư mục là dữ liệu không tin cậy: thiếu tên → loại; trường sai kiểu → bỏ", async () => {
    expect(sanitizeProfile("p", { name: "" })).toBeNull();
    expect(sanitizeProfile("p", "x")).toBeNull();
    const s = sanitizeProfile("p", { id: "khac", name: "Tên", logo: "javascript:x", color: "red", updatedAt: "x", extra: 1 })!;
    expect(s).toMatchObject({ id: "p", name: "Tên", logo: null, color: "#1A5FD6", updatedAt: 0 });
    expect("extra" in s).toBe(false);
    const f = tmp();
    const a = new Device("a", f);
    await a.edit("profiles", { version: 1, profiles: [prof("p1", "Một")], defaultId: "p1" });
    await a.sync();
    writeFileSync(path.join(itemsDir(f, "profiles"), "bad.json"), JSON.stringify({ ns: "profiles", id: "bad", rev: { time: 1, device: "x", seq: 1 }, data: { name: 5 } }));
    const b = new Device("b", f);
    const r = await b.sync();
    expect(r.skipped.find((x) => x.reason === "invalidData")).toBeTruthy();
    expect((await b.profiles()).profiles.map((p) => p.id)).toEqual(["p1"]);
  });

  it("chính sách khóa hồ sơ: không có adapter hồ sơ", () => {
    expect(defaultAdapters(new MemKv(), new MemSettings(), undefined, { profiles: false }).map((a) => a.ns)).not.toContain("profiles");
  });
});

describe("SYNC-01 · dịch vụ: định danh máy, lần ghi của chính bộ đồng bộ", () => {
  it("sync-state.json hỏng: giữ deviceId (sync-device.json) và thư mục", async () => {
    const ud = tmp();
    const f = tmp();
    const mk = () => new SyncService({ userData: ud, kv: new MemKv(), settings: new MemSettings(), getPolicy: () => NO_POLICY });
    const s1 = mk();
    await s1.setFolder(f);
    await s1.syncNow();
    const id = (await s1.status()).deviceId;
    writeFileSync(path.join(ud, "sync-state.json"), "{ hỏng");
    const st = await mk().status();
    expect(st.deviceId).toBe(id);
    expect(st.folder).toBe(f);
    // Bản cũ chỉ có sync-state.json: lấy deviceId từ đó.
    const ud2 = tmp();
    writeFileSync(path.join(ud2, "sync-state.json"), JSON.stringify({ version: 1, deviceId: "11111111-2222-3333-4444-555555555555", folder: null, lastSync: null, state: emptyState() }));
    expect((await new SyncService({ userData: ud2, kv: new MemKv(), settings: new MemSettings(), getPolicy: () => NO_POLICY }).status()).deviceId).toBe("11111111-2222-3333-4444-555555555555");
  });

  it("ghi khi áp dữ liệu kéo về không đánh dấu 'cần đồng bộ', nhưng lần ghi của người dùng ngay sau vẫn được đánh dấu", async () => {
    const f = tmp();
    const mkKv = (ud: string) => new KvStore(path.join(ud, "kv"));
    const udA = tmp();
    const kvA = mkKv(udA);
    const a = new SyncService({ userData: udA, kv: kvA, settings: new MemSettings(), getPolicy: () => NO_POLICY });
    await kvA.set("profiles", { version: 1, profiles: [prof("p1", "Một")], defaultId: "p1" });
    await a.setFolder(f);
    await a.syncNow();
    const udB = tmp();
    const kvB = mkKv(udB);
    const b = new SyncService({ userData: udB, kv: kvB, settings: new MemSettings(), getPolicy: () => NO_POLICY });
    const marks: string[] = [];
    kvB.onChange = (ns) => {
      const before = (b as unknown as { debounce: unknown }).debounce;
      b.markDirty(ns);
      if ((b as unknown as { debounce: unknown }).debounce !== before) marks.push(ns);
    };
    await b.setFolder(f);
    await b.syncNow();
    expect(((await kvB.get("profiles")) as { profiles: unknown[] }).profiles.length).toBe(1);
    expect(marks).toEqual([]); // lần ghi của bộ đồng bộ
    await kvB.set("profiles", { version: 1, profiles: [prof("p1", "Một"), prof("p2", "Hai")], defaultId: "p1" });
    expect(marks).toEqual(["profiles"]); // lần ghi của người dùng
    b.stop();
  });
});
