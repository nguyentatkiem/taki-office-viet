import { existsSync, mkdtempSync, readFileSync, utimesSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { describe, expect, it } from "vitest";
import { copyDisplayName, FileService } from "../src/main/file-service";
import { cleanLabel, loadDeviceId, LockManager, lockPathFor, parseLibreLock, parseTakiLock, type CollabConfig } from "../src/main/locks";
import { SettingsPatchSchema } from "../src/shared/schemas";
import { RecentStore } from "../src/main/stores";

const tmp = () => mkdtempSync(path.join(os.tmpdir(), "taki-lockr-"));
const ON: CollabConfig = { enabled: true, staleLockMinutes: 5, enforceLocks: false };
const mgr = (deviceId: string, user: string | (() => Promise<string>), now?: () => number, cfg: CollabConfig = ON) =>
  new LockManager({ deviceId, device: `MAY-${deviceId}`, userName: typeof user === "string" ? () => user : user, config: () => cfg, now });
const lockOf = (f: string) => JSON.parse(readFileSync(lockPathFor(f), "utf8"));
const writeLock = (f: string, o: Record<string, unknown>) =>
  writeFileSync(lockPathFor(f), JSON.stringify({ app: "TAKI Office", v: 1, user: "X", device: "M", deviceId: "dev-x", since: 0, heartbeat: 0, ...o }));

describe("COLLAB-01 sửa lỗi rà soát", () => {
  it("heartbeat chậm chen với release: khóa không sống lại sau khi đóng tài liệu", async () => {
    const dir = tmp();
    const f = path.join(dir, "a.docx");
    writeFileSync(f, "x");
    let slow = false;
    const a = mgr("dev-a", async () => {
      if (slow) await new Promise((r) => setTimeout(r, 50));
      return "A";
    });
    expect(await a.acquire(f)).toBe(true);
    slow = true;
    const hb = a.heartbeat();
    await new Promise((r) => setTimeout(r, 5));
    await a.release(f);
    await hb;
    expect(existsSync(lockPathFor(f))).toBe(false);
    expect(a.heldPaths()).toEqual([]);
    // markSaved đang chạy rồi release ngay sau: cũng không để lại khóa
    expect(await a.acquire(f)).toBe(true);
    const ms = a.markSaved(f);
    const rel = a.release(f);
    await Promise.all([ms, rel]);
    expect(existsSync(lockPathFor(f))).toBe(false);
  });

  it("heartbeat ở tương lai xa không chặn vĩnh viễn; tuổi khóa tính theo mtime", async () => {
    const dir = tmp();
    const f = path.join(dir, "a.xlsx");
    writeFileSync(f, "x");
    const now = Date.now();
    writeLock(f, { heartbeat: 1e15 });
    const old = (now - 10 * 60_000) / 1000;
    utimesSync(lockPathFor(f), old, old);
    const b = mgr("dev-b", "B", () => now);
    expect(await b.foreign(f)).toBeNull();
    expect(await b.acquire(f)).toBe(true);
    expect(lockOf(f).deviceId).toBe("dev-b");
  });

  it("máy ghi khóa chậm đồng hồ 6 phút: khóa vẫn còn hiệu lực nhờ mtime, không bị chiếm", async () => {
    const dir = tmp();
    const f = path.join(dir, "a.pptx");
    writeFileSync(f, "x");
    const a = mgr("dev-a", "A", () => Date.now() - 6 * 60_000);
    expect(await a.acquire(f)).toBe(true);
    const b = mgr("dev-b", "B");
    expect((await b.foreign(f))?.user).toBe("A");
    expect(await b.acquire(f)).toBe(false);
    expect(lockOf(f).deviceId).toBe("dev-a");
  });

  it("heartbeat đổi giữa hai lần quan sát → còn sống dù mtime/heartbeat có vẻ cũ", async () => {
    const dir = tmp();
    const f = path.join(dir, "b.md");
    writeFileSync(f, "x");
    let t = Date.now() + 60 * 60_000; // đồng hồ máy B chạy nhanh 1 giờ
    const b = mgr("dev-b", "B", () => t);
    writeLock(f, { heartbeat: Date.now() });
    expect(await b.foreign(f)).toBeNull(); // nhìn từ B: cũ
    writeLock(f, { heartbeat: Date.now() + 1 });
    t += 1000;
    expect((await b.foreign(f))?.user).toBe("X"); // heartbeat vừa đổi → người kia còn đang mở
  });

  it("hai máy giành khóa cùng lúc: chỉ một máy giữ", async () => {
    for (let i = 0; i < 5; i++) {
      const dir = tmp();
      const f = path.join(dir, "c.docx");
      writeFileSync(f, "x");
      const a = mgr("dev-a", "A");
      const b = mgr("dev-b", "B");
      const [ra, rb] = await Promise.all([a.acquire(f), b.acquire(f)]);
      expect([ra, rb].filter(Boolean).length).toBe(1);
      expect(lockOf(f).deviceId).toBe(ra ? "dev-a" : "dev-b");
    }
  });

  it("làm sạch tên trong khóa: ký tự điều khiển, định hướng RLO, xuống dòng", () => {
    const l = parseTakiLock(JSON.stringify({ app: "TAKI Office", deviceId: "d", heartbeat: 1, user: "Admin‮gnp.\n\u0000<b>x", device: "M⁦Á\u0007Y" }));
    expect(l?.user).toBe("Admin gnp. <b>x");
    expect(l?.device).toBe("M Á Y");
    expect(cleanLabel("  a\r\n\tb  ")).toBe("a b");
    expect(parseTakiLock(JSON.stringify({ app: "TAKI Office", deviceId: "d", heartbeat: 1, user: "‮" }))?.user).toBe("Người dùng khác");
    const p = SettingsPatchSchema.parse({ displayName: "Trần\nB‮" });
    expect(p.displayName).toBe("Trần B");
  });

  it("LibreOffice: dấu phẩy được thoát trong tên", () => {
    const l = parseLibreLock("Nguyễn\\, Văn A,HOST\\;1,nva,02.12.2026 09:15,file:///x;");
    expect(l?.user).toBe("Nguyễn, Văn A");
    expect(l?.device).toBe("HOST;1");
    expect(l?.since).toBe(new Date(2026, 11, 2, 9, 15).getTime());
  });

  it("mã máy gắn tên máy: hồ sơ roaming dùng chung trên hai máy cho hai mã khác nhau, ổn định trên mỗi máy", () => {
    const ud = tmp();
    const m1 = loadDeviceId(ud, "MAY-1");
    const m2 = loadDeviceId(ud, "MAY-2");
    expect(m1).not.toBe(m2);
    expect(loadDeviceId(ud, "MAY-1")).toBe(m1);
    expect(m1.split(".")[0]).toBe(m2.split(".")[0]);
    // không ghi được (đường dẫn là tệp) → vẫn ổn định giữa các lần gọi
    const bad = path.join(tmp(), "khong-phai-thu-muc");
    writeFileSync(bad, "x");
    expect(loadDeviceId(bad, "H")).toBe(loadDeviceId(bad, "H"));
  });

  it("bản chỉ đọc/bản sao không Lưu thành đè lên tệp đang bị khóa; tên bản sao đúng đuôi", async () => {
    const dir = tmp();
    const f = path.join(dir, "Báo giá.md");
    writeFileSync(f, "goc");
    const a = mgr("dev-a", "A");
    await a.acquire(f);
    const b = mgr("dev-b", "B");
    let target = f;
    const fsB = new FileService(
      { chooseSavePath: async () => target },
      undefined,
      async (t, info) => {
        const lock = await b.foreign(t);
        if (lock && !(info.mode === "save" && info.ontoSource && !info.readOnly)) throw Object.assign(new Error("FILE_LOCKED"), { code: "FILE_LOCKED" });
      },
    );
    const doc = await fsB.open(f, { readOnly: true });
    await expect(fsB.save({ docId: doc.ref.id, mode: "save", bytes: new TextEncoder().encode("B ghi"), format: "md", suggestedName: "x.md" })).rejects.toThrow(/FILE_LOCKED/);
    expect(readFileSync(f, "utf8")).toBe("goc");
    // Lưu bản sao lên tệp bị khóa cũng bị từ chối
    await expect(fsB.save({ docId: doc.ref.id, mode: "saveCopy", bytes: new TextEncoder().encode("B"), format: "md", suggestedName: "x.md" })).rejects.toThrow(/FILE_LOCKED/);
    // Sang tên khác thì được
    target = path.join(dir, "khac.md");
    const r = await fsB.save({ docId: doc.ref.id, mode: "save", bytes: new TextEncoder().encode("B ghi"), format: "md", suggestedName: "x.md" });
    expect(r?.path).toBe(target);
    expect(copyDisplayName(f)).toBe("Báo giá (bản sao).md");
    expect(copyDisplayName("/x/README")).toBe("README (bản sao)");
  });

  it("Gần đây không nhận/không hiện tệp khóa", async () => {
    const dir = tmp();
    const rs = new RecentStore(dir);
    const lockish = path.join(dir, "~$bao-gia.docx");
    writeFileSync(lockish, "x");
    await rs.add(lockish);
    await rs.add(path.join(dir, "that.docx"));
    const names = (await rs.list()).map((e) => path.basename(e.path));
    expect(names).toEqual(["that.docx"]);
  });
});
