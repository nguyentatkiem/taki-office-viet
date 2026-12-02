import { existsSync, mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { describe, expect, it } from "vitest";
import { FileService } from "../src/main/file-service";
import {
  collabConfigFrom,
  effectiveOpenMode,
  isLockArtifact,
  libreLockPathFor,
  LockManager,
  lockPathFor,
  officeOwnerCandidates,
  parseLibreLock,
  parseOfficeOwner,
  type CollabConfig,
} from "../src/main/locks";

const tmp = () => mkdtempSync(path.join(os.tmpdir(), "taki-lock-"));
const ON: CollabConfig = { enabled: true, staleLockMinutes: 5, enforceLocks: false };

function mgr(deviceId: string, user: string, opts: { cfg?: CollabConfig; now?: () => number } = {}) {
  return new LockManager({ deviceId, device: `MAY-${user}`, userName: () => user, config: () => opts.cfg ?? ON, now: opts.now });
}

/** Tệp chủ sở hữu Office giả lập: byte 0 độ dài + tên ANSI, offset 54 độ dài + tên UTF-16LE. */
function ownerBytes(ansi: string, unicode: string): Uint8Array {
  const b = new Uint8Array(162);
  b[0] = ansi.length;
  Buffer.from(ansi, "latin1").copy(Buffer.from(b.buffer), 1);
  b[54] = unicode.length;
  b[55] = 0;
  Buffer.from(unicode, "utf16le").copy(Buffer.from(b.buffer), 56);
  return b;
}

describe("COLLAB-01 khóa sửa", () => {
  it("ghi khóa nguyên tử, người khác thấy, chính mình không coi là khóa lạ, bỏ khóa thì xóa tệp", async () => {
    const dir = tmp();
    const f = path.join(dir, "Báo cáo quý.docx");
    writeFileSync(f, "x");
    const a = mgr("dev-a", "Nguyễn Văn A");
    const b = mgr("dev-b", "Trần B");
    expect(await a.acquire(f)).toBe(true);
    const j = JSON.parse(readFileSync(lockPathFor(f), "utf8"));
    expect(j).toMatchObject({ app: "TAKI Office", user: "Nguyễn Văn A", deviceId: "dev-a" });
    expect(await a.foreign(f)).toBeNull();
    const seen = await b.foreign(f);
    expect(seen).toMatchObject({ kind: "taki", user: "Nguyễn Văn A", device: "MAY-Nguyễn Văn A" });
    // B không ghi đè khóa còn hiệu lực của A
    expect(await b.acquire(f)).toBe(false);
    expect(JSON.parse(readFileSync(lockPathFor(f), "utf8")).deviceId).toBe("dev-a");
    // B không được xóa khóa của A
    await b.release(f);
    expect(existsSync(lockPathFor(f))).toBe(true);
    await a.release(f);
    expect(existsSync(lockPathFor(f))).toBe(false);
  });

  it("khóa quá hạn (không heartbeat) bị bỏ qua và có thể chiếm lại; khóa của chính máy sau khi tắt đột ngột không chặn", async () => {
    const dir = tmp();
    const f = path.join(dir, "a.xlsx");
    writeFileSync(f, "x");
    // Đồng hồ giả bắt đầu từ giờ thật: tuổi khóa còn tính theo mtime tệp khóa (đồng hồ máy chủ tệp).
    let t = Date.now();
    const a = mgr("dev-a", "A", { now: () => t });
    const b = mgr("dev-b", "B", { now: () => t });
    await a.acquire(f);
    t += 4 * 60_000;
    expect(await b.foreign(f)).not.toBeNull();
    t += 2 * 60_000; // > 5 phút
    expect(await b.foreign(f)).toBeNull();
    expect(await b.acquire(f)).toBe(true);
    // A heartbeat: thấy khóa đã thuộc B → thôi giữ, không ghi đè
    await a.heartbeat();
    expect(a.heldPaths()).toEqual([]);
    expect(JSON.parse(readFileSync(lockPathFor(f), "utf8")).deviceId).toBe("dev-b");
    // Máy B "khởi động lại" (cùng deviceId, đối tượng mới): khóa cũ của mình không phải khóa lạ
    const b2 = mgr("dev-b", "B", { now: () => t });
    expect(await b2.foreign(f)).toBeNull();
    expect(await b2.acquire(f)).toBe(true);
  });

  it("markSaved ghi thời điểm lưu cho người khác thấy; heartbeat giữ since", async () => {
    const dir = tmp();
    const f = path.join(dir, "s.pptx");
    writeFileSync(f, "x");
    let t = 5_000_000;
    const a = mgr("dev-a", "A", { now: () => t });
    await a.acquire(f);
    t += 1000;
    await a.markSaved(f);
    t += 60_000;
    await a.heartbeat();
    const j = JSON.parse(readFileSync(lockPathFor(f), "utf8"));
    expect(j.since).toBe(5_000_000);
    expect(j.lastSave).toBe(5_001_000);
    expect(j.heartbeat).toBe(5_061_000);
    expect((await mgr("dev-b", "B", { now: () => t }).foreign(f))?.lastSave).toBe(5_001_000);
  });

  it("chính sách tắt: không ghi, không đọc khóa", async () => {
    const dir = tmp();
    const f = path.join(dir, "p.docx");
    writeFileSync(f, "x");
    await mgr("dev-a", "A").acquire(f);
    const off = mgr("dev-b", "B", { cfg: { ...ON, enabled: false } });
    expect(await off.foreign(f)).toBeNull();
    const f2 = path.join(dir, "q.docx");
    writeFileSync(f2, "x");
    expect(await off.acquire(f2)).toBe(false);
    expect(existsSync(lockPathFor(f2))).toBe(false);
    expect(collabConfigFrom({ collab: { enabled: false } }).enabled).toBe(false);
    expect(collabConfigFrom({})).toEqual({ enabled: true, staleLockMinutes: 5, enforceLocks: false });
    expect(collabConfigFrom({ collab: { staleLockMinutes: 30, enforceLocks: true } })).toEqual({ enabled: true, staleLockMinutes: 30, enforceLocks: true });
  });

  it("thư mục không ghi được: không chặn, trả false", async () => {
    const f = path.join(tmp(), "khong-co-thu-muc", "x.docx");
    expect(await mgr("dev-a", "A").acquire(f)).toBe(false);
  });

  it("enforceLocks hạ 'Vẫn sửa' xuống chỉ đọc ở Main", () => {
    const lock = { kind: "taki" as const, user: "B" };
    expect(effectiveOpenMode("edit", lock, { ...ON, enforceLocks: true })).toBe("readOnly");
    expect(effectiveOpenMode(undefined, lock, { ...ON, enforceLocks: true })).toBe("readOnly");
    expect(effectiveOpenMode("edit", lock, ON)).toBe("edit");
    expect(effectiveOpenMode("copy", lock, { ...ON, enforceLocks: true })).toBe("copy");
    expect(effectiveOpenMode("edit", null, { ...ON, enforceLocks: true })).toBe("edit");
  });
});

describe("khóa của Microsoft Office và LibreOffice", () => {
  it("tên tệp chủ sở hữu Office theo quy tắc rút gọn của Word", () => {
    const d = "/x";
    expect(officeOwnerCandidates("/x/Document.docx")).toEqual([path.join(d, "~$Document.docx"), path.join(d, "~$cument.docx")]);
    expect(officeOwnerCandidates("/x/Reports.docx")).toEqual([path.join(d, "~$Reports.docx"), path.join(d, "~$eports.docx")]);
    expect(officeOwnerCandidates("/x/abc.docx")).toEqual([path.join(d, "~$abc.docx")]);
    expect(officeOwnerCandidates("/x/Bảng lương tháng.xlsx")).toEqual([path.join(d, "~$Bảng lương tháng.xlsx")]);
  });

  it("đọc tên người dùng: ưu tiên UTF-16 (giữ dấu), dự phòng ANSI, hỏng → null", () => {
    expect(parseOfficeOwner(ownerBytes("Nguyen Van A", "Nguyễn Văn A"))).toBe("Nguyễn Văn A");
    const ansiOnly = ownerBytes("ktoan01", "");
    ansiOnly[54] = 0;
    expect(parseOfficeOwner(ansiOnly)).toBe("ktoan01");
    expect(parseOfficeOwner(new Uint8Array(162))).toBeNull();
    expect(parseOfficeOwner(new Uint8Array([200, 1, 2]))).toBeNull();
  });

  it("phát hiện tệp chủ sở hữu Office và tệp khóa LibreOffice cạnh tài liệu", async () => {
    const dir = tmp();
    const doc = path.join(dir, "Document.docx");
    writeFileSync(doc, "x");
    writeFileSync(path.join(dir, "~$cument.docx"), ownerBytes("Le C", "Lê C"));
    expect(await mgr("dev-b", "B").foreign(doc)).toEqual({ kind: "office", user: "Lê C" });

    const sheet = path.join(dir, "so.xlsx");
    writeFileSync(sheet, "x");
    writeFileSync(libreLockPathFor(sheet), "Phạm D,MAY-KT02,phamd,02.12.2026 09:12,file:///x/so.xlsx;");
    const l = await mgr("dev-b", "B").foreign(sheet);
    expect(l).toMatchObject({ kind: "libreoffice", user: "Phạm D", device: "MAY-KT02" });
    expect(new Date(l!.since!).getHours()).toBe(9);
  });

  it("phân tích tệp khóa LibreOffice: thiếu tên thì dùng tên đăng nhập", () => {
    expect(parseLibreLock(",HOST,user1,01.01.2026 08:00,x;")).toMatchObject({ user: "user1", device: "HOST" });
    expect(parseLibreLock("")).toBeNull();
  });

  it("nhận diện tệp khóa để không hiện như tài liệu", () => {
    expect(isLockArtifact("/a/~$cument.docx")).toBe(true);
    expect(isLockArtifact("/a/.~lock.so.xlsx#")).toBe(true);
    expect(isLockArtifact("/a/.~taki-lock.a.docx.json")).toBe(true);
    expect(isLockArtifact("/a/Document.docx")).toBe(false);
  });
});

describe("FileService chỉ đọc theo khóa", () => {
  const dialogs = (target: string | null) => ({ chooseSavePath: async () => target });
  it("mở chỉ đọc: Lưu không ghi vào tệp nguồn mà chuyển sang Lưu thành", async () => {
    const dir = tmp();
    const src = path.join(dir, "a.md");
    writeFileSync(src, "# gốc");
    const other = path.join(dir, "ban-cua-toi.md");
    const fs = new FileService(dialogs(other));
    const d = await fs.open(src, { readOnly: true });
    expect(d.ref.access).toBe("read");
    const r = await fs.save({ docId: d.ref.id, mode: "save", bytes: new TextEncoder().encode("# sửa"), format: "md", suggestedName: "a.md" });
    expect(r?.path).toBe(other);
    expect(readFileSync(src, "utf8")).toBe("# gốc");
    expect(readFileSync(other, "utf8")).toBe("# sửa");
    expect(r?.ref.access).toBe("readwrite");
  });
  it("hủy Lưu thành: tệp nguồn không đổi", async () => {
    const dir = tmp();
    const src = path.join(dir, "b.md");
    writeFileSync(src, "gốc");
    const fs = new FileService(dialogs(null));
    const d = await fs.open(src, { readOnly: true });
    expect(await fs.save({ docId: d.ref.id, mode: "save", bytes: new TextEncoder().encode("x"), format: "md", suggestedName: "b.md" })).toBeNull();
    expect(readFileSync(src, "utf8")).toBe("gốc");
  });
  it("mở bản sao: tài liệu chưa đặt tên, không giữ đường dẫn nguồn", async () => {
    const dir = tmp();
    const src = path.join(dir, "c.md");
    writeFileSync(src, "nội dung");
    const fs = new FileService(dialogs(null));
    const d = await fs.openCopy(src, "c.md (bản sao)");
    expect(d.ref.path).toBeNull();
    expect(d.ref.displayName).toBe("c.md (bản sao)");
    expect(new TextDecoder().decode(d.bytes)).toBe("nội dung");
    expect(fs.findByPath(src)).toBeUndefined();
  });
});
