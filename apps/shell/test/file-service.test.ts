import { mkdtempSync, promises as fsp, readFileSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import JSZip from "jszip";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { TakiError } from "@taki/core";
import { FileService } from "../src/main/file-service";
import { atomicWrite, sha256 } from "../src/main/fs-utils";
import { migrateSettings, RecentStore, RecoveryStore, SettingsStore } from "../src/main/stores";

let dir: string;
let nextSavePath: string | null = null;
const svc = () => new FileService({ chooseSavePath: async () => nextSavePath });

async function docx(text = "Xin chào") {
  const z = new JSZip();
  z.file("[Content_Types].xml", "<Types/>");
  z.file("word/document.xml", `<w:document><w:t>${text}</w:t></w:document>`);
  return z.generateAsync({ type: "uint8array" });
}

beforeEach(() => {
  dir = mkdtempSync(path.join(os.tmpdir(), "taki-fs-"));
  nextSavePath = null;
});
afterEach(async () => {
  await fsp.rm(dir, { recursive: true, force: true });
});

describe("FileService", () => {
  it("mở tệp tên tiếng Việt có dấu cách, không sinh duplicate", async () => {
    const p = path.join(dir, "Báo giá Phương Nam.docx");
    writeFileSync(p, await docx());
    const s = svc();
    const a = await s.open(p);
    const b = await s.open(p);
    expect(a.ref.id).toBe(b.ref.id);
    expect(a.ref.displayName).toBe("Báo giá Phương Nam.docx");
    expect(s.list()).toHaveLength(1);
  });

  it("từ chối tệp ZIP đổi tên thành DOCX", async () => {
    const z = new JSZip();
    z.file("a.txt", "x");
    const p = path.join(dir, "gia.docx");
    writeFileSync(p, await z.generateAsync({ type: "uint8array" }));
    await expect(svc().open(p)).rejects.toMatchObject({ code: "INVALID_FILE", detail: "sniff.plainZip" });
  });

  it("Lưu bản sao giữ reference cũ, Lưu thành đổi reference (CORE-05/FLOW-01)", async () => {
    const p = path.join(dir, "goc.docx");
    const orig = await docx("gốc");
    writeFileSync(p, orig);
    const s = svc();
    const d = await s.open(p);
    nextSavePath = path.join(dir, "goc-da-sua.docx");
    const copy = await s.save({ docId: d.ref.id, mode: "saveCopy", bytes: await docx("sửa"), format: "docx", suggestedName: "x" });
    expect(copy?.path).toBe(nextSavePath);
    expect(s.get(d.ref.id)?.path).toBe(p);
    expect(sha256(readFileSync(p))).toBe(sha256(orig));
    nextSavePath = path.join(dir, "moi.docx");
    await s.save({ docId: d.ref.id, mode: "saveAs", bytes: await docx("mới"), format: "docx", suggestedName: "x" });
    expect(s.get(d.ref.id)?.path).toBe(nextSavePath);
  });

  it("phát hiện sửa ngoài và không tự ghi đè (CORE-07)", async () => {
    const p = path.join(dir, "a.md");
    writeFileSync(p, "# A");
    const s = svc();
    const d = await s.open(p);
    await new Promise((r) => setTimeout(r, 20));
    writeFileSync(p, "# Sửa bởi chương trình khác, dài hơn");
    const err = await s.save({ docId: d.ref.id, mode: "save", bytes: new TextEncoder().encode("# B"), format: "md", suggestedName: "a.md" }).catch((e) => e);
    expect(err).toBeInstanceOf(TakiError);
    expect(err.code).toBe("FILE_CHANGED");
    expect(readFileSync(p, "utf8")).toContain("chương trình khác");
    await s.save({ docId: d.ref.id, mode: "save", bytes: new TextEncoder().encode("# B"), format: "md", suggestedName: "a.md", force: true });
    expect(readFileSync(p, "utf8")).toBe("# B");
  });

  it("tệp chưa đặt tên → Save As; hủy dialog trả null", async () => {
    const s = svc();
    const ref = s.registerUntitled("md", "Ghi chú mới");
    expect(await s.save({ docId: ref.id, mode: "save", bytes: new Uint8Array([35]), format: "md", suggestedName: "x.md" })).toBeNull();
    nextSavePath = path.join(dir, "ghi chú.md");
    const r = await s.save({ docId: ref.id, mode: "save", bytes: new Uint8Array([35]), format: "md", suggestedName: "x.md" });
    expect(r?.ref.path).toBe(nextSavePath);
  });

  it("CSV lưu thành XLSX buộc Save As (đổi định dạng)", async () => {
    const p = path.join(dir, "don-hang.csv");
    writeFileSync(p, "a;b\n1;2\n");
    const s = svc();
    const d = await s.open(p);
    nextSavePath = null;
    expect(await s.save({ docId: d.ref.id, mode: "save", bytes: new Uint8Array([1]), format: "xlsx", suggestedName: "don-hang.xlsx" })).toBeNull();
    expect(readFileSync(p, "utf8")).toBe("a;b\n1;2\n");
  });

  it("không cho Lưu thành đè tệp đang mở ở tab khác", async () => {
    const a = path.join(dir, "a.md");
    const b = path.join(dir, "b.md");
    writeFileSync(a, "a");
    writeFileSync(b, "b");
    const s = svc();
    const da = await s.open(a);
    await s.open(b);
    nextSavePath = b;
    await expect(s.save({ docId: da.ref.id, mode: "saveAs", bytes: new Uint8Array([1]), format: "md", suggestedName: "x" })).rejects.toMatchObject({ code: "FILE_LOCKED" });
    expect(readFileSync(b, "utf8")).toBe("b");
  });
});

describe("atomicWrite", () => {
  it("lỗi giữa chừng giữ nguyên tệp đích và dọn tệp tạm", async () => {
    const p = path.join(dir, "x.txt");
    writeFileSync(p, "cũ");
    const roDir = path.join(dir, "ro");
    await fsp.mkdir(roDir);
    const q = path.join(roDir, "y.txt");
    writeFileSync(q, "cũ");
    await fsp.chmod(roDir, 0o500);
    if (process.getuid?.() !== 0) {
      await expect(atomicWrite(q, new TextEncoder().encode("mới"))).rejects.toMatchObject({ code: "PERMISSION_DENIED" });
      expect(readFileSync(q, "utf8")).toBe("cũ");
    }
    await fsp.chmod(roDir, 0o700);
    await atomicWrite(p, new TextEncoder().encode("mới"));
    expect(readFileSync(p, "utf8")).toBe("mới");
    expect((await fsp.readdir(dir)).filter((n) => n.endsWith(".tmp"))).toEqual([]);
  });
});

describe("stores", () => {
  it("recovery: ghi, đọc kiểm checksum, xóa", async () => {
    const r = new RecoveryStore(path.join(dir, "rec"));
    await r.write({ docId: "abc-1", revision: 3, format: "md", displayName: "Ghi chú", sourcePath: null, sourceFingerprint: null }, new TextEncoder().encode("# nháp"));
    const list = await r.list();
    expect(list[0].revision).toBe(3);
    const got = await r.read("abc-1");
    expect(new TextDecoder().decode(got.bytes)).toBe("# nháp");
    writeFileSync(path.join(dir, "rec", "abc-1.bin"), "hỏng");
    await expect(r.read("abc-1")).rejects.toMatchObject({ code: "INVALID_FILE" });
    await r.discard("abc-1");
    expect(await r.list()).toEqual([]);
    await expect(r.write({ docId: "../x", revision: 1, format: "md", displayName: "", sourcePath: null, sourceFingerprint: null }, new Uint8Array())).rejects.toBeTruthy();
  });

  it("recent: ghim ưu tiên, bỏ khỏi danh sách không xóa tệp, đánh dấu tệp mất", async () => {
    const st = new RecentStore(dir);
    const a = path.join(dir, "a.docx");
    const b = path.join(dir, "b.xlsx");
    writeFileSync(a, "x");
    await st.add(a);
    await st.add(b);
    await st.pin(a, true);
    const l = await st.list();
    expect(l[0].path).toBe(a);
    expect(l.find((e) => e.path === b)?.missing).toBe(true);
    await st.remove(a);
    expect(readFileSync(a, "utf8")).toBe("x");
  });

  it("settings migration giữ lựa chọn cũ", async () => {
    expect(migrateSettings({ language: "en", theme: "dark" })).toMatchObject({ locale: "en", theme: "dark", schemaVersion: 1 });
    const s = new SettingsStore(dir);
    expect((await s.get()).locale).toBe("vi");
    await s.set({ theme: "light" });
    expect((await s.get()).theme).toBe("light");
  });
});

describe("hồi quy sau rà soát", () => {
  it("mở nhiều tệp cùng lúc không làm mất mục gần đây", async () => {
    const st = new RecentStore(dir);
    await Promise.all([1, 2, 3, 4, 5].map((i) => st.add(path.join(dir, `${i}.docx`))));
    expect((await st.list()).map((e) => e.name).sort()).toEqual(["1.docx", "2.docx", "3.docx", "4.docx", "5.docx"]);
  });

  it("bỏ bản nháp trong lúc đang ghi không làm bản nháp hồi sinh", async () => {
    const r = new RecoveryStore(path.join(dir, "rec2"));
    const big = new Uint8Array(5 * 1024 * 1024).fill(65);
    const w = r.write({ docId: "d1", revision: 1, format: "md", displayName: "x", sourcePath: null, sourceFingerprint: null }, big);
    await new Promise((res) => setTimeout(res, 1));
    await Promise.all([w, r.discard("d1")]);
    expect(await r.list()).toEqual([]);
  });

  it("Lưu bản sao đè lên chính tệp nguồn vẫn kiểm xung đột", async () => {
    const p = path.join(dir, "n.md");
    writeFileSync(p, "a");
    const s = svc();
    const d = await s.open(p);
    await new Promise((res) => setTimeout(res, 20));
    writeFileSync(p, "sửa ngoài dài hơn");
    nextSavePath = p;
    await expect(s.save({ docId: d.ref.id, mode: "saveCopy", bytes: new TextEncoder().encode("b"), format: "md", suggestedName: "n.md" })).rejects.toMatchObject({ code: "FILE_CHANGED" });
    expect(readFileSync(p, "utf8")).toBe("sửa ngoài dài hơn");
  });
});

describe("trích dẫn tham số cmd.exe", async () => {
  const { quoteCmdArg } = await import("../src/main/integrations");
  it("đường dẫn có khoảng trắng và ký tự đặc biệt", () => {
    expect(quoteCmdArg("C:\\Users\\Nguyen Van A\\Documents")).toBe('"C:\\Users\\Nguyen Van A\\Documents"');
    expect(quoteCmdArg("a&b")).toBe('"a^&b"');
    expect(quoteCmdArg("plain")).toBe("plain");
  });
});

describe("lịch sử phiên bản", async () => {
  const { HistoryStore } = await import("../src/main/stores");
  it("Lưu đè giữ bản cũ, giới hạn số bản", async () => {
    const h = new HistoryStore(path.join(dir, "hist"), 3);
    const p = path.join(dir, "ls.md");
    writeFileSync(p, "v1");
    const s = new FileService({ chooseSavePath: async () => null }, (t) => h.snapshot(t));
    const d = await s.open(p);
    for (const v of ["v2", "v3", "v4", "v5"]) {
      await new Promise((r) => setTimeout(r, 5));
      await s.save({ docId: d.ref.id, mode: "save", bytes: new TextEncoder().encode(v), format: "md", suggestedName: "ls.md", force: true });
    }
    const list = await h.list(p);
    expect(list).toHaveLength(3);
    expect(new TextDecoder().decode(await h.read(p, list[0].id))).toBe("v4");
    expect(readFileSync(p, "utf8")).toBe("v5");
    await expect(h.read(p, "../x")).rejects.toBeTruthy();
  });
});
