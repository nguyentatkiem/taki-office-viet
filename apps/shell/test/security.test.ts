import { mkdirSync, mkdtempSync, symlinkSync, writeFileSync, existsSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { describe, expect, it } from "vitest";
import { isLaunchableOutput, isUncPath, PathGrants } from "../src/main/grants";
import { appProtocolHandler, resolveAppUrl } from "../src/main/app-protocol";
import { checkQuota, KV_LIMITS, KvStore } from "../src/main/stores";
import { assertNoSyncSymlink, nodeSyncFs, SYNC_DIR_NAME } from "../src/main/sync/engine";

describe("quyền đường dẫn (renderer không tự cấp được)", () => {
  it("đường dẫn chưa cấp bị từ chối; cấp từ nguồn Main thì được", async () => {
    const g = new PathGrants({ platform: "linux" });
    expect(await g.isGranted("/home/u/luong.csv")).toBe(false);
    await expect(g.assert("/home/u/luong.csv")).rejects.toMatchObject({ code: "PATH_NOT_GRANTED" });
    g.grant("/home/u/luong.csv");
    expect(await g.isGranted("/home/u/luong.csv")).toBe(true);
    // chuẩn hóa: /home/u/x/../luong.csv là cùng tệp
    expect(await g.isGranted("/home/u/x/../luong.csv")).toBe(true);
    expect(await g.isGranted("/home/u/Luong.csv")).toBe(false); // Linux phân biệt hoa thường
  });
  it("nguồn tin cậy (Gần đây, phiên…) được tra lúc kiểm", async () => {
    const g = new PathGrants({ platform: "linux", trusted: (p) => p === "/r/gan-day.docx" });
    expect(await g.isGranted("/r/gan-day.docx")).toBe(true);
    expect(await g.isGranted("/r/khac.docx")).toBe(false);
  });
  it("tương đối, NUL, quá dài, không phải chuỗi → từ chối", async () => {
    const g = new PathGrants({ platform: "linux", grantAll: false });
    for (const p of ["a.docx", "/a\0.docx", "/" + "a".repeat(5000), 42, null]) expect(await g.isGranted(p)).toBe(false);
  });
  it("Windows: không phân biệt hoa thường; UNC chưa cấp bị từ chối với lý do riêng", async () => {
    const g = new PathGrants({ platform: "win32" });
    g.grant("C:\\Users\\A\\Bao gia.docx");
    expect(await g.isGranted("c:\\users\\a\\BAO GIA.docx")).toBe(true);
    expect(isUncPath("\\\\attacker\\share\\x.docx")).toBe(true);
    expect(isUncPath("//attacker/share/x.docx")).toBe(true);
    await expect(g.assert("\\\\attacker\\share\\x.docx")).rejects.toMatchObject({ detail: "unc" });
  });
  it("grantAll (móc E2E) chỉ khi được bật", async () => {
    expect(await new PathGrants({ platform: "linux", grantAll: true }).isGranted("/x/y.md")).toBe(true);
  });
  it("chỉ mở bằng ứng dụng hệ thống các đuôi tài liệu, không bao giờ tệp chạy được", () => {
    for (const ok of ["/o/a.pdf", "/o/a.docx", "/o/a.html", "C:\\o\\a.XLSX"]) expect(isLaunchableOutput(ok)).toBe(true);
    for (const bad of ["/o/a.exe", "/o/a.desktop", "/o/a.command", "/o/a.app", "/o/a.sh", "/o/a.lnk", "/o/a.bat", "/o/a.js", "/o/a", "/o/a.pdf.exe"]) expect(isLaunchableOutput(bad)).toBe(false);
  });
});

describe("giao thức app:// (thay file://)", () => {
  const root = mkdtempSync(path.join(os.tmpdir(), "taki-app-"));
  mkdirSync(path.join(root, "assets"));
  writeFileSync(path.join(root, "index.html"), "<!doctype html>");
  writeFileSync(path.join(root, "assets", "a.wasm"), "x");
  writeFileSync(path.join(os.tmpdir(), "taki-secret.txt"), "BI MAT");
  it("chỉ trả tệp trong thư mục renderer", () => {
    expect(resolveAppUrl("app://taki/index.html", root)).toBe(path.join(root, "index.html"));
    expect(resolveAppUrl("app://taki/", root)).toBe(path.join(root, "index.html"));
    for (const u of [
      "app://taki/../taki-secret.txt",
      "app://taki/%2e%2e/taki-secret.txt",
      "app://taki/assets/%2e%2e%2f%2e%2e%2ftaki-secret.txt",
      "app://taki/..%5ctaki-secret.txt",
      "app://other/index.html",
      "file:///etc/passwd",
      "app://taki/a%00.html",
    ]) {
      const r = resolveAppUrl(u, root);
      // null, hoặc (URL đã tự chuẩn hóa "/../x" thành "/x") vẫn nằm TRONG thư mục renderer
      if (r !== null) expect(path.relative(root, r).startsWith("..")).toBe(false);
      if (r !== null) expect(r).not.toBe(path.join(os.tmpdir(), "taki-secret.txt"));
    }
    expect(resolveAppUrl("app://taki/..%5ctaki-secret.txt", root)).toBeNull();
    expect(resolveAppUrl("app://other/index.html", root)).toBeNull();
    expect(resolveAppUrl("app://taki/a%00.html", root)).toBeNull();
  });
  it("liên kết tượng trưng trỏ ra ngoài bị chặn; MIME đúng cho wasm", async () => {
    symlinkSync(path.join(os.tmpdir(), "taki-secret.txt"), path.join(root, "assets", "leak.txt"));
    const h = appProtocolHandler(root);
    expect((await h(new Request("app://taki/assets/leak.txt"))).status).toBe(404);
    const w = await h(new Request("app://taki/assets/a.wasm"));
    expect(w.status).toBe(200);
    expect(w.headers.get("content-type")).toBe("application/wasm");
  });
});

describe("hạn mức kv / phục hồi", () => {
  it("tính theo byte UTF-8, giới hạn số namespace và tổng", async () => {
    const dir = mkdtempSync(path.join(os.tmpdir(), "taki-kvq-"));
    const kv = new KvStore(dir);
    // "ệ" = 3 byte UTF-8 nhưng 1 đơn vị UTF-16: 3 triệu ký tự = 9 MB > 8 MiB
    await expect(kv.assertQuota("a", JSON.stringify("ệ".repeat(3_000_000)))).rejects.toMatchObject({ code: "STORAGE_FULL", detail: "kvTooLarge" });
    const sizes = new Map(Array.from({ length: KV_LIMITS.namespaces }, (_x, i) => [`n${i}`, 10] as [string, number]));
    expect(() => checkQuota(sizes, "moi", 10, { perItem: 100, count: KV_LIMITS.namespaces, total: 1e9 }, "kv")).toThrow();
    expect(() => checkQuota(sizes, "n1", 10, { perItem: 100, count: KV_LIMITS.namespaces, total: 1e9 }, "kv")).not.toThrow();
    expect(() => checkQuota(new Map([["a", 60]]), "b", 50, { perItem: 100, count: 10, total: 100 }, "kv")).toThrow();
    expect(() => checkQuota(new Map([["a", 60]]), "a", 90, { perItem: 100, count: 10, total: 100 }, "kv")).not.toThrow();
  });
});

describe("thư mục đồng bộ: không theo liên kết tượng trưng", () => {
  it("thư mục con là liên kết → từ chối ghi/xóa/đọc; thư mục người dùng chọn được phép là liên kết", async () => {
    const base = mkdtempSync(path.join(os.tmpdir(), "taki-syl-"));
    const outside = path.join(base, "ngoai");
    mkdirSync(outside);
    const real = path.join(base, "OneDrive-that");
    mkdirSync(path.join(real, SYNC_DIR_NAME, "items"), { recursive: true });
    symlinkSync(real, path.join(base, "OneDrive")); // thư mục chọn là liên kết: hợp lệ
    const root = path.join(base, "OneDrive", SYNC_DIR_NAME);
    await nodeSyncFs.writeFile(path.join(root, "items", "profiles", "p1.json"), "{}");
    expect(existsSync(path.join(real, SYNC_DIR_NAME, "items", "profiles", "p1.json"))).toBe(true);
    // kẻ khác thay items/recon.mappings bằng liên kết ra ngoài
    symlinkSync(outside, path.join(root, "items", "recon.mappings"));
    await expect(nodeSyncFs.writeFile(path.join(root, "items", "recon.mappings", "k.json"), "{}")).rejects.toMatchObject({ code: "ESYNCSYMLINK" });
    expect(existsSync(path.join(outside, "k.json"))).toBe(false);
    writeFileSync(path.join(outside, "victim.json"), "{}");
    await expect(nodeSyncFs.rm(path.join(root, "items", "recon.mappings", "victim.json"))).rejects.toMatchObject({ code: "ESYNCSYMLINK" });
    expect(existsSync(path.join(outside, "victim.json"))).toBe(true);
    await expect(nodeSyncFs.readdir(path.join(root, "items", "recon.mappings"))).rejects.toMatchObject({ code: "ESYNCSYMLINK" });
    // tệp item là liên kết → không đọc
    symlinkSync(path.join(outside, "victim.json"), path.join(root, "items", "profiles", "p2.json"));
    await expect(nodeSyncFs.readFile(path.join(root, "items", "profiles", "p2.json"))).rejects.toMatchObject({ code: "ESYNCSYMLINK" });
    // "conflicts" là liên kết tới tệp chạy được
    writeFileSync(path.join(outside, "evil.desktop"), "[Desktop Entry]");
    symlinkSync(path.join(outside, "evil.desktop"), path.join(root, "conflicts"));
    await expect(assertNoSyncSymlink(path.join(root, "conflicts", "x"))).rejects.toMatchObject({ code: "ESYNCSYMLINK" });
  });
});
