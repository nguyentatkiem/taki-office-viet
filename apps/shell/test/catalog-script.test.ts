import { execFileSync } from "node:child_process";
import { existsSync, mkdtempSync, promises as fsp, statSync, symlinkSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { describe, expect, it } from "vitest";
import { parseCatalog, verifyCatalogSignature } from "../src/main/catalog-core";
import { makeOoxml } from "./catalog-fixture";

const script = path.resolve(__dirname, "../../../scripts/catalog.mjs");
const run = (...args: string[]) => execFileSync(process.execPath, [script, ...args], { encoding: "utf8", stdio: ["ignore", "pipe", "pipe"] });

describe("scripts/catalog.mjs", () => {
  it("keygen → build → sign: danh mục hợp lệ, ứng dụng xác thực được", async () => {
    const dir = mkdtempSync(path.join(os.tmpdir(), "taki-pub-"));
    const keyFile = path.join(mkdtempSync(path.join(os.tmpdir(), "taki-key-")), "mau.key");
    const { publicKey } = JSON.parse(run("keygen", keyFile));
    if (process.platform !== "win32") expect(statSync(keyFile).mode & 0o777).toBe(0o600);
    expect(() => run("keygen", keyFile)).toThrow(); // không ghi đè khóa
    // Khóa bí mật trong repo → từ chối.
    expect(() => run("keygen", path.resolve(__dirname, "khoa-trong-repo.key"))).toThrow();

    await fsp.mkdir(path.join(dir, "files"));
    await fsp.writeFile(path.join(dir, "files", "Công văn đi.docx"), await makeOoxml("docx"));
    await fsp.writeFile(path.join(dir, "files", "ghi-chu.txt"), "bỏ qua");
    run("build", dir);
    run("sign", path.join(dir, "catalog.json"), keyFile);
    const bytes = new Uint8Array(await fsp.readFile(path.join(dir, "catalog.json")));
    const sig = new Uint8Array(await fsp.readFile(path.join(dir, "catalog.json.sig")));
    expect(verifyCatalogSignature(bytes, sig, [publicKey])).toBe(publicKey);
    const cat = parseCatalog(bytes);
    expect(cat.publicKey).toBe(publicKey);
    expect(cat.templates).toMatchObject([{ id: "cong-van-di", kind: "docx", file: `files/${encodeURIComponent("Công văn đi.docx")}` }]);
    expect(new URL(cat.templates[0].file, "https://vd.example/kho/catalog.json").pathname).toBe(`/kho/files/${encodeURIComponent("Công văn đi.docx")}`);
    expect(run("verify", path.join(dir, "catalog.json"), publicKey)).toContain("hợp lệ");
  });

  it("chạy được từ thư mục có dấu cách và tiếng Việt (không im lặng thoát 0)", async () => {
    const dir = mkdtempSync(path.join(os.tmpdir(), "taki-pub-"));
    const vnDir = path.join(dir, "Tài liệu kho mẫu");
    await fsp.mkdir(vnDir);
    const copy = path.join(vnDir, "catalog.mjs");
    await fsp.copyFile(script, copy);
    const keyFile = path.join(vnDir, "mau.key");
    const out = execFileSync(process.execPath, [copy, "keygen", keyFile], { encoding: "utf8", stdio: ["ignore", "pipe", "pipe"] });
    expect(JSON.parse(out).publicKey).toMatch(/^[A-Za-z0-9+/]{43}=$/);
    expect(existsSync(keyFile)).toBe(true);
  });

  it("chạy qua liên kết tượng trưng vẫn thực hiện lệnh", async (ctx) => {
    const dir = mkdtempSync(path.join(os.tmpdir(), "taki-pub-"));
    const link = path.join(dir, "catalog.mjs");
    try {
      symlinkSync(script, link);
    } catch {
      ctx.skip(); // Windows không có Developer Mode: không tạo được symlink.
    }
    const keyFile = path.join(dir, "mau.key");
    const out = execFileSync(process.execPath, [link, "keygen", keyFile], { encoding: "utf8", stdio: ["ignore", "pipe", "pipe"] });
    expect(JSON.parse(out).publicKey).toBeTruthy();
    expect(existsSync(keyFile)).toBe(true);
  });

  it("cờ không bị hiểu thành tham số vị trí; cờ lạ bị từ chối", async () => {
    const dir = mkdtempSync(path.join(os.tmpdir(), "taki-pub-"));
    const keyFile = path.join(dir, "mau.key");
    execFileSync(process.execPath, [script, "keygen", "--force", keyFile], { cwd: dir, encoding: "utf8", stdio: ["ignore", "pipe", "pipe"] });
    expect(existsSync(keyFile)).toBe(true);
    expect(existsSync(path.join(dir, "--force"))).toBe(false);
    expect(() => execFileSync(process.execPath, [script, "keygen", "--forse", path.join(dir, "k2.key")], { cwd: dir, stdio: ["ignore", "pipe", "pipe"] })).toThrow();
    expect(existsSync(path.join(dir, "k2.key"))).toBe(false);
  });

  it("build: mã trùng được đánh -2, -3; tên có # hay ? được mã hóa nên ứng dụng tải đúng tệp", async () => {
    const dir = mkdtempSync(path.join(os.tmpdir(), "taki-pub-"));
    await fsp.mkdir(path.join(dir, "files"));
    for (const n of ["Báo giá.docx", "bao-gia.xlsx", "BÁO GIÁ.pptx", "a#b?.docx"]) await fsp.writeFile(path.join(dir, "files", n), await makeOoxml(n.endsWith("xlsx") ? "xlsx" : n.endsWith("pptx") ? "pptx" : "docx"));
    run("build", dir);
    const cat = JSON.parse(await fsp.readFile(path.join(dir, "catalog.json"), "utf8")) as { templates: { id: string; file: string; sha256: string }[] };
    const ids = cat.templates.map((t) => t.id);
    expect(new Set(ids).size).toBe(ids.length);
    expect(ids.filter((i) => i.startsWith("bao-gia")).sort()).toEqual(["bao-gia", "bao-gia-2", "bao-gia-3"]);
    const hash = cat.templates.find((t) => t.file.includes("a%23b"))!;
    expect(hash.file).toBe("files/a%23b%3F.docx");
    expect(new URL(hash.file, "https://vd.example/kho/catalog.json").hash).toBe("");
    expect(hash.sha256).toMatch(/^[0-9a-f]{64}$/);
    // Danh mục do build tạo ra được ứng dụng chấp nhận (không lỗi trùng mã).
    expect(() => parseCatalog(new TextEncoder().encode(JSON.stringify({ ...cat, name: "x" })))).not.toThrow();
  });
});
