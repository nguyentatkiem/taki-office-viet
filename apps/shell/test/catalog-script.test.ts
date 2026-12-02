import { execFileSync } from "node:child_process";
import { mkdtempSync, promises as fsp, statSync } from "node:fs";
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
    expect(cat.templates).toMatchObject([{ id: "cong-van-di", kind: "docx", file: "files/Công văn đi.docx" }]);
    expect(run("verify", path.join(dir, "catalog.json"), publicKey)).toContain("hợp lệ");
  });
});
