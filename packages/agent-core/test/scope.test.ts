import { mkdirSync, mkdtempSync, symlinkSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { describe, expect, it } from "vitest";
import { PathScope } from "../src/scope";

describe("PathScope", () => {
  const base = mkdtempSync(path.join(os.tmpdir(), "scope-"));
  const root = path.join(base, "..goc");
  mkdirSync(root);
  writeFileSync(path.join(root, "a.md"), "x");
  writeFileSync(path.join(base, "ngoai.md"), "x");
  symlinkSync(path.join(base, "ngoai.md"), path.join(root, "link.md"));
  const scope = new PathScope([root], true);
  it("thư mục gốc tên bắt đầu bằng .. vẫn đọc được", async () => {
    await expect(scope.forRead(path.join(root, "a.md"))).resolves.toContain("a.md");
  });
  it("chặn .. và symlink thoát phạm vi", async () => {
    await expect(scope.forRead(path.join(root, "..", "ngoai.md"))).rejects.toMatchObject({ code: "PATH_NOT_GRANTED" });
    await expect(scope.forRead(path.join(root, "link.md"))).rejects.toMatchObject({ code: "PATH_NOT_GRANTED" });
  });
  it("không ghi đè khi thiếu cờ", async () => {
    await expect(scope.forWrite(path.join(root, "a.md"))).rejects.toMatchObject({ code: "FILE_EXISTS" });
    await expect(new PathScope([root], false).forWrite(path.join(root, "b.md"))).rejects.toMatchObject({ code: "PERMISSION_DENIED" });
  });
});
