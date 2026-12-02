import { copyFileSync, existsSync, mkdtempSync, readFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { describe, expect, it } from "vitest";
import { convert } from "../src/ops";
import { PathScope } from "../src/scope";

const FX = path.join(__dirname, "../../legacy-import/test/fixtures");

describe("CLI/MCP convert: tệp cũ/ODF → OOXML", () => {
  const root = mkdtempSync(path.join(os.tmpdir(), "taki-conv-"));
  copyFileSync(path.join(FX, "thu-chi.ods"), path.join(root, "thu-chi.ods"));
  copyFileSync(path.join(FX, "bao-gia.doc"), path.join(root, "bao-gia.doc"));
  const scope = new PathScope([root], true);
  it("ods → xlsx, doc → docx; tệp nguồn không đổi; không ghi đè khi chưa cho phép", async () => {
    const before = readFileSync(path.join(root, "thu-chi.ods"));
    const r = await convert(scope, path.join(root, "thu-chi.ods"), path.join(root, "thu-chi.xlsx"));
    expect(r.format).toBe("xlsx");
    expect(existsSync(r.output)).toBe(true);
    expect(readFileSync(path.join(root, "thu-chi.ods")).equals(before)).toBe(true);
    await expect(convert(scope, path.join(root, "thu-chi.ods"), path.join(root, "thu-chi.xlsx"))).rejects.toMatchObject({ code: "FILE_EXISTS" });
    const d = await convert(scope, path.join(root, "bao-gia.doc"), path.join(root, "bao-gia.docx"));
    expect(d.warnings.join(" ")).toContain("định dạng ký tự");
  });
  it("sai định dạng đích bị từ chối", async () => {
    await expect(convert(scope, path.join(root, "bao-gia.doc"), path.join(root, "x.xlsx"))).rejects.toMatchObject({ code: "FORMAT_UNSUPPORTED" });
  });
});
