import { mkdtempSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { describe, expect, it } from "vitest";
import { expandPolicyPath, loadPolicy, systemPolicyPath } from "../src/main/policy";

describe("nạp chính sách", () => {
  const dir = mkdtempSync(path.join(os.tmpdir(), "taki-pol-"));
  it("không có tệp → không có chính sách", async () => {
    expect((await loadPolicy({ packaged: true, file: path.join(dir, "khong-co.json") })).present).toBe(false);
  });
  it("bản đóng gói bỏ qua biến TAKI_POLICY_FILE", async () => {
    const f = path.join(dir, "nhe.json");
    writeFileSync(f, JSON.stringify({ ai: { enabled: true } }));
    const missing = path.join(dir, "khong-co.json");
    expect((await loadPolicy({ packaged: true, override: f, file: missing })).present).toBe(false);
    expect((await loadPolicy({ packaged: false, override: f, file: missing })).policy.ai?.enabled).toBe(true);
  });
  it("tệp quá lớn → đóng", async () => {
    const f = path.join(dir, "lon.json");
    writeFileSync(f, " ".repeat(300 * 1024));
    const s = await loadPolicy({ packaged: true, file: f });
    expect(s.errors[0]).toContain("quá lớn");
    expect(s.policy.ai?.enabled).toBe(false);
  });
  it("đường dẫn theo hệ điều hành và mở rộng biến", () => {
    expect(systemPolicyPath("win32", { ProgramData: "D:\\PD" })).toBe("D:\\PD\\TAKI Office\\policy.json");
    expect(systemPolicyPath("linux")).toBe("/etc/taki-office/policy.json");
    expect(expandPolicyPath("~/a")).toBe(path.join(os.homedir(), "a"));
    expect(expandPolicyPath("/x/%USERNAME%", { USERNAME: "nv01" })).toBe("/x/nv01");
  });
});
