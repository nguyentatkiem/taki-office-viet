import { mkdtempSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { describe, expect, it } from "vitest";
import { expandPolicyPath, loadPolicy, systemPolicyPath, tryExpandPolicyPath } from "../src/main/policy";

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
    // Bản phát hành bỏ qua %ProgramData% (người dùng đặt được) — review ORG #6.
    expect(systemPolicyPath("win32", { ProgramData: "C:\\Users\\me\\fake" })).toBe("C:\\ProgramData\\TAKI Office\\policy.json");
    expect(systemPolicyPath("win32", { ProgramData: "D:\\PD" }, false)).toBe("D:\\PD\\TAKI Office\\policy.json");
    expect(systemPolicyPath("linux")).toBe("/etc/taki-office/policy.json");
    expect(expandPolicyPath("~/a", { username: "nv01", homedir: "/home/nv01" }, "linux")).toBe("/home/nv01/a");
    expect(expandPolicyPath("/x/%USERNAME%", { username: "nv01", homedir: "/home/nv01" }, "linux")).toBe("/x/nv01");
    expect(expandPolicyPath("\\\\nas\\share\\%USERNAME%\\TAKI", { username: "nv01", homedir: "C:\\Users\\nv01" }, "win32")).toBe("\\\\nas\\share\\nv01\\TAKI");
  });
  it("mở rộng biến không theo biến môi trường, chặn .. và dấu phân cách (review ORG #7)", () => {
    const prev = process.env.USERNAME;
    process.env.USERNAME = "..\\other-user";
    try {
      expect(expandPolicyPath("/x/%USERNAME%")).toBe(`/x/${os.userInfo().username}`);
    } finally {
      if (prev === undefined) delete process.env.USERNAME;
      else process.env.USERNAME = prev;
    }
    expect(() => expandPolicyPath("\\\\nas\\share\\%USERNAME%\\TAKI", { username: "..\\other", homedir: "C:\\U" }, "win32")).toThrow();
    expect(() => expandPolicyPath("/x/%USERNAME%", { username: "a/b", homedir: "/h" }, "linux")).toThrow();
    expect(() => expandPolicyPath("/srv/../etc", { username: "a", homedir: "/h" }, "linux")).toThrow();
    expect(tryExpandPolicyPath("/srv/../etc")).toBeNull();
  });
  it("tệp UTF-16LE có BOM đọc đúng (review ORG #8)", async () => {
    const f = path.join(dir, "u16.json");
    writeFileSync(f, Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from(JSON.stringify({ organization: { name: "Công ty TNHH Ví Dụ" } }), "utf16le")]));
    const s = await loadPolicy({ packaged: true, file: f });
    expect(s.errors).toEqual([]);
    expect(s.policy.organization?.name).toBe("Công ty TNHH Ví Dụ");
  });
});
