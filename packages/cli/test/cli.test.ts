import { describe, expect, it } from "vitest";
import { parseArgs } from "../src/main";

describe("parseArgs", () => {
  it("giữ phần sau dấu = thứ hai", () => {
    expect(parseArgs(["read", "--sheet=Q1=Q2"]).flags.sheet).toBe("Q1=Q2");
    expect(parseArgs(["mcp", "--root=/x/a=b"]).flags.root).toEqual(["/x/a=b"]);
  });
  it("cờ cần giá trị mà thiếu thì báo lỗi cú pháp", () => {
    expect(() => parseArgs(["read", "a.xlsx", "--sheet"])).toThrow();
  });
  it("nhiều --root", () => {
    expect(parseArgs(["mcp", "--root", "/a", "--root", "/b", "--read-only"]).flags).toMatchObject({ root: ["/a", "/b"], "read-only": true });
  });
});

describe("policy (ORG-01)", async () => {
  const { mkdtempSync, writeFileSync } = await import("node:fs");
  const os = await import("node:os");
  const path = await import("node:path");
  const { checkPolicyFile, showPolicy } = await import("../src/policy");
  const dir = mkdtempSync(path.join(os.tmpdir(), "taki-cli-pol-"));
  it("check: hợp lệ / hỏng / khóa lạ", async () => {
    writeFileSync(path.join(dir, "ok.json"), JSON.stringify({ ai: { allowCloud: false }, la: 1 }));
    // Cảnh báo (mục lạ "la") mặc định làm check thất bại; --allow-warnings mới cho qua.
    const warn = await checkPolicyFile(path.join(dir, "ok.json"));
    expect(warn.ok).toBe(false);
    expect(warn.errors).toEqual([]);
    expect(warn.warnings.join()).toContain("la");
    const ok = await checkPolicyFile(path.join(dir, "ok.json"), { allowWarnings: true });
    expect(ok.ok).toBe(true);
    writeFileSync(path.join(dir, "bad.json"), JSON.stringify({ sync: { enabled: "co" } }));
    const bad = await checkPolicyFile(path.join(dir, "bad.json"));
    expect(bad.ok).toBe(false);
    expect(bad.effective?.sync).toEqual({ enabled: false });
  });
  it("check: gõ nhầm khóa trong mục → lỗi, mục đó bị đóng (review ORG #2/#3)", async () => {
    writeFileSync(path.join(dir, "typo.json"), JSON.stringify({ ai: { enable: false }, integrations: { allowMCPRegister: false }, profile: { Locked: true } }));
    const r = await checkPolicyFile(path.join(dir, "typo.json"));
    expect(r.ok).toBe(false);
    expect(r.errors.join("\n")).toMatch(/ai: khóa không biết "enable"/);
    expect(r.effective?.ai).toEqual({ enabled: false });
    expect(r.effective?.integrations).toEqual({ allowMcpRegister: false });
    expect(r.effective?.profile).toEqual({ locked: true });
  });
  it("check: tệp UTF-16LE có BOM (PowerShell 5.1) đọc được", async () => {
    const body = Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from(JSON.stringify({ ai: { enabled: false } }), "utf16le")]);
    writeFileSync(path.join(dir, "u16.json"), body);
    const r = await checkPolicyFile(path.join(dir, "u16.json"));
    expect(r.ok).toBe(true);
    expect(r.effective?.ai).toEqual({ enabled: false });
  });
  it("check: tệp không tồn tại → NOT_FOUND", async () => {
    await expect(checkPolicyFile(path.join(dir, "khong.json"))).rejects.toMatchObject({ code: "NOT_FOUND" });
  });
  it("show --file", async () => {
    writeFileSync(path.join(dir, "s.json"), JSON.stringify({ organization: { name: "Công ty TNHH Ví Dụ" } }));
    const r = await showPolicy(path.join(dir, "s.json"));
    expect(r.present).toBe(true);
    expect(r.effective.organization?.name).toBe("Công ty TNHH Ví Dụ");
    expect((await showPolicy(path.join(dir, "khong.json"))).present).toBe(false);
  });
});
