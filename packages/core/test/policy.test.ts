import { describe, expect, it } from "vitest";
import { parsePolicy, policyDisables } from "../src/policy";

describe("chính sách tổ chức", () => {
  it("tệp hợp lệ được áp dụng, khóa lạ chỉ cảnh báo", () => {
    const s = parsePolicy(JSON.stringify({ schemaVersion: 1, organization: { name: "Công ty Hư Cấu" }, ai: { enabled: false }, features: { disabled: ["VN-06"] }, extra: 1 }));
    expect(s.present).toBe(true);
    expect(s.errors).toEqual([]);
    expect(s.warnings.join()).toContain("extra");
    expect(s.policy.ai?.enabled).toBe(false);
    expect(policyDisables(s, "VN-06")).toBe(true);
    expect(policyDisables(s, "VN-05")).toBe(false);
  });
  it("JSON hỏng: đóng mọi mục nới quyền", () => {
    const s = parsePolicy("{ ai: ", "/etc/x.json");
    expect(s.errors.length).toBe(1);
    expect(s.policy.ai?.enabled).toBe(false);
    expect(s.policy.templates?.allowOnline).toBe(false);
    expect(s.policy.sync?.enabled).toBe(false);
    expect(s.policy.collab?.enforceLocks).toBe(true);
    expect(s.policy.integrations?.allowMcpRegister).toBe(false);
  });
  it("một mục sai kiểu chỉ đóng mục đó", () => {
    const s = parsePolicy(JSON.stringify({ ai: { enabled: "no" }, sync: { enabled: true, folder: "~/Đồng bộ" } }));
    expect(s.errors[0]).toContain("ai.enabled");
    expect(s.policy.ai).toEqual({ enabled: false });
    expect(s.policy.sync).toEqual({ enabled: true, folder: "~/Đồng bộ" });
  });
  it("phiên bản mới hơn: cảnh báo, vẫn áp mục đã biết; có BOM vẫn đọc được", () => {
    const s = parsePolicy("\uFEFF" + JSON.stringify({ schemaVersion: 9, templates: { allowOnline: false } }));
    expect(s.errors).toEqual([]);
    expect(s.warnings[0]).toContain("9");
    expect(s.policy.templates?.allowOnline).toBe(false);
  });
  it("origin AI phải đúng dạng, không chứa đường dẫn hay thông tin đăng nhập", () => {
    expect(parsePolicy(JSON.stringify({ ai: { allowedOrigins: ["https://ai.vd.local"] } })).errors).toEqual([]);
    expect(parsePolicy(JSON.stringify({ ai: { allowedOrigins: ["https://u:p@ai.vd.local"] } })).errors.length).toBe(1);
    expect(parsePolicy(JSON.stringify({ ai: { allowedOrigins: ["https://ai.vd.local/v1"] } })).errors.length).toBe(1);
  });
});
