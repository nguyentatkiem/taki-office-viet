import { describe, expect, it } from "vitest";
import { decodePolicyBytes, parsePolicy, policyDisables } from "../src/policy";
import { aiDisabledByOrg } from "../src/org";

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
  it("gõ nhầm khóa trong mục: mục đó hỏng → đóng, lỗi nêu tên khóa (review ORG #2)", () => {
    const s = parsePolicy(JSON.stringify({ ai: { enable: false }, integrations: { allowMCPRegister: false }, profile: { Locked: true }, sync: { enabled: true, folderr: "/x" } }));
    expect(s.policy.ai).toEqual({ enabled: false });
    expect(s.policy.integrations).toEqual({ allowMcpRegister: false });
    expect(s.policy.profile).toEqual({ locked: true });
    expect(s.policy.sync).toEqual({ enabled: false });
    expect(s.errors.join("\n")).toContain('"enable"');
    expect(s.errors.join("\n")).toContain('"folderr"');
  });
  it("features.disabled: kiểm từng phần tử, chuẩn hóa chữ hoa, ID lạ chỉ cảnh báo (review ORG #3/#4)", () => {
    const s = parsePolicy(JSON.stringify({ features: { disabled: ["AG-04", "vn-06", 5, "khong-hop-le", "VN-99", "AG-04"] } }));
    expect(s.policy.features?.disabled).toEqual(["AG-04", "VN-06", "VN-99"]);
    expect(aiDisabledByOrg(s)).toBe(true);
    expect(s.errors.length).toBe(2);
    expect(s.warnings.join()).toContain("VN-99");
    // Khóa lạ trong features: vẫn giữ các ID hợp lệ.
    const t = parsePolicy(JSON.stringify({ features: { disabled: ["AG-04"], extra: 1 } }));
    expect(t.policy.features?.disabled).toEqual(["AG-04"]);
    expect(t.errors.length).toBe(1);
  });
  it("giải mã UTF-16LE/BE có BOM và UTF-8 có BOM (review ORG #8)", () => {
    const json = JSON.stringify({ organization: { name: "Công ty TNHH Ví Dụ" } });
    const le = new Uint8Array([0xff, 0xfe, ...Buffer.from(json, "utf16le")]);
    const be = Buffer.from(json, "utf16le").swap16();
    const u8 = new Uint8Array([0xef, 0xbb, 0xbf, ...Buffer.from(json)]);
    for (const b of [le, new Uint8Array([0xfe, 0xff, ...be]), u8]) expect(parsePolicy(decodePolicyBytes(b)).policy.organization?.name).toBe("Công ty TNHH Ví Dụ");
  });
});
