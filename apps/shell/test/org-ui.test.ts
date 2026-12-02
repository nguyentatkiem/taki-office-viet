// @vitest-environment happy-dom
import { act, createElement } from "react";
import { createRoot } from "react-dom/client";
import { afterEach, describe, expect, it } from "vitest";
import { isAvailable, NO_POLICY, parsePolicy } from "@taki/core";
import { orgOff, setOrgPolicy } from "@taki/ui";
import { describePolicy, OrgSettings } from "../src/renderer/OrgSettings";
import { TOOLS, toolOffReason } from "../src/renderer/tools";

(globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
const policy = (o: unknown, src = "/etc/taki-office/policy.json") => parsePolicy(typeof o === "string" ? o : JSON.stringify(o), src);
afterEach(() => setOrgPolicy(NO_POLICY));

async function render(el: ReturnType<typeof createElement>) {
  const div = document.createElement("div");
  const root = createRoot(div);
  await act(async () => root.render(el));
  return { div, done: () => act(async () => root.unmount()) };
}

describe("ORG-01 · renderer", () => {
  it("describePolicy tóm tắt từng hạn chế", () => {
    const lines = describePolicy(
      policy({
        ai: { allowCloud: false },
        templates: { allowOnline: false },
        sync: { folder: "~/OneDrive/TAKI", allowUserFolder: false },
        collab: { enforceLocks: true },
        settings: { autosaveRecoverySeconds: 30 },
        integrations: { allowMcpRegister: false },
        features: { disabled: ["VN-06", "XX-99"] },
      }),
    );
    expect(lines).toContain("Trợ lý AI chỉ dùng máy chủ trên máy này (không gửi ra ngoài).");
    expect(lines).toContain("Kho mẫu trực tuyến bị tắt.");
    expect(lines.join("\n")).toContain("~/OneDrive/TAKI (không đổi được)");
    expect(lines.join("\n")).toContain("Tắt VN-06 — Đối soát TikTok Shop/Shopee.");
    expect(lines.join("\n")).toContain("XX-99 (ID không có trong bản này)");
    expect(describePolicy(policy({}))).toEqual([]);
  });

  it("Cài đặt → Tổ chức: không có chính sách thì hướng dẫn IT", async () => {
    const r = await render(createElement(OrgSettings));
    expect(r.div.textContent).toContain("Máy này không có chính sách tổ chức");
    expect(r.div.textContent).toContain("/etc/taki-office/policy.json");
    await r.done();
  });

  it("Cài đặt → Tổ chức: tên, nguồn, lỗi (đỏ) và cảnh báo", async () => {
    setOrgPolicy(policy({ organization: { name: "Công ty TNHH Ví Dụ", supportContact: "it@vidu.local" }, ai: { enabled: "khong" }, la: 1 }));
    const r = await render(createElement(OrgSettings));
    const text = r.div.textContent ?? "";
    expect(text).toContain("Công ty TNHH Ví Dụ");
    expect(text).toContain("it@vidu.local");
    expect(text).toContain("/etc/taki-office/policy.json");
    expect(r.div.querySelector(".tk-banner-error")?.textContent).toContain("ai.enabled");
    expect(r.div.querySelector(".tk-banner-warning")?.textContent).toContain("la");
    expect(text).toContain("Trợ lý AI bị tắt.");
    await r.done();
  });

  it("setOrgPolicy tắt năng lực, công cụ và nút có lý do", () => {
    setOrgPolicy(policy({ features: { disabled: ["VN-06", "PDF-05"] } }));
    expect(isAvailable("PDF-05")).toBe(false);
    expect(orgOff("PDF-05")).toBe("Tổ chức của bạn đã tắt chức năng này.");
    expect(orgOff("PDF-06")).toBeUndefined();
    expect(toolOffReason(TOOLS.find((t) => t.id === "recon")!)).toBeTruthy();
    expect(toolOffReason(TOOLS.find((t) => t.id === "profile")!)).toBeUndefined();
    setOrgPolicy(NO_POLICY);
    expect(isAvailable("PDF-05")).toBe(true);
  });
});

describe("ORG-01 · Cài đặt bị khóa", () => {
  it("ngôn ngữ, chu kỳ nháp, thư mục xuất bị khóa; AI tắt; đăng ký MCP tắt", async () => {
    (window as unknown as { taki: unknown }).taki = {
      ai: { status: async () => ({ enabled: false, reason: "Tổ chức của bạn đã tắt Trợ lý AI.", provider: "Ollama", model: "", local: true, host: "127.0.0.1:11434", hasKey: false, secureStore: true, needsConsent: false }) },
      integrations: { status: async () => [{ id: "claude", installed: true, registered: false }], launch: async () => ({ command: "x", args: [] }) },
      settings: { chooseOutputFolder: async () => null },
      info: async () => ({}),
    };
    const { DEFAULT_SETTINGS } = await import("@taki/core");
    const { SettingsPage } = await import("../src/renderer/Settings");
    setOrgPolicy(policy({ settings: { locale: "vi", autosaveRecoverySeconds: 45, outputFolder: "/srv/xuat" }, ai: { enabled: false }, integrations: { allowMcpRegister: false } }));
    const settings = { ...DEFAULT_SETTINGS, autosaveRecoverySeconds: 45, outputFolder: "/srv/xuat" };
    const noop = () => undefined;
    let r = await render(createElement(SettingsPage, { settings, onChange: noop, onReset: noop, initial: "appearance" }));
    expect((r.div.querySelector('select[aria-label="Ngôn ngữ"], select') as HTMLSelectElement).disabled).toBe(true);
    expect(r.div.textContent).toContain("Do tổ chức quản lý");
    await r.done();
    r = await render(createElement(SettingsPage, { settings, onChange: noop, onReset: noop, initial: "files" }));
    const autosave = r.div.querySelector('select[aria-label="Chu kỳ lưu bản nháp"]') as HTMLSelectElement;
    expect(autosave.disabled).toBe(true);
    expect(autosave.value).toBe("45"); // giá trị ép không có trong danh sách chuẩn vẫn hiển thị
    expect([...r.div.querySelectorAll("button")].some((b) => b.textContent === "Chọn" || b.textContent === "Chọn…")).toBe(false);
    await r.done();
    r = await render(createElement(SettingsPage, { settings, onChange: noop, onReset: noop, initial: "ai" }));
    expect(r.div.textContent).toContain("Tổ chức của bạn đã tắt Trợ lý AI");
    expect(r.div.querySelector('[role="switch"][aria-label="Bật Trợ lý AI"]')).toBeNull();
    await r.done();
    r = await render(createElement(SettingsPage, { settings, onChange: noop, onReset: noop, initial: "agents" }));
    await act(async () => undefined);
    const reg = [...r.div.querySelectorAll("button")].find((b) => b.textContent === "Đăng ký") as HTMLButtonElement;
    expect(reg.disabled).toBe(true);
    expect(reg.title).toContain("không cho phép");
    await r.done();
  });
});
