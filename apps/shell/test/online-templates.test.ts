// @vitest-environment happy-dom
import { act, createElement } from "react";
import { createRoot, type Root } from "react-dom/client";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;

const URL1 = "https://mau.vd.local/catalog.json";
const view = (over: Record<string, unknown> = {}) => ({
  url: URL1,
  name: "Mẫu Công ty Hư Cấu",
  publisher: "Phòng Hành chính",
  fingerprint: "AAAA BBBB CCCC DDDD EEEE FFFF 0000 1111",
  fetchedAt: Date.UTC(2026, 11, 2, 2, 5),
  fromCache: false,
  templates: [
    { id: "cong-van", name: "Công văn", category: "Hành chính", kind: "docx", description: "", version: "1.1", size: 2048, hasPreview: false, installedId: "cong-van@0123456789ab", installedVersion: "1.0", updateAvailable: true },
    { id: "bang-luong", name: "Bảng lương", category: "Kế toán", kind: "xlsx", description: "", version: "2", size: 4096, hasPreview: false, updateAvailable: false },
  ],
  ...over,
});

function bridge(state: Record<string, unknown>, fetched = view()) {
  return {
    catalog: {
      state: vi.fn(async () => state),
      fetch: vi.fn(async () => ({ ok: true, value: fetched })),
      preview: vi.fn(async () => ({ ok: true, value: null })),
      probe: vi.fn(async (u: string) => ({ ok: true, value: { url: u, name: "Kho mới", templates: 3, key: "k".repeat(43) + "=", fingerprint: "1234 5678 9ABC DEF0 1234 5678 9ABC DEF0", trustedByPolicy: false } })),
      add: vi.fn(async () => ({ ok: true, value: state })),
      remove: vi.fn(),
      install: vi.fn(async () => ({ ok: true, value: { id: "bang-luong@0123456789ab" } })),
      uninstall: vi.fn(async () => ({ ok: true, value: undefined })),
    },
  };
}

let root: Root;
let host: HTMLDivElement;
beforeEach(() => {
  host = document.createElement("div");
  document.body.appendChild(host);
  root = createRoot(host);
});
afterEach(() => {
  act(() => root.unmount());
  host.remove();
  vi.resetModules();
});

async function mount(b: ReturnType<typeof bridge>, onChanged = vi.fn()) {
  (window as unknown as { taki: unknown }).taki = b;
  const { OnlineTemplates } = await import("../src/renderer/OnlineTemplates");
  await act(async () => {
    root.render(createElement(OnlineTemplates, { onChanged, onUse: vi.fn() }));
  });
  for (let i = 0; i < 5; i++) await act(async () => new Promise((r) => setTimeout(r, 0)));
  return onChanged;
}
const btn = (label: string) => [...host.querySelectorAll("button")].find((b) => b.getAttribute("aria-label") === label || b.textContent?.trim() === label) as HTMLButtonElement | undefined;

describe("Kho mẫu · Trực tuyến", () => {
  it("tổ chức tắt → chỉ hiện thông báo, không gọi mạng", async () => {
    const b = bridge({ allowed: false, reason: "orgPolicy", allowUserCatalogs: true, organization: "Công ty Hư Cấu", catalogs: [] });
    await mount(b);
    expect(host.textContent).toContain("Tổ chức của bạn đã tắt kho mẫu trực tuyến (Công ty Hư Cấu)");
    expect(b.catalog.fetch).not.toHaveBeenCalled();
  });

  it("liệt kê mẫu, nút Cập nhật/Cài/Gỡ đúng trạng thái; cài gọi Main rồi báo Kho mẫu tải lại", async () => {
    const b = bridge({ allowed: true, allowUserCatalogs: true, catalogs: [{ url: URL1, name: "Mẫu Công ty Hư Cấu", source: "user", trusted: true }] });
    const changed = await mount(b);
    expect(host.textContent).toContain("chữ ký hợp lệ");
    expect(host.textContent).toContain("AAAA BBBB");
    expect(btn("Cập nhật mẫu Công văn")).toBeTruthy();
    expect(btn("Gỡ mẫu Công văn")).toBeTruthy();
    expect(btn("Gỡ mẫu Bảng lương")).toBeUndefined();
    await act(async () => btn("Cài mẫu Bảng lương")!.click());
    for (let i = 0; i < 3; i++) await act(async () => new Promise((r) => setTimeout(r, 0)));
    expect(b.catalog.install).toHaveBeenCalledWith(URL1, "bang-luong");
    expect(changed).toHaveBeenCalled();
    // Lọc theo nhóm.
    await act(async () => btn("Kế toán")!.click());
    expect(host.querySelectorAll("[data-entry]").length).toBe(1);
  });

  it("đang dùng bản đệm → báo rõ thời điểm và lý do", async () => {
    const b = bridge({ allowed: true, allowUserCatalogs: false, catalogs: [{ url: URL1, name: "Kho tổ chức", source: "org", trusted: true }] }, view({ fromCache: true, offlineReason: "catalogNetwork" }));
    await mount(b);
    expect(host.textContent).toContain("Không kết nối được tới máy chủ danh mục");
    expect(host.textContent).toContain("Đang dùng danh mục lưu lúc");
    // Tổ chức cấm thêm danh mục → không có nút.
    expect(btn("Thêm danh mục")).toBeUndefined();
    expect(btn("Bỏ danh mục Kho tổ chức")).toBeUndefined();
  });

  it("danh mục chưa tin cậy (từ đồng bộ) → không tải, có nút xác nhận dấu vân tay điền sẵn URL", async () => {
    const b = bridge({ allowed: true, allowUserCatalogs: true, catalogs: [{ url: URL1, name: "Kho lạ", source: "user", trusted: false }] });
    await mount(b);
    expect(b.catalog.fetch).not.toHaveBeenCalled();
    expect(host.textContent).toContain("chưa tin cậy trên máy này");
    await act(async () => btn("Xác nhận dấu vân tay")!.click());
    expect(host.querySelector<HTMLInputElement>("input[type=url]")!.value).toBe(URL1);
  });

  it("thêm danh mục: kiểm tra → hiện dấu vân tay → chỉ thêm khi người dùng bấm tin", async () => {
    const b = bridge({ allowed: true, allowUserCatalogs: true, catalogs: [] });
    await mount(b);
    await act(async () => btn("Thêm danh mục")!.click());
    const input = host.querySelector<HTMLInputElement>("input[type=url]")!;
    await act(async () => {
      const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, "value")!.set!;
      setter.call(input, "https://kho.vd.local/catalog.json");
      input.dispatchEvent(new Event("input", { bubbles: true }));
    });
    await act(async () => btn("Kiểm tra")!.click());
    for (let i = 0; i < 3; i++) await act(async () => new Promise((r) => setTimeout(r, 0)));
    expect(document.body.textContent).toContain("1234 5678 9ABC DEF0");
    expect(b.catalog.add).not.toHaveBeenCalled();
    await act(async () => [...document.querySelectorAll("button")].find((x) => x.textContent === "Tin khóa này và thêm")!.click());
    expect(b.catalog.add).toHaveBeenCalledWith("https://kho.vd.local/catalog.json", "k".repeat(43) + "=");
  });
});
