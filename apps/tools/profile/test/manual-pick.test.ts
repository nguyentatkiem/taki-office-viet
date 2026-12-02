// @vitest-environment happy-dom
// Hồi quy: chọn "— Nhập tay —" ở bước chọn mẫu không được bật lại hồ sơ mặc định.
import { act, createElement } from "react";
import { createRoot } from "react-dom/client";
import { describe, expect, it } from "vitest";
import { ProfileTool } from "../src/ProfileTool";

(globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT: boolean }).IS_REACT_ACT_ENVIRONMENT = true;

describe("ProfileTool — chọn Nhập tay", () => {
  it("giữ lựa chọn Nhập tay khi đã có hồ sơ mặc định", async () => {
    const store = { version: 1, defaultId: "p1", profiles: [{ id: "p1", version: 1, name: "Công ty Hư Cấu", updatedAt: "2026-01-01" }] };
    const host = {
      kv: { get: async () => store, set: async () => undefined },
      notify: () => undefined,
      setStatus: () => undefined,
    } as never;
    const div = document.createElement("div");
    document.body.appendChild(div);
    const root = createRoot(div);
    await act(async () => {
      root.render(createElement(ProfileTool, { host, active: true }));
    });
    const sel = div.querySelector(".pr-profile-pick select") as HTMLSelectElement;
    expect(sel.value).toBe("p1");
    await act(async () => {
      sel.value = "";
      sel.dispatchEvent(new Event("change", { bubbles: true }));
    });
    expect((div.querySelector(".pr-profile-pick select") as HTMLSelectElement).value).toBe("");
    await act(async () => root.unmount());
  });
});
