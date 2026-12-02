// @vitest-environment happy-dom
// ORG-01: hồ sơ do tổ chức cấp hiện chỉ đọc; profile.locked tắt “Quản lý hồ sơ”.
import { act, createElement } from "react";
import { createRoot } from "react-dom/client";
import { afterEach, describe, expect, it } from "vitest";
import { NO_POLICY, parsePolicy } from "@taki/core";
import { setOrgPolicy } from "@taki/ui";
import { ProfileTool } from "../src/ProfileTool";
import { isOrgProfile, orgCompanyProfiles } from "../src/org";

(globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT: boolean }).IS_REACT_ACT_ENVIRONMENT = true;

const policy = (o: unknown) => parsePolicy(JSON.stringify(o));
afterEach(() => setOrgPolicy(NO_POLICY));

describe("hồ sơ của tổ chức", () => {
  it("ánh xạ sang CompanyProfile với id tiền tố org:", () => {
    const list = orgCompanyProfiles(policy({ profile: { profiles: [{ name: "Công ty TNHH Ví Dụ", taxCode: "0100000001" }, { id: "cn2", name: "Chi nhánh 2" }] } }));
    expect(list.map((p) => p.id)).toEqual(["org:org-1", "org:cn2"]);
    expect(list[0]).toMatchObject({ name: "Công ty TNHH Ví Dụ", taxCode: "0100000001", logo: null });
    expect(isOrgProfile(list[0].id)).toBe(true);
    expect(isOrgProfile("p1")).toBe(false);
  });

  it("ProfileTool: hồ sơ tổ chức đứng đầu, là mặc định khi người dùng chưa đặt; khóa → tắt Quản lý hồ sơ", async () => {
    setOrgPolicy(policy({ profile: { locked: true, profiles: [{ name: "Công ty TNHH Ví Dụ" }] } }));
    const store = { version: 1, defaultId: null, profiles: [{ id: "p1", version: 1, name: "Hồ sơ riêng", updatedAt: 1 }] };
    const writes: unknown[] = [];
    const host = { kv: { get: async () => store, set: async (_ns: string, v: unknown) => void writes.push(v) }, notify: () => undefined, setStatus: () => undefined } as never;
    const div = document.createElement("div");
    document.body.appendChild(div);
    const root = createRoot(div);
    await act(async () => root.render(createElement(ProfileTool, { host, active: true })));
    const sel = div.querySelector(".pr-profile-pick select") as HTMLSelectElement;
    const opts = [...sel.options].map((o) => o.textContent);
    expect(opts[1]).toContain("Công ty TNHH Ví Dụ");
    expect(opts[1]).toContain("của tổ chức");
    expect(sel.value).toBe("org:org-1");
    const manage = [...div.querySelectorAll("button")].find((b) => b.textContent?.includes("Quản lý hồ sơ")) as HTMLButtonElement;
    expect(manage.disabled).toBe(true);
    expect(writes).toEqual([]);
    await act(async () => root.unmount());
  });

  it("không có chính sách → như cũ", async () => {
    const store = { version: 1, defaultId: "p1", profiles: [{ id: "p1", version: 1, name: "Hồ sơ riêng", updatedAt: 1 }] };
    const host = { kv: { get: async () => store, set: async () => undefined }, notify: () => undefined, setStatus: () => undefined } as never;
    const div = document.createElement("div");
    const root = createRoot(div);
    await act(async () => root.render(createElement(ProfileTool, { host, active: true })));
    const sel = div.querySelector(".pr-profile-pick select") as HTMLSelectElement;
    expect([...sel.options].length).toBe(2);
    expect(sel.value).toBe("p1");
    await act(async () => root.unmount());
  });
});
