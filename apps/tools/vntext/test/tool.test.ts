import { describe, expect, it } from "vitest";
import { tool } from "../src/index";

describe("Công cụ tiếng Việt", () => {
  it("khai báo module đúng hợp đồng ToolModule", () => {
    expect(tool.id).toBe("vntext");
    expect(tool.capabilityIds).toEqual(["VN-05"]);
    expect(typeof tool.Component).toBe("function");
  });
});
