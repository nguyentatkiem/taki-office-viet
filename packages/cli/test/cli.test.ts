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
