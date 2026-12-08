// Chữ màu tự động trên ô có nền: giao diện tối không được làm chữ sáng chìm vào nền sáng. Dữ liệu hư cấu.
import { describe, expect, it } from "vitest";
import type { CellModel } from "@taki/xlsx-gateway";
import { applyCf, autoInk, cellStyle, fillLuminance } from "../src/Grid";

describe("fillLuminance", () => {
  it("đọc #RGB, #RRGGBB, #RRGGBBAA và rgb()", () => {
    expect(fillLuminance("#fff")).toBeCloseTo(1);
    expect(fillLuminance("#000000")).toBeCloseTo(0);
    expect(fillLuminance("#FFFFFF80")).toBeCloseTo(1);
    expect(fillLuminance("rgb(255, 255, 255)")).toBeCloseTo(1);
    expect(fillLuminance("rgba(0,0,0,0.5)")).toBeCloseTo(0);
  });
  it("không đọc được → null", () => {
    expect(fillLuminance("transparent")).toBeNull();
    expect(fillLuminance("#12")).toBeNull();
    expect(fillLuminance("rgb(300, 0, 0)")).toBeNull();
  });
});

describe("autoInk", () => {
  it("nền sáng (dòng xen kẽ, dòng tổng) → chữ tối", () => {
    expect(autoInk("#F1F8F4")).toBe("#1d1d1b");
    expect(autoInk("#DDEFE4")).toBe("#1d1d1b");
    expect(autoInk("#FFFF00")).toBe("#1d1d1b");
  });
  it("nền tối hoặc không có nền → giữ màu của giao diện", () => {
    expect(autoInk("#1F7A4D")).toBeUndefined();
    expect(autoInk("#14213D")).toBeUndefined();
    expect(autoInk(undefined)).toBeUndefined();
    expect(autoInk("var(--x)")).toBeUndefined();
  });
});

describe("style ô trong lưới", () => {
  it("ô nền sáng không đặt màu chữ → chữ tối; ô đã đặt màu chữ giữ nguyên; nền tối → màu giao diện", () => {
    expect(cellStyle({ v: "Tổng", t: "s", style: { fill: "#DDEFE4", bold: true } }, 1).color).toBe("#1d1d1b");
    expect(cellStyle({ v: "Tiêu đề", t: "s", style: { fill: "#1F7A4D", color: "#FFFFFF" } }, 1).color).toBe("#FFFFFF");
    expect(cellStyle({ v: "Đỏ", t: "s", style: { fill: "#F1F8F4", color: "#C00000" } }, 1).color).toBe("#C00000");
    expect(cellStyle({ v: 5, t: "n", style: { fill: "#1F7A4D" } }, 1).color).toBeUndefined();
    expect(cellStyle({ v: 5, t: "n" }, 1).color).toBeUndefined();
  });

  it("định dạng có điều kiện: nền mới tính lại chữ tự động, màu chữ của quy tắc hoặc của ô được giữ", () => {
    const plain: CellModel = { v: 1, t: "n" };
    expect(applyCf(cellStyle(plain, 1), { fill: "#FFC7CE" }, plain).color).toBe("#1d1d1b");
    expect(applyCf(cellStyle(plain, 1), { fill: "#FFC7CE", color: "#9C0006" }, plain).color).toBe("#9C0006");
    const lightCell: CellModel = { v: 1, t: "n", style: { fill: "#F1F8F4" } };
    expect(applyCf(cellStyle(lightCell, 1), { fill: "#203864" }, lightCell).color).toBeUndefined();
    const colored: CellModel = { v: 1, t: "n", style: { color: "#0070C0" } };
    expect(applyCf(cellStyle(colored, 1), { fill: "#FFEB9C" }, colored).color).toBe("#0070C0");
  });
});
