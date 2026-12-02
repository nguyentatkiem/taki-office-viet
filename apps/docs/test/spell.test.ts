import { describe, expect, it } from "vitest";
import { checkText, placeTone, strictValid, suggest } from "../src/spell";

describe("chính tả tiếng Việt (VN-08)", () => {
  it("âm tiết tắc phải mang sắc/nặng", () => {
    expect(strictValid("viêt")).toBe(false);
    expect(strictValid("việt")).toBe(true);
    expect(strictValid("cuôc")).toBe(false);
    expect(strictValid("cuộc")).toBe(true);
    expect(strictValid("hoc")).toBe(false);
  });
  it("đặt dấu đúng chỗ, chấp nhận kiểu cũ hoà/thuỷ", () => {
    expect(placeTone("hoa", 2)).toBe("hòa");
    expect(placeTone("thuy", 3)).toBe("thủy");
    expect(placeTone("nguyên", 4)).toBe("nguyễn");
    expect(placeTone("quôc", 1)).toBe("quốc");
    expect(placeTone("giua", 4)).toBe("giữa".replace("ữ", "ũ"));
    expect(placeTone("đươc", 5)).toBe("được");
    expect(strictValid("hoà")).toBe(true);
    expect(strictValid("thuỷ")).toBe(true);
    expect(strictValid("hòa")).toBe(true);
    expect(strictValid("vịêt")).toBe(false);
  });
  it("gợi ý Viêt → Việt (giữ chữ hoa), cuôc → cuộc/cuốc", () => {
    expect(suggest("Viêt")[0]).toBe("Việt");
    expect(suggest("Viêt")).toContain("Viết");
    const s = suggest("cuôc");
    expect(s.slice(0, 2).sort()).toEqual(["cuốc", "cuộc"]);
  });
  it("không đánh dấu từ đúng, từ không dấu, viết tắt, số, email, URL", () => {
    expect(checkText("Học sinh hoc sinh đi học. CNTT và HTML, email a@b.vn, https://taki.vn, 12tr")).toEqual([]);
    const issues = checkText("Tôi yêu Viêt Nam và cuôc sống.");
    expect(issues.map((i) => i.word)).toEqual(["Viêt", "cuôc"]);
    expect(issues[0].from).toBe("Tôi yêu ".length);
  });
  it("bỏ qua / từ điển riêng", () => {
    expect(checkText("Viêt", { ignore: new Set(["viêt"]) })).toEqual([]);
  });
});
