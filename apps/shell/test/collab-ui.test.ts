import { describe, expect, it } from "vitest";
import { chooseOpenModes, lockConfirm, lockText, presenceText } from "../src/renderer/collab";

const lock = { kind: "taki" as const, user: "Trần B", device: "KT-02", since: new Date().setHours(9, 12, 0, 0) };

describe("COLLAB-01 hộp thoại mở", () => {
  it("văn bản: tên, giờ, máy", () => {
    expect(lockText(lock)).toBe("Đang được Trần B sửa từ 09:12 (máy KT-02)");
    expect(lockText({ kind: "office", user: "Lê C" })).toBe("Đang được Lê C sửa (Microsoft Office)");
    expect(presenceText(lock)).toBe("Trần B đang sửa");
  });
  it("enforce ẩn 'Vẫn sửa'", () => {
    expect(lockConfirm("a.docx", { path: "/a.docx", lock, enforce: false }).buttons.map((b) => b.id)).toEqual(["readOnly", "copy", "edit"]);
    expect(lockConfirm("a.docx", { path: "/a.docx", lock, enforce: true }).buttons.map((b) => b.id)).toEqual(["readOnly", "copy"]);
  });
  it("chỉ hỏi tệp bị khóa; hủy bỏ tệp đó; không chấp nhận 'edit' khi enforce", async () => {
    const asked: string[] = [];
    const answers = ["readOnly", null, "edit"];
    const r = await chooseOpenModes(
      ["/tu-do.md", "/a.docx", "/b.docx", "/c.docx"],
      [
        { path: "/tu-do.md", lock: null, enforce: true },
        { path: "/a.docx", lock, enforce: true },
        { path: "/b.docx", lock, enforce: true },
        { path: "/c.docx", lock, enforce: true },
      ],
      async (req) => {
        asked.push(req.title);
        return answers.shift() ?? null;
      },
    );
    expect(asked.length).toBe(3);
    expect(r.paths).toEqual(["/tu-do.md", "/a.docx"]);
    expect(r.modes).toEqual({ "/a.docx": "readOnly" });
  });
});
