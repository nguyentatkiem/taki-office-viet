import { execSync } from "node:child_process";
import { chmodSync, existsSync, mkdtempSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { conversionInfo, findLibreOffice, runBuiltin, runLibreOffice } from "../src/main/legacy";

const FX = path.join(__dirname, "../../../packages/legacy-import/test/fixtures");
const hasLo = !!findLibreOffice();

describe("mở tệp cũ ở tiến trình Main", () => {
  it("tìm LibreOffice trong PATH, không có thì null", () => {
    const dir = mkdtempSync(path.join(os.tmpdir(), "taki-lo-path-"));
    const fake = path.join(dir, "soffice");
    writeFileSync(fake, "#!/bin/sh\n");
    chmodSync(fake, 0o755);
    expect(findLibreOffice({ PATH: dir }, "linux")).toMatch(/soffice$/);
    expect(findLibreOffice({ PATH: path.join(dir, "khong-co") }, "darwin")).toBe(existsSync("/Applications/LibreOffice.app/Contents/MacOS/soffice") ? "/Applications/LibreOffice.app/Contents/MacOS/soffice" : null);
  });
  it("chuyển bằng bộ có sẵn và mô tả mức chuyển đổi", async () => {
    const bytes = new Uint8Array(readFileSync(path.join(FX, "thu-chi.xls")));
    const r = await runBuiltin(bytes, "thu-chi.xls");
    expect(r.format).toBe("xlsx");
    const info = conversionInfo(r, "thu-chi.xls", "builtin");
    expect(info.fidelity).toContain("công thức");
    expect(info.libreOffice).toBe(hasLo);
  });
  it.skipIf(!hasLo)("LibreOffice (nếu có): chuyển DOC giữ định dạng, tệp gốc không bị chạm tới", async () => {
    const src = path.join(FX, "bao-gia.doc");
    const before = readFileSync(src);
    const r = await runLibreOffice(new Uint8Array(before), "bao-gia.doc");
    expect(r.format).toBe("docx");
    const xml = await (await JSZip.loadAsync(r.bytes)).file("word/document.xml")!.async("string");
    expect(xml).toContain("Máy tính xách tay văn phòng");
    expect(xml).toMatch(/<w:b\/>|<w:b w:val/);
    expect(readFileSync(src).equals(before)).toBe(true);
  }, 180000);
  it.skipIf(!hasLo || process.platform === "win32")("LibreOffice quá hạn: giết cả nhóm tiến trình, không còn soffice, thư mục tạm bị xóa", async () => {
    const before = new Set(readdirSync(os.tmpdir()).filter((n) => n.startsWith("taki-lo-")));
    const bytes = new Uint8Array(readFileSync(path.join(FX, "bao-gia.doc")));
    // Tiến trình LibreOffice của lần chạy KHÁC (test/E2E song song) không tính: chỉ xét dòng mới xuất hiện.
    const own = (l: string) => /^\S*(soffice(\.bin)?|oosplash)\s.*UserInstallation=\S*taki-lo-/.test(l);
    const psBefore = new Set(execSync("ps -eo args").toString().split("\n").filter(own));
    // 50 ms: LibreOffice không thể xong kịp kể cả khi máy nhanh/đã nạp sẵn (300 ms từng đua với lần chuyển thật ~400 ms).
    await expect(runLibreOffice(bytes, "bao-gia.doc", 50)).rejects.toMatchObject({ detail: "legacy.timeout" });
    const ps = execSync("ps -eo args").toString();
    // Chỉ dòng lệnh của chính tiến trình soffice/oosplash (đối số đầu là tệp chạy), không phải shell chứa chữ "soffice".
    expect(ps.split("\n").filter((l) => own(l) && !psBefore.has(l))).toEqual([]);
    await new Promise((r) => setTimeout(r, 1500));
    expect(readdirSync(os.tmpdir()).filter((n) => n.startsWith("taki-lo-") && !before.has(n))).toEqual([]);
  }, 60000);
});
