// Hồi quy cho các lỗi do review phát hiện (điền mẫu). Dữ liệu hư cấu.
import { execFileSync } from "node:child_process";
import { mkdtempSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { fillPptx, fillXlsx, listPlaceholders, type FieldDef } from "../src/index";

const TPL = path.resolve(__dirname, "../../../taki/templates");
const manifest = JSON.parse(readFileSync(path.join(TPL, "manifest.json"), "utf8")) as { templates: { id: string; file: string; fields: FieldDef[] }[] };
const fieldsOf = (id: string) => manifest.templates.find((t) => t.id === id)!.fields;
const read = (f: string) => new Uint8Array(readFileSync(path.join(TPL, f)));
const hasSoffice = (() => {
  try {
    execFileSync("soffice", ["--version"], { stdio: "ignore" });
    return true;
  } catch {
    return false;
  }
})();
function libreText(bytes: Uint8Array, ext: string): string {
  const dir = mkdtempSync(path.join(os.tmpdir(), "tf-lo2-"));
  const f = path.join(dir, `in.${ext}`);
  writeFileSync(f, bytes);
  execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${dir}/p`, "--convert-to", "pdf", "--outdir", dir, f], { stdio: "ignore", timeout: 120000 });
  const pdf = readdirSync(dir).find((n) => n.endsWith(".pdf"))!;
  return execFileSync("pdftotext", [path.join(dir, pdf), "-"]).toString();
}

const VALUES = {
  "company.name": "Công ty Hư Cấu $& Co",
  "company.taxCode": "0100123456",
  "company.signer": "Nguyễn Văn A",
  "doc.date": "31/12/2026",
  "report.month": "12/2026",
  "report.openingBalance": "1.250.000",
  "report.week": "Tuần 52",
  "report.department": "",
};

describe("XLSX: ô công thức không giữ giá trị tính sẵn của mẫu", () => {
  it("bỏ <v> ở mọi ô có <f>", async () => {
    const out = await fillXlsx(read("thu-chi.xlsx"), VALUES, { fields: fieldsOf("thu-chi") });
    const zip = await JSZip.loadAsync(out);
    for (const name of Object.keys(zip.files).filter((n) => /^xl\/worksheets\/sheet\d+\.xml$/.test(n))) {
      const xml = await zip.file(name)!.async("string");
      const cells = [...xml.matchAll(/<c\b[^>]*>(?:(?!<\/c>)[\s\S])*<f[\s>/](?:(?!<\/c>)[\s\S])*<\/c>/g)].map((m) => m[0]);
      expect(cells.length).toBeGreaterThan(0);
      for (const c of cells) expect(c).not.toMatch(/<v>/);
    }
    expect(await listPlaceholders(out, "xlsx")).toEqual([]);
  });
  it.skipIf(!hasSoffice)(
    "LibreOffice tính lại: số dư cuối kỳ = 1.250.000 + 85.000.000 − 22.300.000 = 63.950.000",
    async () => {
      const out = await fillXlsx(read("thu-chi.xlsx"), VALUES, { fields: fieldsOf("thu-chi") });
      const text = libreText(out, "xlsx").replace(/[.,\s]/g, "");
      expect(text).toContain("63950000");
    },
    180000,
  );
});

describe("PPTX báo cáo tuần: phòng ban trống không để lại dấu “·”", () => {
  it("phòng ban ở run/dòng riêng", async () => {
    const out = await fillPptx(read("bao-cao-tuan.pptx"), VALUES, {}, { fields: fieldsOf("bao-cao-tuan") });
    const slide = await (await JSZip.loadAsync(out)).file("ppt/slides/slide1.xml")!.async("string");
    expect(slide).toContain("Công ty Hư Cấu $&amp; Co");
    expect(slide).not.toMatch(/·\s*<\/a:t>/);
    expect(slide).not.toContain("Co ·");
  });
  it.skipIf(!hasSoffice)(
    "LibreOffice: không có dấu “·” thừa",
    async () => {
      const out = await fillPptx(read("bao-cao-tuan.pptx"), VALUES, {}, { fields: fieldsOf("bao-cao-tuan") });
      const text = libreText(out, "pptx");
      expect(text).toContain("Công ty Hư Cấu $& Co");
      expect(text).not.toMatch(/Co\s*·/);
    },
    180000,
  );
});
