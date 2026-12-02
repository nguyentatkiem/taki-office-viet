import { execFileSync } from "node:child_process";
import { mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import JSZip from "jszip";
import { afterAll, describe, expect, it } from "vitest";
import { compareDocx, compareHtml, exportDocx, fillMergeFields, importDocx, mergeDocx, mergeFieldsIn, recordsFromTable, resolveRevisions, type CommentInfo } from "../src/index";

const tmp = mkdtempSync(path.join(os.tmpdir(), "docx-review-"));
afterAll(() => rmSync(tmp, { recursive: true, force: true }));

const hasSoffice = (() => {
  try {
    execFileSync("soffice", ["--version"], { stdio: "ignore" });
    return true;
  } catch {
    return false;
  }
})();

/** Chuyển bằng LibreOffice; trả về đường dẫn tệp kết quả. */
function libre(bytes: Uint8Array, name: string, to: string): string {
  const dir = mkdtempSync(path.join(tmp, "lo-"));
  const src = path.join(dir, name);
  writeFileSync(src, bytes);
  execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${dir}/profile`, "--convert-to", to, "--outdir", dir, src], { stdio: "ignore", timeout: 120000 });
  const out = readdirSync(dir).find((n) => n !== name && !n.startsWith("profile"));
  if (!out) throw new Error("LibreOffice không tạo tệp");
  return path.join(dir, out);
}

async function part(bytes: Uint8Array, name: string): Promise<string> {
  return (await (await JSZip.loadAsync(bytes)).file(name)?.async("string")) ?? "";
}

const comments: CommentInfo[] = [
  { id: "c1", author: "Lan Nguyễn", initials: "LN", date: "2026-01-15T10:24:00Z", text: "Cân nhắc kéo dài giai đoạn đào tạo thêm 1 tuần." },
  { id: "c2", author: "Minh Quân", initials: "MQ", date: "2026-01-15T11:00:00Z", text: "Đồng ý & sẽ cập nhật <lịch>.", parentId: "c1", done: true },
];
const commentHtml = `<h1>Kế hoạch</h1><p>Dự kiến <span data-comment-ids="c1">triển khai trong 8 tuần</span> với 4 giai đoạn.</p><p>Đoạn khác.</p>`;

describe("nhận xét (DOC-07)", () => {
  it("xuất comments.xml thật và đọc lại đúng người viết, nội dung, trả lời, đã giải quyết", async () => {
    const bytes = await exportDocx(commentHtml, { comments });
    const doc = await part(bytes, "word/document.xml");
    expect(doc).toMatch(/<w:commentRangeStart w:id="0"\/>/);
    expect(doc).toMatch(/<w:commentRangeEnd w:id="0"\/>/);
    expect(doc).toMatch(/<w:commentReference w:id="1"\/>/);
    expect(await part(bytes, "word/commentsExtended.xml")).toMatch(/w15:paraIdParent=/);
    const back = await importDocx(bytes);
    expect(back.comments.map((c) => [c.author, c.text, !!c.done])).toEqual([
      ["Lan Nguyễn", "Cân nhắc kéo dài giai đoạn đào tạo thêm 1 tuần.", false],
      ["Minh Quân", "Đồng ý & sẽ cập nhật <lịch>.", true],
    ]);
    expect(back.comments[1].parentId).toBe(back.comments[0].id);
    expect(back.html).toMatch(new RegExp(`<span data-comment-ids="${back.comments[0].id}[^"]*">triển khai trong 8 tuần</span>`));
    expect(back.warnings).not.toContain("comments");
  });

  it.skipIf(!hasSoffice)("LibreOffice hiển thị nhận xét (office:annotation)", async () => {
    const odt = libre(await exportDocx(commentHtml, { comments }), "nhan-xet.docx", "odt");
    const content = await (await JSZip.loadAsync(readFileSync(odt))).file("content.xml")!.async("string");
    expect(content).toContain("office:annotation");
    expect(content).toContain("Cân nhắc kéo dài");
  }, 120000);
});

const revHtml = `<p>Triển khai bộ ứng dụng <del data-author="Lan" data-date="2026-01-15T10:00:00Z">hiệu quả, ổn định</del><ins data-author="Lan" data-date="2026-01-15T10:00:00Z">hiện đại, phù hợp người Việt</ins> cho văn phòng.</p>`;

describe("theo dõi thay đổi (DOC-07)", () => {
  it("xuất w:ins/w:del và đọc lại thành mark có tác giả", async () => {
    const bytes = await exportDocx(revHtml);
    const doc = await part(bytes, "word/document.xml");
    expect(doc).toMatch(/<w:ins\b[^>]*w:author="Lan"/);
    expect(doc).toMatch(/<w:delText[^>]*>hiệu quả, ổn định<\/w:delText>/);
    const back = await importDocx(bytes);
    expect(back.html).toMatch(/<ins data-rev="\d+" data-author="Lan"[^>]*>hiện đại, phù hợp người Việt<\/ins>/);
    expect(back.html).toMatch(/<del data-rev="\d+" data-author="Lan"[^>]*>hiệu quả, ổn định<\/del>/);
  });

  it("chấp nhận / từ chối tất cả và từng mục", () => {
    expect(resolveRevisions(revHtml, "accept").replace(/<[^>]+>/g, "")).toBe("Triển khai bộ ứng dụng hiện đại, phù hợp người Việt cho văn phòng.");
    expect(resolveRevisions(revHtml, "reject").replace(/<[^>]+>/g, "")).toBe("Triển khai bộ ứng dụng hiệu quả, ổn định cho văn phòng.");
    const two = `<p><ins data-rev="1" data-author="A">X</ins><ins data-rev="2" data-author="B">Y</ins></p>`;
    expect(resolveRevisions(two, "reject", "1")).toBe(`<p><ins data-rev="2" data-author="B">Y</ins></p>`);
  });

  it("bản đã chấp nhận tất cả xuất ra văn bản sạch", async () => {
    const clean = await exportDocx(resolveRevisions(revHtml, "accept"));
    const doc = await part(clean, "word/document.xml");
    expect(doc).not.toMatch(/<w:(ins|del)\b/);
    expect((await importDocx(clean)).html).toContain("hiện đại, phù hợp người Việt cho văn phòng.");
  });

  it.skipIf(!hasSoffice)("LibreOffice đọc được tracked changes", async () => {
    const odt = libre(await exportDocx(revHtml), "thay-doi.docx", "odt");
    const content = await (await JSZip.loadAsync(readFileSync(odt))).file("content.xml")!.async("string");
    expect(content).toContain("text:tracked-changes");
    expect(content).toContain("text:changed-region");
  }, 120000);
});

describe("so sánh (DOC-07 · Compare)", () => {
  it("đánh dấu từ chèn/xóa, đoạn thêm/bớt; nguồn không đổi", async () => {
    const a = "<h1>Báo cáo</h1><p>Doanh thu đạt 12 tỷ đồng.</p><p>Đoạn bị xóa.</p>";
    const b = "<h1>Báo cáo</h1><p>Doanh thu đạt 15 tỷ đồng trong quý.</p><p>Đoạn mới thêm.</p>";
    const r = compareHtml(a, b, { author: "So sánh", date: "2026-01-01T00:00:00Z" });
    expect(r.html).toContain("<h1>Báo cáo</h1>");
    expect(r.html).toMatch(/<del [^>]*>12<\/del>/);
    expect(r.html).toMatch(/<ins [^>]*>15<\/ins>/);
    expect(r.html).toMatch(/<ins [^>]*> trong quý<\/ins>/);
    expect(r.stats.unchanged).toBe(1);
    const da = await exportDocx(a);
    const db = await exportDocx(b);
    const snapA = Buffer.from(da).toString("base64");
    const res = await compareDocx(da, db);
    expect(Buffer.from(da).toString("base64")).toBe(snapA);
    expect(await part(res.docx, "word/document.xml")).toMatch(/<w:ins\b/);
  });
});

describe("mục lục (DOC-08)", () => {
  const html = `<div data-toc="true" data-entries='[{"level":1,"text":"1. Mục tiêu"},{"level":2,"text":"1.1. Mục tiêu chung"},{"level":1,"text":"2. Nội dung & lịch"}]'></div><h1>1. Mục tiêu</h1><h2>1.1. Mục tiêu chung</h2><h1>2. Nội dung &amp; lịch</h1>`;
  it("ghi trường TOC thật có nội dung lưu sẵn", async () => {
    const doc = await part(await exportDocx(html), "word/document.xml");
    expect(doc).toContain('TOC \\o "1-3" \\h \\z \\u');
    expect(doc).toMatch(/<w:fldChar w:fldCharType="separate"\/>/);
    expect(doc).toContain("1.1. Mục tiêu chung");
    expect(doc).toContain("2. Nội dung &amp; lịch");
    expect(doc).not.toContain("");
    const back = await importDocx(await exportDocx(html));
    expect(back.warnings).not.toContain("fields");
  });
  it.skipIf(!hasSoffice)("LibreOffice hiển thị các mục", async () => {
    const txt = readFileSync(libre(await exportDocx(html), "muc-luc.docx", "txt:Text (encoded):UTF8"), "utf8");
    expect(txt).toContain("Mục lục");
    expect(txt.indexOf("1.1. Mục tiêu chung")).toBeGreaterThan(-1);
  }, 120000);
});

describe("trộn thư (DOC-08)", () => {
  const tpl = `<p>Kính gửi: <span data-merge="Họ tên">«Họ tên»</span></p><p>Công ty: <span data-merge="Công ty">«Công ty»</span></p>`;
  const records = recordsFromTable(["Họ tên", "Công ty"], [["Nguyễn Văn A", "An & Bình <JSC>"], ["Trần Thị Bé", "Minh An"], ["Lê C", ""], ["", ""]]);
  it("liệt kê trường và điền giá trị (thoát ký tự đặc biệt)", () => {
    expect(mergeFieldsIn(tpl)).toEqual(["Họ tên", "Công ty"]);
    expect(records).toHaveLength(3);
    const f = fillMergeFields(tpl, records[0]);
    expect(f.html).toContain("An &amp; Bình &lt;JSC&gt;");
    expect(fillMergeFields(tpl, records[2]).missing).toEqual(["Công ty"]);
  });
  it("một DOCX, mỗi bản ghi một trang", async () => {
    const r = await mergeDocx(tpl, records);
    expect(r.kind).toBe("docx");
    expect(r.missing).toEqual([{ index: 2, fields: ["Công ty"] }]);
    const doc = await part(r.bytes, "word/document.xml");
    expect((doc.match(/<w:br w:type="page"\/>/g) ?? []).length).toBe(2);
    const text = (await importDocx(r.bytes)).html;
    for (const n of ["Nguyễn Văn A", "Trần Thị Bé", "Lê C", "An &amp; Bình &lt;JSC&gt;"]) expect(text).toContain(n);
  });
  it("nhiều DOCX trong ZIP, tên tệp theo mẫu", async () => {
    const r = await mergeDocx(tpl, records, { mode: "multiple", fileNamePattern: "Thư mời - {Họ tên}" });
    const zip = await JSZip.loadAsync(r.bytes);
    expect(Object.keys(zip.files).sort()).toEqual(["Thư mời - Lê C.docx", "Thư mời - Nguyễn Văn A.docx", "Thư mời - Trần Thị Bé.docx"]);
  });
});
