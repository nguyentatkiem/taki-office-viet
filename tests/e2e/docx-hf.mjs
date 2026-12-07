#!/usr/bin/env node
// E2E Word: lưu đè giữ định dạng gốc + đầu trang/chân trang/số trang (DOC-05).
// Chạy: npm run build:all && xvfb-run -a node tests/e2e/docx-hf.mjs
import { execFileSync } from "node:child_process";
import { existsSync, mkdirSync, mkdtempSync, readdirSync, readFileSync, statSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { createRequire } from "node:module";
import { KEY } from "./keys.mjs";

// Kiểm thử gửi đường dẫn trực tiếp (không qua hộp thoại Mở): bật móc cấp quyền — chỉ có tác dụng ở bản chưa đóng gói.
process.env.TAKI_E2E_GRANT_ALL ??= "1";

const require = createRequire(import.meta.url);
const { _electron: electron } = require("playwright");
const JSZip = require("jszip");
const { AlignmentType, Document, Footer, FootnoteReferenceRun, Header, HorizontalPositionRelativeFrom, ImageRun, Packer, VerticalPositionRelativeFrom, PageNumber, PageOrientation, Paragraph, Table, TableCell, TableRow, TextRun, WidthType } = require("docx");
const zlib = require("node:zlib");
const { randomBytes } = require("node:crypto");
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const shots = path.join(root, "tests/e2e/.tmp/docx-hf");
mkdirSync(shots, { recursive: true });
// DOCS_WORK: thư mục làm việc có tên tự nhiên khi chụp ảnh cho hướng dẫn (đường dẫn hiện trên thanh trạng thái).
const work = process.env.DOCS_WORK ? (mkdirSync(process.env.DOCS_WORK, { recursive: true }), process.env.DOCS_WORK) : mkdtempSync(path.join(os.tmpdir(), "taki-dhf-"));
const saveDir = path.join(work, "out");
mkdirSync(saveDir);
const printDir = path.join(work, "in");
mkdirSync(printDir);
let failed = 0;
const check = (name, cond, extra = "") => {
  console.log(`${cond ? "PASS" : "FAIL"}  ${name}${extra ? " — " + extra : ""}`);
  if (!cond) failed++;
};
const hasSoffice = (() => {
  try {
    execFileSync("soffice", ["--version"], { stdio: "ignore" });
    return true;
  } catch {
    return false;
  }
})();
function pdfPageSizes(file) {
  const out = execFileSync("pdfinfo", ["-f", "1", "-l", "999", file]).toString();
  return [...out.matchAll(/Page\s+\d+ size:\s+([\d.]+) x ([\d.]+)/g)].map((m) => [Math.round(Number(m[1])), Math.round(Number(m[2]))]);
}
function pageText(file, n) {
  return execFileSync("pdftotext", ["-f", String(n), "-l", String(n), "-layout", file, "-"]).toString();
}
/** PNG nhiễu (khó nén) cỡ ~bytes — để HTML in vượt xa giới hạn ~2 MB của URL data:. */
function noisePng(w, h) {
  const raw = Buffer.alloc((w * 3 + 1) * h);
  for (let y = 0; y < h; y++) randomBytes(w * 3).copy(raw, y * (w * 3 + 1) + 1);
  const chunk = (type, data) => {
    const len = Buffer.alloc(4);
    len.writeUInt32BE(data.length);
    const td = Buffer.concat([Buffer.from(type), data]);
    const crc = Buffer.alloc(4);
    crc.writeUInt32BE(zlib.crc32(td) >>> 0);
    return Buffer.concat([len, td, crc]);
  };
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(w, 0);
  ihdr.writeUInt32BE(h, 4);
  ihdr[8] = 8;
  ihdr[9] = 2;
  return Buffer.concat([Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), chunk("IHDR", ihdr), chunk("IDAT", zlib.deflateSync(raw)), chunk("IEND", Buffer.alloc(0))]);
}
/** EMF tối thiểu (dữ liệu hư cấu): hình chữ nhật tô xanh + chữ "EMF OK". */
function tinyEmf() {
  const recs = [];
  const rec = (type, ints) => {
    const b = Buffer.alloc(8 + ints.length * 4);
    b.writeUInt32LE(type, 0);
    b.writeUInt32LE(b.length, 4);
    ints.forEach((v, i) => b.writeInt32LE(v | 0, 8 + i * 4));
    recs.push(b);
  };
  const hdr = Buffer.alloc(88);
  hdr.writeUInt32LE(1, 0);
  hdr.writeUInt32LE(88, 4);
  [0, 0, 299, 99, 0, 0, 7900, 2600].forEach((v, i) => hdr.writeInt32LE(v, 8 + i * 4));
  hdr.writeUInt32LE(0x464d4520, 40);
  hdr.writeUInt32LE(0x10000, 44);
  recs.push(hdr);
  rec(39, [1, 0, 0x00c08000 & 0xffffff, 0]); // cọ xanh
  rec(37, [1]);
  rec(43, [5, 5, 120, 90]);
  const text = "EMF OK";
  const codes = [...text].map((c) => c.charCodeAt(0));
  const words = [];
  for (let i = 0; i < codes.length; i += 2) words.push(codes[i] | ((codes[i + 1] ?? 0) << 16));
  rec(84, [0, 0, 300, 100, 1, 0, 0, 140, 40, text.length, 76, 0, 0, 0, 0, 0, 0, ...words]);
  rec(14, [0, 0, 0]);
  const out = Buffer.concat(recs);
  // Tiêu đề đầy đủ (số byte, số bản ghi, số handle, cỡ thiết bị) — LibreOffice từ chối EMF thiếu các trường này.
  out.writeUInt32LE(out.length, 48);
  out.writeUInt32LE(recs.length, 52);
  out.writeUInt16LE(2, 56);
  [1024, 768, 320, 240].forEach((v, i) => out.writeInt32LE(v, 72 + i * 4));
  return out;
}

/**
 * WMF "chạy chậm" (dữ liệu hư cấu): 199 000 bản ghi CREATEBRUSHINDIRECT không xóa — bảng đối tượng phình, mỗi bản ghi
 * dò ô trống tuyến tính → vòng lặp bản ghi chạy hết ngân sách 1,5 s/ảnh. `seed` đổi màu → nội dung (khóa) khác nhau.
 */
function slowWmf(seed, n = 199000) {
  const rec = 14;
  const b = Buffer.alloc(22 + 18 + n * rec + 6);
  b.writeUInt32LE(0x9ac6cdd7, 0);
  b.writeInt16LE(1000, 10);
  b.writeInt16LE(1000, 12);
  b.writeUInt16LE(1440, 14);
  let o = 22;
  b.writeUInt16LE(1, o);
  b.writeUInt16LE(9, o + 2);
  b.writeUInt16LE(0x300, o + 4);
  o += 18;
  for (let i = 0; i < n; i++) {
    b.writeUInt32LE(7, o);
    b.writeUInt16LE(0x02fc, o + 4);
    b.writeUInt32LE(((i * 2654435761 + seed) >>> 0) & 0xffffff, o + 8);
    o += rec;
  }
  b.writeUInt32LE(3, o);
  return b;
}

/** Thay các ảnh PNG của thân (theo thứ tự trong văn bản) bằng các siêu tệp cho trước: [dữ liệu, "emf" | "wmf"]. */
async function pngsToMetafiles(buf, files) {
  const z = await JSZip.loadAsync(buf);
  // Theo thứ tự xuất hiện trong document.xml (tên tệp media của thư viện là ngẫu nhiên).
  const docXml = await z.file("word/document.xml").async("string");
  const relXml = await z.file("word/_rels/document.xml.rels").async("string");
  const pngs = [...docXml.matchAll(/r:embed="([^"]+)"/g)]
    .map((m) => new RegExp(`Id="${m[1]}"[^>]*Target="([^"]+)"`).exec(relXml)?.[1] ?? new RegExp(`Target="([^"]+)"[^>]*Id="${m[1]}"`).exec(relXml)?.[1])
    .filter((t) => t && /\.png$/.test(t))
    .map((t) => `word/${t.replace(/^\/?word\//, "")}`)
    .filter((n, i, a) => a.indexOf(n) === i && z.file(n));
  const rename = new Map();
  pngs.forEach((n, i) => {
    const [data, ext] = files[i % files.length];
    z.remove(n);
    const next = n.replace(/\.png$/, `.${ext}`);
    z.file(next, data);
    rename.set(n.slice(5), next.slice(5));
  });
  for (const n of Object.keys(z.files).filter((x) => /\.rels$/.test(x))) z.file(n, (await z.file(n).async("string")).replace(/Target="([^"]*media\/[^"]*\.png)"/g, (m, t) => (rename.has(t) ? `Target="${rename.get(t)}"` : m)));
  const ct = await z.file("[Content_Types].xml").async("string");
  z.file("[Content_Types].xml", ct.replace("<Default ", '<Default Extension="emf" ContentType="image/x-emf"/><Default Extension="wmf" ContentType="image/x-wmf"/><Default '));
  return z.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
}

/** Đổi mọi ảnh PNG trong gói thành EMF (đổi tên tệp, quan hệ và kiểu nội dung). */
async function pngToEmf(buf) {
  const z = await JSZip.loadAsync(buf);
  const emf = tinyEmf();
  for (const n of Object.keys(z.files).filter((x) => /^word\/media\/.*\.png$/.test(x))) {
    z.remove(n);
    z.file(n.replace(/\.png$/, ".emf"), emf);
  }
  for (const n of Object.keys(z.files).filter((x) => /\.rels$/.test(x))) z.file(n, (await z.file(n).async("string")).replace(/(Target="[^"]*media\/[^"]*)\.png"/g, '$1.emf"'));
  const ct = await z.file("[Content_Types].xml").async("string");
  z.file("[Content_Types].xml", ct.replace("<Default ", '<Default Extension="emf" ContentType="image/x-emf"/><Default '));
  return z.generateAsync({ type: "nodebuffer" });
}
function pdfText(file) {
  return execFileSync("pdftotext", ["-layout", file, "-"]).toString();
}
function librePdf(file) {
  const dir = mkdtempSync(path.join(os.tmpdir(), "taki-lo-"));
  const od = path.join(dir, "out");
  for (let i = 0; i < 2 && !(existsSync(od) && readdirSync(od).length); i++) {
    try {
      execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${dir}/profile`, "--convert-to", "pdf", "--outdir", od, file], { stdio: "ignore", timeout: 120000 });
    } catch {
      /* thử lại */
    }
  }
  const f = existsSync(od) ? readdirSync(od)[0] : null;
  return f ? pdfText(path.join(od, f)) : "";
}
async function part(file, name) {
  return (await (await JSZip.loadAsync(readFileSync(file))).file(name)?.async("string")) ?? "";
}

// ---- Tệp hư cấu: chữ Times New Roman 13 pt màu đỏ, header căn phải màu xám, footer "Trang X/Y" ----
const run = (text, extra = {}) => new TextRun({ text, font: "Times New Roman", size: 26, ...extra });
const body = [
  new Paragraph({ children: [run("Công ty ", { bold: true, color: "C00000" }), run("TNHH Ví Dụ", { italics: true, color: "1F4E9C" }), run(" báo cáo quý IV.")], spacing: { line: 360 } }),
  ...Array.from({ length: 70 }, (_, i) => new Paragraph({ children: [run(`Nội dung hư cấu dòng ${i + 1}.`)] })),
];
const fixture = path.join(work, "Báo cáo quý.docx");
writeFileSync(
  fixture,
  await Packer.toBuffer(
    new Document({
      sections: [
        {
          headers: { default: new Header({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [run("CÔNG TY TNHH VÍ DỤ", { size: 20, color: "808080" })] })] }) },
          footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [run("Trang ", { size: 20 }), new TextRun({ children: [PageNumber.CURRENT] }), run("/", { size: 20 }), new TextRun({ children: [PageNumber.TOTAL_PAGES] })] })] }) },
          children: body,
        },
      ],
    }),
  ),
);
const origDoc = await part(fixture, "word/document.xml");

const env = { ...process.env, TAKI_USER_DATA: path.join(work, "ud"), TAKI_MULTI_INSTANCE: "1", TAKI_E2E_SAVE_DIR: saveDir, TAKI_E2E_PRINT_DIR: printDir };
const app = await electron.launch({ executablePath: require("electron"), args: [root, "--no-sandbox", "--use-mock-keychain"], env });
const page = await app.firstWindow();
const errors = [];
page.on("pageerror", (e) => errors.push(e.message));
await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].setContentSize(1440, 900));
const menu = (c) => app.evaluate(({ BrowserWindow }, cmd) => BrowserWindow.getAllWindows()[0].webContents.send("taki:event", { type: "menu", command: cmd }), c);
const openPaths = (p) => app.evaluate(({ BrowserWindow }, ps) => BrowserWindow.getAllWindows()[0].webContents.send("taki:event", { type: "open-paths", paths: ps }), p);
const view = () => page.locator("section.sh-view:not([hidden])");
async function confirmSave() {
  await page.waitForTimeout(400);
  const goOn = page.locator(".tk-modal button", { hasText: "Vẫn lưu" });
  if (await goOn.count()) await goOn.click();
  await page.waitForTimeout(1500);
}

try {
  await page.waitForSelector(".hm-cards", { timeout: 20000 });

  // ---- 1) Mở tệp có sẵn: header/footer hiện trong khung trang ----
  await openPaths([fixture]);
  const pm = view().locator(".ProseMirror");
  await pm.waitFor({ timeout: 20000 });
  const band = view().locator(".dx-hf-band.is-header");
  await band.waitFor();
  check("Đầu trang gốc hiện trong khung trang", ((await band.textContent()) ?? "").includes("CÔNG TY TNHH VÍ DỤ"));
  const fband = view().locator(".dx-hf-slot.is-footer .dx-hf-band");
  check("Chân trang hiện số trang thật (Trang N/N)", /Trang \d+\/\d+/.test((await fband.textContent()) ?? ""), await fband.textContent());
  check("Không còn cảnh báo 'header/footer sẽ không giữ'", !(await view().locator(".tk-banner", { hasText: "không giữ chúng khi lưu" }).count()));
  await page.screenshot({ path: path.join(shots, "mo-tep.png") });

  // ---- 2) Sửa một chữ trong đoạn đầu ----
  await pm.locator("p", { hasText: "báo cáo quý IV" }).first().click();
  await page.keyboard.press(KEY.lineEnd);
  await page.keyboard.type(" Đã duyệt");

  // ---- 3) Bấm đúp đầu trang → sửa ----
  await band.dblclick();
  const dlg = page.locator(".tk-modal", { hasText: "Đầu trang và chân trang" });
  await dlg.waitFor();
  const headerTa = dlg.locator("fieldset", { hasText: "Đầu trang" }).first().locator("textarea");
  check("Hộp thoại hiện chữ đầu trang gốc", (await headerTa.inputValue()) === "CÔNG TY TNHH VÍ DỤ");
  await headerTa.fill("CÔNG TY CỔ PHẦN VÍ DỤ");
  await page.screenshot({ path: path.join(shots, "hop-thoai.png") });
  // DOCS=1: cập nhật ảnh trong hướng dẫn sử dụng.
  if (process.env.DOCS) await page.screenshot({ path: path.join(root, "docs/images/108-word-dau-chan-trang.png") });
  await dlg.locator("button", { hasText: "Áp dụng" }).click();
  check("Khung trang cập nhật đầu trang mới", ((await band.textContent()) ?? "").includes("CỔ PHẦN"));

  // ---- 4) Lưu đè ----
  await menu("save");
  await confirmSave();
  const saved = await part(fixture, "word/document.xml");
  check("Đã lưu chữ mới", saved.includes("Đã duyệt"));
  const p0 = /<w:p\b(?:(?!<\/w:p>)[\s\S])*?Đã duyệt[\s\S]*?<\/w:p>/.exec(saved)?.[0] ?? "";
  check("Đoạn đã sửa giữ màu đỏ và Times New Roman 13 pt của run gốc", /<w:color w:val="C00000"\/>/.test(p0) && /w:ascii="Times New Roman"/.test(p0) && /<w:sz w:val="26"\/>/.test(p0));
  check("Đoạn đã sửa giữ giãn dòng gốc", p0.includes('<w:spacing w:line="360"/>'));
  const origParas = [...origDoc.matchAll(/<w:p\b[^>]*>(?:(?!<\/w:p>)[\s\S])*?Nội dung hư cấu dòng \d+\.[\s\S]*?<\/w:p>/g)].map((m) => m[0]);
  const savedParas = [...saved.matchAll(/<w:p\b[^>]*>(?:(?!<\/w:p>)[\s\S])*?Nội dung hư cấu dòng \d+\.[\s\S]*?<\/w:p>/g)].map((m) => m[0]);
  check("70 đoạn không sửa giữ nguyên XML gốc", origParas.length === 70 && origParas.every((p, i) => p === savedParas[i]));
  const zip = await JSZip.loadAsync(readFileSync(fixture));
  const hPath = Object.keys(zip.files).find((n) => /^word\/header\d*\.xml$/.test(n));
  const hx = hPath ? await zip.file(hPath).async("string") : "";
  check("Đầu trang lưu chữ mới, giữ màu xám gốc", hx.includes("CÔNG TY CỔ PHẦN VÍ DỤ") && hx.includes('w:val="808080"'));
  if (hasSoffice) {
    const t = librePdf(fixture);
    check("LibreOffice: đầu trang mới + 'Trang 1/N' + chữ đã sửa", t.includes("CÔNG TY CỔ PHẦN VÍ DỤ") && /Trang 1\s*\/\s*\d/.test(t) && t.includes("Đã duyệt"));
  }

  // ---- 4b) Sửa tiếp rồi lưu lần 2 (sau lần lưu đầu, shell thay đối tượng tài liệu): vẫn giữ định dạng gốc ----
  await pm.locator("p", { hasText: "Nội dung hư cấu dòng 5." }).first().click();
  await page.keyboard.press(KEY.lineEnd);
  await page.keyboard.type(" Lần hai");
  await menu("save");
  await confirmSave();
  const saved2 = await part(fixture, "word/document.xml");
  check("Lưu lần 2: có chữ mới của lần 2 và lần 1", saved2.includes("Lần hai") && saved2.includes("Đã duyệt"));
  const savedParas2 = [...saved2.matchAll(/<w:p\b[^>]*>(?:(?!<\/w:p>)[\s\S])*?Nội dung hư cấu dòng \d+\.[\s\S]*?<\/w:p>/g)].map((m) => m[0]);
  const untouched = origParas.filter((p, i) => p === savedParas2[i]);
  check(
    "Lưu lần 2: 69 đoạn không sửa vẫn giữ nguyên XML gốc (byte)",
    savedParas2.length === 70 && origParas.every((p, i) => (p.includes(">Nội dung hư cấu dòng 5.<") ? true : p === savedParas2[i])),
    `${untouched.length}/70`,
  );
  const p5 = savedParas2.find((p) => p.includes("Lần hai")) ?? "";
  const o5 = origParas.find((p) => p.includes(">Nội dung hư cấu dòng 5.<")) ?? "";
  const pPrOf = (x) => /<w:pPr>[\s\S]*?<\/w:pPr>/.exec(x)?.[0] ?? "";
  check("Lưu lần 2: đoạn vừa sửa giữ pPr gốc", pPrOf(p5) === pPrOf(o5), pPrOf(p5).slice(0, 120));
  const p1b = /<w:p\b(?:(?!<\/w:p>)[\s\S])*?Đã duyệt[\s\S]*?<\/w:p>/.exec(saved2)?.[0] ?? "";
  check("Lưu lần 2: đoạn sửa ở lần 1 vẫn giữ màu đỏ/Times New Roman 13 pt", /<w:color w:val="C00000"\/>/.test(p1b) && /w:ascii="Times New Roman"/.test(p1b) && /<w:sz w:val="26"\/>/.test(p1b));

  // ---- 5) Xuất PDF có đầu/chân trang ----
  await menu("export-pdf");
  await page.waitForTimeout(3000);
  const pdfOut = readdirSync(saveDir).find((n) => n.endsWith(".pdf"));
  if (pdfOut) {
    const t = pdfText(path.join(saveDir, pdfOut));
    const pages = Number(/Pages:\s+(\d+)/.exec(execFileSync("pdfinfo", [path.join(saveDir, pdfOut)]).toString())?.[1]);
    check("PDF xuất: mỗi trang có đầu trang và số trang", pages >= 2 && t.includes("CÔNG TY CỔ PHẦN VÍ DỤ") && t.includes(`Trang 1/${pages}`) && t.includes(`Trang ${pages}/${pages}`), `${pages} trang`);
  } else check("PDF xuất được", false, readdirSync(saveDir).join(","));

  // ---- 5b) Hộp văn bản chỉ đọc; dán bản sao một đoạn → bản dán không mang mã khối gốc ----
  {
    const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
    const z = new JSZip();
    z.file("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
    z.file("_rels/.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
    z.file("word/document.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${W}><w:body><w:p><w:r><w:t>Đoạn đầu</w:t></w:r></w:p><w:p><w:r><w:t xml:space="preserve">Có hộp </w:t></w:r><w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:100pt;height:40pt"><v:textbox><w:txbxContent><w:p><w:r><w:t>Chữ trong hộp</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`);
    const tbFile = path.join(work, "Có hộp văn bản.docx");
    writeFileSync(tbFile, await z.generateAsync({ type: "nodebuffer" }));
    await openPaths([tbFile]);
    const lockedEl = view().locator(".dx-locked");
    await lockedEl.waitFor({ timeout: 20000 });
    check("Chữ hộp văn bản hiện khối chỉ đọc", (await lockedEl.getAttribute("contenteditable")) === "false" && ((await lockedEl.textContent()) ?? "").includes("Chữ trong hộp"));
    const first = view().locator(".ProseMirror p", { hasText: "Đoạn đầu" }).first();
    await first.click();
    await page.keyboard.press(KEY.lineEnd);
    // Dán HTML chép từ chính tài liệu (có data-tk-id của đoạn gốc) qua sự kiện paste thật của trình soạn.
    await view().locator(".ProseMirror").evaluate((pm, html) => {
      const dt = new DataTransfer();
      dt.setData("text/html", html);
      dt.setData("text/plain", "Đoạn đầu");
      pm.dispatchEvent(new ClipboardEvent("paste", { clipboardData: dt, bubbles: true, cancelable: true }));
    }, `<p data-tk-id="${await first.getAttribute("data-tk-id")}">Đoạn đầu</p><p data-tk-id="${await first.getAttribute("data-tk-id")}">Đoạn đầu dán</p>`);
    await page.waitForTimeout(300);
    const ids = await view().locator(".ProseMirror p", { hasText: "Đoạn đầu" }).evaluateAll((els) => els.map((e) => e.getAttribute("data-tk-id")));
    check("Bản dán không mang mã khối của đoạn gốc", ids.length >= 2 && ids.filter((x) => x).length === 1, JSON.stringify(ids));
    await menu("save");
    await confirmSave();
    const tbXml = await part(tbFile, "word/document.xml");
    check("Lưu: hộp văn bản còn nguyên, không nhân đôi chữ hộp", (tbXml.match(/Chữ trong hộp/g) ?? []).length === 1 && tbXml.includes("<w:txbxContent>"));
  }

  // ---- 6) Tài liệu mới: Chèn → Số trang → mẫu 'Trang 1/5', khác ở trang đầu ----
  await menu("new-docx");
  const pm2 = view().locator(".ProseMirror");
  await pm2.waitFor({ timeout: 15000 });
  await view().locator(".dx-rtab", { hasText: "Chèn" }).first().click();
  await view().locator("button", { hasText: "Số trang" }).first().click();
  const dlg2 = page.locator(".tk-modal", { hasText: "Đầu trang và chân trang" });
  await dlg2.waitFor();
  await dlg2.locator("fieldset", { hasText: "Chân trang" }).first().locator('select[aria-label="Mẫu nhanh"]').selectOption("1");
  await dlg2.locator("label", { hasText: "Khác ở trang đầu" }).locator("input").check();
  await dlg2.locator(".dx-hf-group", { hasText: "Trang đầu" }).locator("fieldset", { hasText: "Chân trang" }).locator("textarea").fill("Trang bìa");
  await dlg2.locator("button", { hasText: "Áp dụng" }).click();
  await pm2.click();
  for (let i = 0; i < 45; i++) {
    await page.keyboard.type(`Dòng ${i + 1} của tài liệu mới.`);
    await page.keyboard.press("Enter");
  }
  await page.waitForTimeout(600);
  check("Khung trang: chân trang trang 1 là 'Trang bìa', trang cuối 'Trang N/N'", ((await view().locator(".dx-pageline .dx-hf-mini.is-footer").first().textContent()) ?? "").includes("Trang bìa") && /Trang (\d+)\/\1/.test((await view().locator(".dx-hf-slot.is-footer .dx-hf-band").textContent()) ?? ""));
  await menu("save");
  await confirmSave();
  const newDoc = readdirSync(saveDir).find((n) => n.endsWith(".docx"));
  if (newDoc && hasSoffice) {
    const t = librePdf(path.join(saveDir, newDoc));
    check("LibreOffice: tài liệu mới có 'Trang bìa' ở trang 1 và 'Trang 2/N' ở trang 2", t.includes("Trang bìa") && /Trang 2\s*\/\s*\d/.test(t));
  } else check("Lưu tài liệu mới", !!newDoc);
  await page.screenshot({ path: path.join(shots, "tai-lieu-moi.png") });
  const before = new Set(readdirSync(saveDir));
  await menu("export-pdf");
  await page.waitForTimeout(4000);
  const pdf2 = readdirSync(saveDir).find((n) => n.endsWith(".pdf") && !before.has(n)) ?? readdirSync(saveDir).filter((n) => n.endsWith(".pdf")).pop();
  if (pdf2) {
    const f = path.join(saveDir, pdf2);
    const p1 = execFileSync("pdftotext", ["-f", "1", "-l", "1", "-layout", f, "-"]).toString();
    const p2 = execFileSync("pdftotext", ["-f", "2", "-l", "2", "-layout", f, "-"]).toString();
    check("PDF xuất: trang 1 dùng chân trang riêng, trang 2 'Trang 2/N'", p1.includes("Trang bìa") && !/Trang 1\//.test(p1) && /Trang 2\/\d/.test(p2), `${p1.slice(-80)} | ${p2.slice(-60)}`);
  } else check("PDF tài liệu mới xuất được", false);

  // ---- 7) Hai section: A dọc (trang đầu riêng "Bìa A", đầu trang "Phần A"), B ngang ("Phần B"); chân trang "Trang x/N" ----
  {
    const lines = (tag, n) => Array.from({ length: n }, (_, i) => new Paragraph({ children: [run(`${tag} dòng ${i + 1}.`)] }));
    const two = path.join(work, "Hai section.docx");
    writeFileSync(
      two,
      await Packer.toBuffer(
        new Document({
          sections: [
            {
              properties: { titlePage: true },
              headers: { default: new Header({ children: [new Paragraph({ children: [run("Phần A", { size: 20 })] })] }), first: new Header({ children: [new Paragraph({ children: [run("Bìa A", { size: 20 })] })] }) },
              footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [run("Trang ", { size: 20 }), new TextRun({ children: [PageNumber.CURRENT] }), run("/", { size: 20 }), new TextRun({ children: [PageNumber.TOTAL_PAGES] })] })] }) },
              children: lines("Mục A", 60),
            },
            {
              properties: { page: { size: { orientation: PageOrientation.LANDSCAPE } } },
              headers: { default: new Header({ children: [new Paragraph({ children: [run("Phần B", { size: 20 })] })] }) },
              children: lines("Mục B", 30),
            },
          ],
        }),
      ),
    );
    if (hasSoffice) {
      const lo = librePdf(two);
      check("LibreOffice (đối chiếu): tệp mẫu có 'Bìa A', 'Phần A', 'Phần B'; trang 1 không có chân trang", lo.includes("Bìa A") && lo.includes("Phần A") && lo.includes("Phần B") && !/Trang 1\//.test(lo.split("\f")[0]));
    }
    await openPaths([two]);
    await view().locator(".ProseMirror", { hasText: "Mục B dòng 30" }).waitFor({ timeout: 20000 });
    const beforePdf = new Set(readdirSync(saveDir));
    await menu("export-pdf");
    let f = null;
    for (let i = 0; i < 40 && !f; i++) {
      await page.waitForTimeout(500);
      const n = readdirSync(saveDir).find((x) => x.endsWith(".pdf") && !beforePdf.has(x));
      if (n) f = path.join(saveDir, n);
    }
    if (!f) check("PDF hai section xuất được", false);
    else {
      await page.waitForTimeout(500);
      const sizes = pdfPageSizes(f);
      const N = sizes.length;
      const texts = sizes.map((_, i) => pageText(f, i + 1));
      const firstB = texts.findIndex((t) => t.includes("Mục B dòng 1."));
      check("PDF: section A khổ dọc, section B khổ ngang", firstB > 0 && sizes.slice(0, firstB).every(([w, h]) => w < h) && sizes.slice(firstB).every(([w, h]) => w > h), JSON.stringify(sizes));
      check("PDF: trang 1 dùng đầu trang 'Bìa A' (không 'Phần A')", texts[0].includes("Bìa A") && !texts[0].includes("Phần A"));
      check("PDF: các trang còn lại của A có 'Phần A'", texts.slice(1, firstB).every((t) => t.includes("Phần A") && !t.includes("Phần B")));
      check("PDF: mọi trang của B có 'Phần B' (không 'Phần A')", texts.slice(firstB).every((t) => t.includes("Phần B") && !t.includes("Phần A")));
      // Trang đầu riêng mà không có chân trang trang đầu → chân trang trống (như Word/LibreOffice).
      check("PDF: trang 1 không có chân trang; trang 2..N 'Trang k/N' (B kế thừa chân trang của A)", !/Trang \d/.test(texts[0]) && texts.slice(1).every((t, i) => t.includes(`Trang ${i + 2}/${N}`)), texts.map((t) => (/Trang \d+\/\d+/.exec(t) ?? ["-"])[0]).join(","));
      check("Không còn cảnh báo 'dùng đầu/chân trang của section 1'", !(await page.locator(".sh-toasts", { hasText: "section 1" }).count()));

      // ---- 8) In trực tiếp: cùng số trang, cùng khổ từng trang với bản PDF ----
      const beforePrint = new Set(readdirSync(printDir));
      await menu("print");
      let pf = null;
      for (let i = 0; i < 60 && !pf; i++) {
        await page.waitForTimeout(500);
        const n = readdirSync(printDir).find((x) => x.endsWith(".pdf") && !beforePrint.has(x));
        if (n) pf = path.join(printDir, n);
      }
      if (!pf) check("In trực tiếp tạo bản in", false);
      else {
        await page.waitForTimeout(500);
        const ps = pdfPageSizes(pf);
        check("In: cùng số trang và khổ dọc/ngang từng trang như bản PDF", ps.length === N && ps.every(([w, h], i) => Math.abs(w - sizes[i][0]) <= 1 && Math.abs(h - sizes[i][1]) <= 1), `${JSON.stringify(ps)} vs ${JSON.stringify(sizes)}`);
      }
    }
  }

  // ---- 9) Tài liệu dài (≥ 15 trang, có đầu trang) + ảnh lớn (HTML in > 2 MB): xuất PDF và In đều được ----
  {
    const longFile = path.join(work, "Tài liệu dài.docx");
    const png = noisePng(900, 900);
    writeFileSync(
      longFile,
      await Packer.toBuffer(
        new Document({
          sections: [
            {
              headers: { default: new Header({ children: [new Paragraph({ children: [run("ĐẦU TRANG DÀI", { size: 20 })] })] }) },
              footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [run("Trang ", { size: 20 }), new TextRun({ children: [PageNumber.CURRENT] })] })] }) },
              children: [
                new Paragraph({ children: [new ImageRun({ type: "png", data: png, transformation: { width: 300, height: 300 } })] }),
                ...Array.from({ length: 420 }, (_, i) => new Paragraph({ children: [run(`Đoạn dài ${i + 1}.`)] })),
              ],
            },
          ],
        }),
      ),
    );
    await openPaths([longFile]);
    await view().locator(".ProseMirror", { hasText: "Đoạn dài 420." }).waitFor({ timeout: 30000 });
    const beforePdf = new Set(readdirSync(saveDir));
    await menu("export-pdf");
    let f = null;
    for (let i = 0; i < 120 && !f; i++) {
      await page.waitForTimeout(500);
      const n = readdirSync(saveDir).find((x) => x.endsWith(".pdf") && !beforePdf.has(x));
      if (n) f = path.join(saveDir, n);
    }
    if (!f) check("Xuất PDF tài liệu dài có ảnh lớn", false, await page.locator(".sh-toasts").innerText().catch(() => ""));
    else {
      await page.waitForTimeout(800);
      const sizes = pdfPageSizes(f);
      const texts = sizes.map((_, i) => pageText(f, i + 1));
      const imgs = execFileSync("pdfimages", ["-list", f]).toString().split("\n").filter((l) => /^\s+\d+\s+\d+\s+image/.test(l)).length;
      check("Xuất PDF tài liệu dài (≥ 15 trang) có ảnh lớn; mọi trang có đầu trang", sizes.length >= 15 && imgs >= 1 && texts.every((t) => t.includes("ĐẦU TRANG DÀI")), `${sizes.length} trang, ${imgs} ảnh`);
      const beforePrint = new Set(readdirSync(printDir));
      await menu("print");
      let pf = null;
      for (let i = 0; i < 240 && !pf; i++) {
        await page.waitForTimeout(500);
        const n = readdirSync(printDir).find((x) => x.endsWith(".pdf") && !beforePrint.has(x));
        if (n) pf = path.join(printDir, n);
      }
      if (!pf) check("In tài liệu dài (≥ 15 trang)", false, await page.locator(".sh-toasts").innerText().catch(() => ""));
      else {
        await page.waitForTimeout(800);
        check("In tài liệu dài: đủ số trang như bản PDF", pdfPageSizes(pf).length === sizes.length, `${pdfPageSizes(pf).length} vs ${sizes.length}`);
      }
    }
  }

  // ---- 10) Chú thích ở chân trang chứa tham chiếu; đầu trang có logo + bảng 2 cột; trường/công thức giữ khi sửa ----
  {
    const logo = noisePng(60, 40);
    const fnFile = path.join(work, "Chú thích và logo.docx");
    const filler = (i) => new Paragraph({ children: [run(`Đoạn ${i}. Nội dung hư cấu của báo cáo, mô tả doanh thu, chi phí và kế hoạch của Công ty TNHH Ví Dụ trong quý.`)] });
    const gen = await Packer.toBuffer(
      new Document({
        footnotes: { 1: { children: [new Paragraph("Chú thích một: số liệu tạm tính.")] }, 2: { children: [new Paragraph("Chú thích hai: chưa gồm thuế.")] } },
        sections: [
          {
            headers: {
              default: new Header({
                children: [
                  new Table({
                    width: { size: 9000, type: WidthType.DXA },
                    columnWidths: [2000, 7000],
                    rows: [new TableRow({ children: [new TableCell({ children: [new Paragraph({ children: [new ImageRun({ type: "png", data: logo, transformation: { width: 60, height: 40 } })] })] }), new TableCell({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [run("CÔNG TY LOGO BẢNG", { size: 20 })] })] })] })],
                  }),
                ],
              }),
            },
            children: [
              new Paragraph({ children: [run("Ngày ký: "), run("MARKER_FIELD"), run(" xong.")] }),
              new Paragraph({ children: [run("Tham chiếu một ở đầu."), new FootnoteReferenceRun(1)] }),
              ...Array.from({ length: 75 }, (_, i) => filler(i + 1)),
              new Paragraph({ children: [run("Tham chiếu hai ở cuối."), new FootnoteReferenceRun(2)] }),
            ],
          },
        ],
      }),
    );
    // Chèn trường DATE (phức), MERGEFIELD (đơn) và công thức vào đoạn "Ngày ký".
    const z = await JSZip.loadAsync(gen);
    let dx = await z.file("word/document.xml").async("string");
    const FIELD = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> DATE \\@ "dd/MM/yyyy" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>02/12/2026</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:fldSimple w:instr=" MERGEFIELD Ten "><w:r><w:t>«Ten»</w:t></w:r></w:fldSimple><m:oMath><m:r><m:t>x+y</m:t></m:r></m:oMath>';
    dx = dx.replace(/<w:r>(?:(?!<w:r>)[\s\S])*?MARKER_FIELD<\/w:t><\/w:r>/, FIELD);
    if (!/xmlns:m=/.test(dx)) dx = dx.replace("<w:document ", '<w:document xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" ');
    z.file("word/document.xml", dx);
    writeFileSync(fnFile, await z.generateAsync({ type: "nodebuffer" }));
    await openPaths([fnFile]);
    await view().locator(".ProseMirror", { hasText: "Tham chiếu hai ở cuối." }).waitFor({ timeout: 30000 });
    const chips = view().locator(".ProseMirror .dx-field");
    check("Trường và công thức hiện thành ô chỉ đọc", (await chips.count()) === 3 && ((await chips.first().textContent()) ?? "").includes("02/12/2026"), `${await chips.count()} ô`);
    check("Khung trang: đầu trang có logo (ảnh) và chữ của bảng", (await view().locator(".dx-hf-band img").count()) >= 1 && ((await view().locator(".dx-hf-band").first().textContent()) ?? "").includes("CÔNG TY LOGO BẢNG"));
    // Sửa chữ trong đoạn chứa trường rồi lưu.
    await view().locator(".ProseMirror p", { hasText: "Ngày ký:" }).click();
    await page.keyboard.press(KEY.lineEnd);
    await page.keyboard.type(" (đã ký)");
    await menu("save");
    await confirmSave();
    const sx = await part(fnFile, "word/document.xml");
    check("Lưu: trường DATE, MERGEFIELD và công thức giữ nguyên XML gốc sau khi sửa đoạn", sx.includes("DATE \\@") && sx.includes('<w:fldSimple w:instr=" MERGEFIELD Ten ">') && sx.includes("<m:oMath><m:r><m:t>x+y</m:t></m:r></m:oMath>") && sx.includes("(đã ký)"));
    // Xuất PDF: chú thích ở chân đúng trang; logo mỗi trang; không còn liên kết đánh dấu.
    const before = new Set(readdirSync(saveDir));
    await menu("export-pdf");
    let f = null;
    for (let i = 0; i < 120 && !f; i++) {
      await page.waitForTimeout(500);
      const n = readdirSync(saveDir).find((x) => x.endsWith(".pdf") && !before.has(x));
      if (n) f = path.join(saveDir, n);
    }
    if (!f) check("Xuất PDF có chú thích", false, await page.locator(".sh-toasts").innerText().catch(() => ""));
    else {
      await page.waitForTimeout(800);
      const n = pdfPageSizes(f).length;
      const texts = Array.from({ length: n }, (_, i) => pageText(f, i + 1));
      const pageOf = (s) => texts.findIndex((t) => t.includes(s));
      const r1 = pageOf("Tham chiếu một");
      const r2 = pageOf("Tham chiếu hai");
      check("PDF: chú thích một ở cùng trang tham chiếu một", r1 >= 0 && pageOf("Chú thích một") === r1, `${r1}/${pageOf("Chú thích một")}`);
      check("PDF: chú thích hai ở cùng trang tham chiếu hai (trang sau)", r2 > r1 && pageOf("Chú thích hai") === r2, `${r2}/${pageOf("Chú thích hai")}`);
      const imgs = execFileSync("pdfimages", ["-list", f]).toString().split("\n").filter((l) => /^\s+\d+\s+\d+\s+image/.test(l)).length;
      check("PDF: logo đầu trang trên mọi trang + chữ đầu trang", imgs >= n && texts.every((t) => t.includes("CÔNG TY LOGO BẢNG")), `${imgs} ảnh / ${n} trang`);
      check("PDF: không còn liên kết đánh dấu chú thích", !readFileSync(f).includes("taki.invalid"));
      check("PDF: không cảnh báo 'chỉ in phần chữ'", !(await page.locator(".sh-toasts", { hasText: "chỉ in phần chữ" }).count()));
      // In trực tiếp: cùng đường dựng → chú thích hai cùng trang tham chiếu hai, logo mỗi trang.
      const beforePrint = new Set(readdirSync(printDir));
      await menu("print");
      let pf = null;
      for (let i = 0; i < 120 && !pf; i++) {
        await page.waitForTimeout(500);
        const x = readdirSync(printDir).find((q) => q.endsWith(".pdf") && !beforePrint.has(q));
        if (x) pf = path.join(printDir, x);
      }
      if (!pf) check("In tài liệu có chú thích", false);
      else {
        await page.waitForTimeout(800);
        check("In: đủ số trang như bản PDF", pdfPageSizes(pf).length === n, `${pdfPageSizes(pf).length} vs ${n}`);
      }
      if (hasSoffice) {
        const lo = librePdf(fnFile);
        const lt = lo ? lo.split("\f") : [];
        const lp = (s) => lt.findIndex((t) => t.includes(s));
        check("LibreOffice (đối chiếu): chú thích hai cùng trang tham chiếu hai", lt.length > 0 && lp("Chú thích hai") === lp("Tham chiếu hai"));
      }
    }
    // ---- 10b) Chú thích cuối trang trên MÀN HÌNH SOẠN, bấm qua lại, sửa chú thích / mã trường / công thức ----
    const fnArea = (t) => view().locator(".dx-fnarea:not(.dx-fnmeasure)", { hasText: t });
    await fnArea("Chú thích hai").waitFor({ timeout: 15000 }).catch(() => undefined);
    const geo = await view().evaluate((root) => {
      const pg = root.querySelector(".dx-page");
      const pr = pg.getBoundingClientRect();
      const k = pr.height / pg.offsetHeight;
      const H = parseFloat(getComputedStyle(pg).backgroundSize.split(" ")[1]) || 0;
      // Khối đẩy sang trang có đệm trên (padding-top, không phải nội dung): đo từ hộp nội dung.
      const y = (el) => (el.getBoundingClientRect().top - pr.top) / k + (parseFloat(getComputedStyle(el).paddingTop) || 0);
      const yb = (el) => (el.getBoundingClientRect().bottom - pr.top) / k;
      const para = (t) => [...pg.querySelectorAll(".ProseMirror > p")].find((p) => p.textContent.includes(t));
      const area = (t) => [...pg.querySelectorAll(".dx-fnarea:not(.dx-fnmeasure)")].find((a) => a.textContent.includes(t));
      const r2 = para("Tham chiếu hai"), a2 = area("Chú thích hai"), a1 = area("Chú thích một");
      // Không đoạn thân nào chồng lên vùng chú thích của trang.
      const overlap = [a1, a2].filter(Boolean).some((a) => [...pg.querySelectorAll(".ProseMirror > p")].some((p) => yb(p) > y(a) + 1 && y(p) < yb(a) - 1));
      return { H, refPage2: r2 ? Math.floor(y(r2) / H) + 1 : -1, notePage2: a2 ? Number(a2.dataset.page) : -1, notePage1: a1 ? Number(a1.dataset.page) : -1, a2Bottom: a2 ? yb(a2) : -1, overlap, spacers: pg.querySelectorAll(".dx-pgsp, .dx-pgpad").length };
    });
    check("Màn hình soạn: chú thích một ở chân trang 1", geo.notePage1 === 1, JSON.stringify(geo));
    check("Màn hình soạn: chú thích hai ở chân trang chứa tham chiếu hai", geo.notePage2 > 1 && geo.notePage2 === geo.refPage2, JSON.stringify(geo));
    check("Màn hình soạn: vùng chú thích nằm trên lề dưới của trang, thân văn bản không chồng lên", geo.a2Bottom > 0 && geo.a2Bottom <= geo.notePage2 * geo.H && !geo.overlap && geo.spacers > 0, JSON.stringify(geo));
    await page.screenshot({ path: path.join(shots, "chu-thich-man-hinh.png") }).catch(() => undefined);
    // Bấm chú thích → chọn tham chiếu; bấm tham chiếu → chú thích nhấp nháy.
    await fnArea("Chú thích hai").locator(".dx-fnote").first().click();
    await page.waitForTimeout(700);
    check("Bấm chú thích: nhảy tới tham chiếu (ô tham chiếu được chọn)", (await view().locator(".ProseMirror .ProseMirror-selectednode.dx-noteref").count()) === 1);
    await view().locator(".ProseMirror .dx-noteref").first().click();
    await page.waitForTimeout(200);
    check("Bấm tham chiếu: chú thích tương ứng được làm nổi", (await view().locator(".dx-fnote.is-flash", { hasText: "Chú thích một" }).count()) === 1);
    // Sửa chú thích hai (bấm đúp) → cập nhật trên màn hình, lưu vào footnotes.xml.
    await fnArea("Chú thích hai").locator(".dx-fnote").first().dblclick();
    const nd = page.locator(".tk-modal", { hasText: "Sửa chú thích cuối trang" });
    await nd.waitFor({ timeout: 5000 });
    // Hộp sửa có định dạng (W3b): thay toàn bộ chữ, "đã sửa" in đậm (Ctrl+B).
    const rich = nd.locator(".dx-note-rich");
    await rich.waitFor({ timeout: 5000 });
    check("Hộp sửa chú thích là trình soạn có định dạng (có nút Đậm/Nghiêng)", (await nd.locator('button[aria-label^="Đậm"]').count()) === 1 && ((await rich.textContent()) ?? "").includes("chưa gồm thuế"));
    await rich.click();
    await page.keyboard.press("ControlOrMeta+a");
    await page.keyboard.type("Chú thích hai: ");
    await page.keyboard.press("ControlOrMeta+b");
    await page.keyboard.type("đã sửa");
    await page.keyboard.press("ControlOrMeta+b");
    await page.keyboard.type(" trong TAKI.");
    check("Hộp sửa: chữ đậm hiển thị trong trình soạn", (await rich.locator("strong", { hasText: "đã sửa" }).count()) === 1);
    await nd.getByRole("button", { name: "Áp dụng" }).click();
    await fnArea("đã sửa trong TAKI").waitFor({ timeout: 5000 }).catch(() => undefined);
    check("Sửa chú thích: màn hình cập nhật", (await fnArea("đã sửa trong TAKI").count()) === 1);
    check("Sửa chú thích: chữ đậm giữ trên vùng chú thích", (await fnArea("đã sửa trong TAKI").locator("strong", { hasText: "đã sửa" }).count()) === 1);
    // Sửa chú thích nằm trong lịch sử hoàn tác: Ctrl+Z trả lại chữ cũ, Ctrl+Y làm lại.
    await view().locator(".ProseMirror p").first().click();
    await page.keyboard.press("ControlOrMeta+z");
    await fnArea("chưa gồm thuế").waitFor({ timeout: 5000 }).catch(() => undefined);
    check("Ctrl+Z hoàn tác sửa chú thích", (await fnArea("chưa gồm thuế").count()) === 1 && (await fnArea("đã sửa trong TAKI").count()) === 0);
    await page.keyboard.press("ControlOrMeta+y");
    await fnArea("đã sửa trong TAKI").waitFor({ timeout: 5000 }).catch(() => undefined);
    check("Ctrl+Y làm lại sửa chú thích", (await fnArea("đã sửa trong TAKI").count()) === 1);
    // Sửa mã trường DATE và công thức.
    await view().locator(".ProseMirror .dx-field").first().dblclick();
    const fd = page.locator(".tk-modal", { hasText: "Sửa mã trường" });
    await fd.waitFor({ timeout: 5000 });
    check("Hộp sửa trường hiện mã gốc", (await fd.locator("input").inputValue()) === 'DATE \\@ "dd/MM/yyyy"', await fd.locator("input").inputValue());
    await fd.locator("input").fill('INCLUDETEXT "C:\\\\bi-mat.docx"');
    check("Trường nạp tệp ngoài (INCLUDETEXT) bị chặn: báo lỗi, không áp dụng được", (await fd.locator(".dx-eq-err").count()) === 1 && (await fd.getByRole("button", { name: "Áp dụng" }).isDisabled()));
    await fd.locator("input").fill('DATE \\@ "yyyy-MM-dd"');
    await fd.getByRole("button", { name: "Áp dụng" }).click();
    await page.waitForTimeout(200);
    check("Ô trường hiện kết quả tính lại", /^\d{4}-\d{2}-\d{2}$/.test(((await view().locator(".ProseMirror .dx-field").first().textContent()) ?? "").trim()));
    const eqChip = view().locator(".ProseMirror .dx-field.dx-eq");
    check("Công thức hiển thị bằng KaTeX", (await eqChip.count()) === 1 && (await eqChip.locator(".katex").count()) === 1);
    await eqChip.dblclick();
    const ed = page.locator(".tk-modal", { hasText: "Sửa công thức" });
    await ed.waitFor({ timeout: 5000 });
    check("Hộp sửa công thức hiện LaTeX gốc", (await ed.locator("textarea").inputValue()) === "x+y");
    await ed.locator("textarea").fill("\\frac{x}{y}+\\sqrt{2}");
    check("Xem trước KaTeX trong hộp sửa", (await ed.locator(".dx-eq-preview .katex").count()) === 1);
    await ed.getByRole("button", { name: "Áp dụng" }).click();
    await menu("save");
    await confirmSave();
    const zf = await JSZip.loadAsync(readFileSync(fnFile));
    const fnx = await zf.file("word/footnotes.xml").async("string");
    const sx2 = await zf.file("word/document.xml").async("string");
    {
      const n2 = /<w:footnote w:id="2"[^>]*>([\s\S]*?)<\/w:footnote>/.exec(fnx)?.[1] ?? "";
      const txt = [...n2.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]).join("");
      check("Lưu: footnotes.xml có chú thích đã sửa, chú thích một giữ nguyên", txt.includes("Chú thích hai: đã sửa trong TAKI.") && fnx.includes("Chú thích một: số liệu tạm tính.") && !fnx.includes("chưa gồm thuế"), txt);
      check("Lưu: chữ đậm trong chú thích ghi w:b trên đúng run, giữ dấu tham chiếu", /<w:r><w:rPr>(?:(?!<\/w:rPr>).)*<w:b\/>(?:(?!<\/w:rPr>).)*<\/w:rPr><w:t xml:space="preserve">đã sửa<\/w:t><\/w:r>/.test(n2) && n2.includes("<w:footnoteRef/>") && !/<w:b\/>(?:(?!<\/w:r>).)*Chú thích hai: /.test(n2), n2.slice(0, 400));
    }
    check("Lưu: trường DATE mã mới + w:dirty, MERGEFIELD giữ nguyên", sx2.includes('DATE \\@ &quot;yyyy-MM-dd&quot;') && sx2.includes('w:dirty="true"') && sx2.includes('<w:fldSimple w:instr=" MERGEFIELD Ten ">'), (sx2.match(/<w:instrText[^>]*>[^<]*/g) ?? []).join(" | "));
    check("Lưu: công thức OMML mới (phân số + căn)", sx2.includes("<m:f>") && sx2.includes("<m:rad>") && !sx2.includes("<m:t>x+y</m:t>"));
    {
      // Cùng tên với bản PDF ở mục 10 (bị ghi đè): nhận theo thời điểm sửa đổi.
      const t0 = Date.now() - 1000;
      await menu("export-pdf");
      let f2 = null;
      for (let i = 0; i < 120 && !f2; i++) {
        await page.waitForTimeout(500);
        const n = readdirSync(saveDir).find((x) => x.endsWith(".pdf") && statSync(path.join(saveDir, x)).mtimeMs > t0);
        if (n) f2 = path.join(saveDir, n);
      }
      await page.waitForTimeout(800);
      const t2 = f2 ? pdfText(f2) : "";
      check("PDF sau khi sửa: chú thích mới, công thức vẽ dạng toán (không in mã LaTeX)", t2.includes("đã sửa trong TAKI") && !t2.includes("\\frac") && t2.includes("√"), t2.slice(0, 120));
    }
    if (hasSoffice) {
      const lo2 = librePdf(fnFile) ?? "";
      check("LibreOffice đọc tệp đã sửa: có chú thích mới", lo2.includes("đã sửa trong TAKI"));
    }
  }
  // ---- 11) Ảnh nền nằm sau chữ trong đầu trang; một trang nhiều chú thích; trường HYPERLINK ----
  {
    const bg = noisePng(80, 110);
    const f11 = path.join(work, "Nền và nhiều chú thích.docx");
    const filler = (i) => new Paragraph({ children: [run(`Đoạn ${i}. Nội dung hư cấu của báo cáo, mô tả doanh thu, chi phí và kế hoạch của Công ty TNHH Ví Dụ trong quý.`)] });
    const notes = Object.fromEntries(Array.from({ length: 12 }, (_, k) => [k + 1, { children: [new Paragraph(`Chú thích số ${k + 1}: ` + "nguồn số liệu của phòng kế toán ".repeat(6) + `HẾT${k + 1}.`)] }]));
    const gen = await Packer.toBuffer(
      new Document({
        footnotes: notes,
        sections: [
          {
            headers: {
              default: new Header({
                children: [
                  new Paragraph({
                    children: [
                      new ImageRun({ type: "png", data: bg, transformation: { width: 794, height: 1123 }, floating: { horizontalPosition: { relative: HorizontalPositionRelativeFrom.PAGE, offset: 0 }, verticalPosition: { relative: VerticalPositionRelativeFrom.PAGE, offset: 0 }, behindDocument: true } }),
                      run("CÔNG TY NỀN", { size: 20 }),
                    ],
                  }),
                ],
              }),
            },
            children: [
              new Paragraph({ children: [run("Xem MARKER_LINK nhé.")] }),
              new Paragraph({ children: [run("Đoạn nhiều tham chiếu."), ...Array.from({ length: 12 }, (_, k) => new FootnoteReferenceRun(k + 1))] }),
              ...Array.from({ length: 70 }, (_, i) => filler(i + 1)),
            ],
          },
        ],
      }),
    );
    const z = await JSZip.loadAsync(gen);
    let dx = await z.file("word/document.xml").async("string");
    dx = dx.replace(/MARKER_LINK/, '</w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> HYPERLINK "https://vidu.example/" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>trang ví dụ</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t xml:space="preserve">');
    z.file("word/document.xml", dx);
    writeFileSync(f11, await z.generateAsync({ type: "nodebuffer" }));
    await openPaths([f11]);
    await view().locator(".ProseMirror", { hasText: "Đoạn nhiều tham chiếu." }).waitFor({ timeout: 30000 });
    check("Trường HYPERLINK vẫn là liên kết (không thành ô chữ)", (await view().locator(".ProseMirror .dx-field").count()) === 0 && (await view().locator('.ProseMirror a[href="https://vidu.example/"]', { hasText: "trang ví dụ" }).count()) === 1);
    const before = new Set(readdirSync(saveDir));
    await menu("export-pdf");
    let f = null;
    for (let i = 0; i < 120 && !f; i++) {
      await page.waitForTimeout(500);
      const n = readdirSync(saveDir).find((x) => x.endsWith(".pdf") && !before.has(x));
      if (n) f = path.join(saveDir, n);
    }
    if (!f) check("Xuất PDF ảnh nền + nhiều chú thích", false, await page.locator(".sh-toasts").innerText().catch(() => ""));
    else {
      await page.waitForTimeout(800);
      const n = pdfPageSizes(f).length;
      const texts = Array.from({ length: n }, (_, i) => pageText(f, i + 1));
      const all = texts.join("\n");
      check("PDF: đủ 12 chú thích", Array.from({ length: 12 }, (_, k) => all.includes(`HẾT${k + 1}.`)).every(Boolean));
      const ref = texts.findIndex((t) => t.includes("Đoạn nhiều tham chiếu"));
      check("PDF: chú thích bắt đầu ở trang chứa tham chiếu", ref >= 0 && texts[ref].includes("HẾT1."), `trang ${ref}`);
      const per = texts.map((t) => (t.match(/Đoạn \d+\./g) ?? []).length);
      // Trang không có chú thích không bị thu hẹp theo trang nhiều chú thích.
      check("PDF: chỗ chú thích dành riêng cho trang cần (trang sau chứa nhiều đoạn hơn)", per[ref + 1] > per[ref] + 4, per.join(","));
      check("PDF: thân văn bản vẫn hiện trên mọi trang (ảnh nền nằm dưới, lề trên không bị đẩy)", texts.every((t, i) => i === n - 1 || /Đoạn \d+\./.test(t)) && texts.every((t) => t.includes("CÔNG TY NỀN")));
      const imgs = execFileSync("pdfimages", ["-list", f]).toString().split("\n").filter((l) => /^\s+\d+\s+\d+\s+image/.test(l)).length;
      check("PDF: ảnh nền trên mọi trang", imgs >= n, `${imgs} ảnh / ${n} trang`);
      const { PDFDocument, PDFName, PDFArray, PDFDict } = require("pdf-lib");
      const pd = await PDFDocument.load(readFileSync(f));
      const uris = [];
      for (const pg of pd.getPages()) {
        const a = pg.node.lookup(PDFName.of("Annots"));
        if (a instanceof PDFArray) for (let k = 0; k < a.size(); k++) {
          const act = a.lookup(k).lookup(PDFName.of("A"));
          if (act instanceof PDFDict) uris.push(act.lookup(PDFName.of("URI"))?.decodeText?.() ?? "");
        }
      }
      check("PDF: liên kết HYPERLINK còn, không còn liên kết đánh dấu", uris.some((u) => u.startsWith("https://vidu.example")) && !uris.some((u) => u.includes("taki.invalid")), uris.join(","));
    }
  }
  // ---- 12) Ảnh EMF trong thân và đầu trang: vẽ thành SVG trên màn hình soạn, PDF có chữ trong ảnh ----
  {
    const emfFile = path.join(work, "Ảnh EMF.docx");
    const png = noisePng(30, 10);
    const gen = await Packer.toBuffer(
      new Document({
        sections: [
          {
            headers: { default: new Header({ children: [new Paragraph({ children: [new ImageRun({ type: "png", data: png, transformation: { width: 150, height: 50 } })] })] }) },
            children: [new Paragraph({ children: [run("Biểu đồ EMF: ")] }), new Paragraph({ children: [new ImageRun({ type: "png", data: png, transformation: { width: 300, height: 100 } })] })],
          },
        ],
      }),
    );
    writeFileSync(emfFile, await pngToEmf(gen));
    await openPaths([emfFile]);
    await view().locator(".ProseMirror", { hasText: "Biểu đồ EMF" }).waitFor({ timeout: 30000 });
    // Ảnh chuyển trong Web Worker: chờ ảnh thân và đầu trang thành SVG.
    await view()
      .evaluate((root) => new Promise((res) => {
        const t0 = Date.now();
        const tick = () => (root.querySelector('.ProseMirror img[data-tk-vector="1"]') && root.querySelector('.dx-hf-band img[src^="data:image/svg+xml"]') && root.querySelector(".dx-hf-band img").naturalWidth > 0) || Date.now() - t0 > 10000 ? res(0) : setTimeout(tick, 50);
        tick();
      }))
      .catch(() => undefined);
    await page.waitForTimeout(200);
    const st = await view().evaluate((root) => {
      const im = root.querySelector('.ProseMirror img[src^="data:image/svg+xml"]');
      const hd = root.querySelector(".dx-hf-band img");
      return { body: !!im && im.naturalWidth > 0 && im.src.startsWith("data:image/svg+xml"), header: !!hd && hd.naturalWidth > 0 && hd.src.startsWith("data:image/svg+xml") };
    });
    check("EMF trong thân văn bản hiện (SVG)", st.body, JSON.stringify(st));
    check("EMF trong đầu trang hiện (SVG)", st.header, JSON.stringify(st));
    await page.screenshot({ path: path.join(shots, "emf.png") }).catch(() => undefined);
    const before = new Set(readdirSync(saveDir));
    await menu("export-pdf");
    let f = null;
    for (let i = 0; i < 120 && !f; i++) {
      await page.waitForTimeout(500);
      const n = readdirSync(saveDir).find((x) => x.endsWith(".pdf") && !before.has(x));
      if (n) f = path.join(saveDir, n);
    }
    if (!f) check("Xuất PDF có ảnh EMF", false);
    else {
      await page.waitForTimeout(800);
      const t = pdfText(f);
      check("PDF: chữ bên trong ảnh EMF (thân + đầu trang) được vẽ", (t.match(/EMF OK/g) ?? []).length >= 2, t.slice(0, 200));
    }
  }
  // ---- 13) W3: tài liệu có EMF không bị đánh dấu sửa khi ảnh được thay; sửa đoạn chứa EMF + chèn trường/công thức mới → lưu ----
  {
    const emfFile = path.join(work, "Ảnh EMF.docx");
    const dirtyNow = async () => (await page.locator(".sh-tab.is-active .sh-dirty").count()) === 1;
    check("Thay ảnh EMF bằng SVG không đánh dấu tài liệu đã sửa", !(await dirtyNow()));
    const pmE = view().locator(".ProseMirror");
    await pmE.locator('img[data-tk-vector="1"]').first().click();
    await page.keyboard.press("ArrowRight");
    await page.keyboard.type(" (hình 1) ngày ");
    await view().locator(".dx-rtab", { hasText: "Chèn" }).first().click();
    const fieldMenu = view().locator('button[aria-label="Trường"]');
    await fieldMenu.click();
    await page.locator(".dx-menuitem", { hasText: "Ngày hiện tại (DATE)" }).click();
    await page.keyboard.type(" gửi ");
    await fieldMenu.click();
    await page.locator(".dx-menuitem", { hasText: "Trường trộn thư (MERGEFIELD)" }).click();
    const mdlg = page.locator(".tk-modal", { hasText: "Chèn trường trộn thư" });
    await mdlg.waitFor({ timeout: 5000 });
    await mdlg.locator("input").fill("Họ tên");
    check("Tên trường có dấu cách bị từ chối", (await mdlg.locator(".dx-eq-err").count()) === 1 && (await mdlg.getByRole("button", { name: "Chèn" }).isDisabled()));
    await mdlg.locator("input").fill("HoTen");
    await mdlg.getByRole("button", { name: "Chèn" }).click();
    await page.keyboard.press("Enter");
    await view().locator("button", { hasText: "Công thức" }).first().click();
    const qd = page.locator(".tk-modal", { hasText: "công thức" });
    await qd.waitFor({ timeout: 5000 });
    check("Chèn công thức: hộp LaTeX mở trống", (await qd.locator("textarea").inputValue()) === "");
    await qd.locator("textarea").fill("\\frac{a}{b}+c^2");
    await qd.getByRole("button", { name: "Áp dụng" }).click();
    await page.waitForTimeout(300);
    const chips = await view().evaluate((root) => [...root.querySelectorAll('.ProseMirror [data-tk-opaque^="new:"]')].map((e) => ({ k: e.getAttribute("data-tk-opaque"), t: e.textContent, eq: !!e.querySelector(".katex") })));
    check(
      "Chèn → Trường (DATE, MERGEFIELD) và Chèn → Công thức hiện thành ô trong văn bản",
      chips.length === 3 && /^\d{2}\/\d{2}\/\d{4}$/.test(chips[0].t ?? "") && chips[1].t === "«HoTen»" && chips[2].eq,
      JSON.stringify(chips),
    );
    check("Chèn trường/công thức → tài liệu có thay đổi", await dirtyNow());
    // Hồi quy: phím gõ NGAY sau khi chèn từ menu/hộp thoại không bị mất (TipTap focus() hoãn tới khung hình kế; Modal
    // trả tiêu điểm về nút ruy-băng khi đóng) — dấu cách đầu " gửi " và Enter sau hộp MERGEFIELD.
    const paras13 = await pmE.evaluate((el) => [...el.querySelectorAll(":scope > p")].map((p) => p.textContent ?? ""));
    check(
      "Phím gõ ngay sau khi chèn trường (menu và hộp thoại) không bị mất",
      paras13.some((t) => /\d{2}\/\d{2}\/\d{4} gửi «HoTen»$/.test(t)) && paras13.some((t) => t.includes("ba") && !t.includes("HoTen")),
      JSON.stringify(paras13),
    );
    await menu("save");
    await confirmSave();
    const zs = await JSZip.loadAsync(readFileSync(emfFile));
    const dx = await zs.file("word/document.xml").async("string");
    const drels = await zs.file("word/_rels/document.xml.rels").async("string");
    const pImg = /<w:p\b(?:(?!<\/w:p>)[\s\S])*?\(hình 1\)[\s\S]*?<\/w:p>/.exec(dx)?.[0] ?? "";
    const rid = /r:embed="([^"]+)"/.exec(pImg)?.[1];
    const target = rid ? new RegExp(`<Relationship\\b[^>]*Id="${rid}"[^>]*>`).exec(drels)?.[0]?.match(/Target="([^"]+)"/)?.[1] : undefined;
    check("Sửa đoạn chứa EMF: ảnh EMF gốc còn trong gói và được đoạn tham chiếu", !!target && /\.emf$/.test(target) && !!zs.file(`word/${target}`), `${rid} → ${target}`);
    check("Không sinh ảnh PNG thay cho EMF", !Object.keys(zs.files).some((n) => /^word\/media\/.*\.png$/.test(n)));
    check(
      "Lưu: trường phức mới (begin w:dirty/instrText/separate/kết quả/end) cho DATE và MERGEFIELD",
      (dx.match(/w:fldCharType="begin" w:dirty="true"/g) ?? []).length >= 2 && dx.includes(" MERGEFIELD HoTen ") && /<w:instrText[^>]*> DATE \\@ &quot;dd\/MM\/yyyy&quot; <\/w:instrText>/.test(dx),
      (dx.match(/<w:instrText[^>]*>[^<]*/g) ?? []).join(" | "),
    );
    check("Lưu: công thức đứng riêng thành m:oMathPara có phân số", /<m:oMathPara\b[\s\S]*?<m:f>/.test(dx));
    if (hasSoffice) {
      const lt = librePdf(emfFile);
      check("LibreOffice đọc lại: ảnh EMF vẫn vẽ, chữ sửa, kết quả trường DATE và MERGEFIELD hiện", lt.includes("EMF OK") && lt.includes("(hình 1)") && /\d{2}\/\d{2}\/\d{4}/.test(lt) && lt.includes("HoTen"), lt.replace(/\s+/g, " ").slice(0, 200));
    }
  }

  // ---- 14) W3: WMF chạy chậm (vòng lặp bản ghi hết ngân sách) chuyển trong Web Worker — gõ phím không bị chặn ----
  {
    const slowFile = path.join(work, "WMF chậm.docx");
    const imgs = [noisePng(30, 10), noisePng(30, 10), noisePng(30, 10), noisePng(30, 10)];
    const gen = await Packer.toBuffer(
      new Document({
        sections: [{ children: [new Paragraph({ children: [run("Ảnh WMF chậm.")] }), ...imgs.map((d) => new Paragraph({ children: [new ImageRun({ type: "png", data: d, transformation: { width: 200, height: 60 } })] }))] }],
      }),
    );
    // Ảnh đầu (theo tên tệp) là EMF nhỏ vẽ được; ba ảnh sau là WMF chạy chậm, mỗi ảnh một nội dung.
    writeFileSync(slowFile, await pngsToMetafiles(gen, [[tinyEmf(), "emf"], [slowWmf(1), "wmf"], [slowWmf(2), "wmf"], [slowWmf(3), "wmf"]]));
    await openPaths([slowFile]);
    const pmW = view().locator(".ProseMirror", { hasText: "Ảnh WMF chậm" });
    await pmW.waitFor({ timeout: 30000 });
    const tOpen = Date.now();
    const pendingCount = () => view().locator('.ProseMirror img[data-tk-vector="pending"]').count();
    const pend0 = await pendingCount();
    const dirty0 = (await page.locator(".sh-tab.is-active .sh-dirty").count()) === 1;
    await pmW.locator("p", { hasText: "Ảnh WMF chậm" }).click();
    await page.keyboard.press(KEY.lineEnd);
    // Đo trong trang: phím gõ → chữ vào tài liệu (keydown → DOM đổi) và độ trễ vòng sự kiện, trong lúc worker còn chạy.
    const probe = view().evaluate(
      (root) =>
        new Promise((res) => {
          const pm = root.querySelector(".ProseMirror");
          let tKey = 0;
          const lags = [];
          const onKey = (e) => {
            if (e.key === "Q") tKey = performance.now();
          };
          document.addEventListener("keydown", onKey, true);
          const mo = new MutationObserver(() => {
            if (tKey && pm.textContent.includes("chậm.Q")) {
              mo.disconnect();
              document.removeEventListener("keydown", onKey, true);
              res({ keyMs: performance.now() - tKey, maxLag: Math.max(0, ...lags), pending: root.querySelectorAll('.ProseMirror img[data-tk-vector="pending"]').length });
            }
          });
          mo.observe(pm, { subtree: true, childList: true, characterData: true });
          let last = performance.now();
          const beat = () => {
            const now = performance.now();
            lags.push(now - last - 20);
            last = now;
            if (lags.length < 400) setTimeout(beat, 20);
          };
          setTimeout(beat, 20);
        }),
    );
    await page.waitForTimeout(150);
    await page.keyboard.type("Q");
    const m = await Promise.race([probe, new Promise((r) => setTimeout(() => r(null), 8000))]);
    check(
      "WMF chậm đang chuyển (ô 'đang vẽ') khi tài liệu đã mở, chưa bị đánh dấu sửa",
      pend0 >= 3 && !dirty0,
      `pending=${pend0}, dirty=${dirty0}`,
    );
    check("Gõ phím được xử lý ngay trong lúc chuyển WMF (< 250 ms), ảnh vẫn đang chuyển", !!m && m.keyMs < 250 && m.pending >= 1, JSON.stringify(m));
    check("Luồng giao diện không bị chặn khi chuyển WMF (trễ vòng sự kiện < 250 ms)", !!m && m.maxLag < 250, JSON.stringify(m));
    await view()
      .evaluate((root) => new Promise((res) => {
        const t0 = Date.now();
        const tick = () => (!root.querySelector('.ProseMirror img[data-tk-vector="pending"]') || Date.now() - t0 > 15000 ? res(0) : setTimeout(tick, 50));
        tick();
      }))
      .catch(() => undefined);
    const tDone = Date.now() - tOpen;
    const states = await view().evaluate((root) => [...root.querySelectorAll(".ProseMirror img[data-tk-vector]")].map((i) => i.getAttribute("data-tk-vector")));
    check("EMF nhỏ vẽ được; WMF chậm quá hạn → ô thay thế (worker bị dừng cứng), trong hạn của tài liệu", states.join(",") === "1,0,0,0" && tDone < 8000, `${states.join(",")} sau ${tDone} ms`);
    await page.keyboard.press("ControlOrMeta+z");
    await page.waitForTimeout(200);
    const after = await view().evaluate((root) => ({ text: root.querySelector(".ProseMirror").textContent, st: [...root.querySelectorAll(".ProseMirror img[data-tk-vector]")].map((i) => i.getAttribute("data-tk-vector")).join(",") }));
    check("Ctrl+Z hoàn tác chữ đã gõ (thay ảnh không nằm trong lịch sử hoàn tác)", !after.text.includes("chậm.Q") && after.st === "1,0,0,0", JSON.stringify(after));
    await page.screenshot({ path: path.join(shots, "wmf-cham.png") }).catch(() => undefined);
  }
  // ---- 15) W3b: màn hình soạn tách đoạn theo dòng qua trang/vùng chú thích, ngắt bảng giữa các hàng (lặp tiêu đề) ----
  {
    const f15 = path.join(work, "Tách dòng và bảng dài.docx");
    const LONG = "Câu dài hư cấu về kế hoạch kinh doanh của Công ty TNHH Ví Dụ trong năm tới, gồm mở rộng thị trường và đào tạo nhân sự. ";
    const filler = (i) => new Paragraph({ children: [run(`Đoạn ${i}. Nội dung hư cấu của báo cáo quý.`)] });
    writeFileSync(
      f15,
      await Packer.toBuffer(
        new Document({
          footnotes: { 1: { children: [new Paragraph("Chú thích tách dòng: nguồn hư cấu.")] } },
          sections: [
            {
              children: [
                ...Array.from({ length: 22 }, (_, i) => filler(i + 1)),
                new Paragraph({ children: [run("ĐOẠNDÀI " + LONG.repeat(3)), new FootnoteReferenceRun(1), run(LONG.repeat(9) + "HẾTĐOẠN")] }),
                ...Array.from({ length: 6 }, (_, i) => filler(100 + i)),
                new Table({
                  width: { size: 9000, type: WidthType.DXA },
                  rows: [
                    new TableRow({ tableHeader: true, children: [new TableCell({ children: [new Paragraph("Mục")] }), new TableCell({ children: [new Paragraph("Giá trị")] })] }),
                    ...Array.from({ length: 70 }, (_, i) => new TableRow({ children: [new TableCell({ children: [new Paragraph(`Hàng ${i + 1}`)] }), new TableCell({ children: [new Paragraph(String((i + 1) * 1000))] })] })),
                  ],
                }),
                filler(999),
              ],
            },
          ],
        }),
      ),
    );
    await openPaths([f15]);
    await view().locator(".ProseMirror", { hasText: "HẾTĐOẠN" }).waitFor({ timeout: 30000 });
    await view().locator(".dx-fnarea:not(.dx-fnmeasure)", { hasText: "Chú thích tách dòng" }).waitFor({ timeout: 15000 }).catch(() => undefined);
    await page.waitForTimeout(1200);
    const dirty = async () => (await page.locator(".sh-tab.is-active .sh-dirty").count()) === 1;
    /** Hình học: trang của từng dòng đoạn dài, vùng chú thích, các hàng bảng. */
    const geo15 = () =>
      view().evaluate((root) => {
        const pg = root.querySelector(".dx-page");
        const pr = pg.getBoundingClientRect();
        const k = pr.height / pg.offsetHeight;
        const H = parseFloat(getComputedStyle(pg).backgroundSize.split(" ")[1]) || 0;
        const p = [...pg.querySelectorAll(".ProseMirror p")].find((x) => x.textContent.includes("ĐOẠNDÀI"));
        const r = document.createRange();
        const lines = [];
        const walk = (n) => {
          for (const c of n.childNodes) {
            if (c.nodeType === 3) {
              r.selectNodeContents(c);
              for (const rc of r.getClientRects()) lines.push({ top: (rc.top - pr.top) / k, bottom: (rc.bottom - pr.top) / k });
            } else if (!c.classList?.contains("dx-pgsp")) walk(c);
          }
        };
        walk(p);
        const areas = [...pg.querySelectorAll(".dx-fnarea:not(.dx-fnmeasure)")].map((a) => ({ top: (a.getBoundingClientRect().top - pr.top) / k, bottom: (a.getBoundingClientRect().bottom - pr.top) / k, text: a.textContent }));
        const rows = [...pg.querySelectorAll(".ProseMirror table:not(.dx-pgrep) > tbody > tr:not(.dx-pgsp)")].map((tr) => ({ top: (tr.getBoundingClientRect().top - pr.top) / k, bottom: (tr.getBoundingClientRect().bottom - pr.top) / k }));
        const m = { top: parseFloat(pg.style.paddingTop) || 96, bottom: parseFloat(pg.style.paddingBottom) || 96 };
        return { H, m, lines, areas, rows, lineSp: pg.querySelectorAll(".ProseMirror p .dx-pgsp.is-line").length, rowSp: pg.querySelectorAll(".ProseMirror tr.dx-pgsp").length, reps: pg.querySelectorAll(".dx-pgrep th").length, splits: pg.dataset.tkSplits, ms: Number(pg.dataset.tkLayoutMs), html: root.querySelector(".ProseMirror").editor.getHTML() };
      });
    let g = await geo15();
    const pageOf = (y) => Math.floor(y / g.H);
    const linePages = [...new Set(g.lines.map((l) => pageOf(l.top)))];
    check("Đoạn dài gần cuối trang hiện TÁCH qua hai trang (các dòng nằm trên cả hai trang)", g.lineSp === 1 && linePages.length === 2, JSON.stringify({ linePages, lineSp: g.lineSp, splits: g.splits }));
    const p0 = linePages[0];
    const noteArea = g.areas.find((a) => a.text.includes("Chú thích tách dòng"));
    const onFirst = g.lines.filter((l) => pageOf(l.top) === p0);
    check("Phần đầu đoạn không chồng lên vùng chú thích, nằm trong vùng nội dung trang", !!noteArea && pageOf(noteArea.top) === p0 && onFirst.every((l) => l.bottom <= noteArea.top + 1) && onFirst.length >= 2, JSON.stringify({ last: onFirst.at(-1), area: noteArea }));
    const onSecond = g.lines.filter((l) => pageOf(l.top) === p0 + 1);
    check("Phần sau bắt đầu ở đầu trang sau (sau lề trên), ≥ 2 dòng", onSecond.length >= 2 && onSecond[0].top >= (p0 + 1) * g.H + g.m.top - 2 && onSecond[0].top <= (p0 + 1) * g.H + g.m.top + 30, JSON.stringify({ first: onSecond[0], m: g.m }));
    check("Phần đệm không vào HTML tài liệu; tài liệu không bị đánh dấu sửa sau dàn trang", !g.html.includes("dx-pgsp") && !g.html.includes("dx-pgpad") && !(await dirty()));
    const rowPages = [...new Set(g.rows.map((r) => pageOf(r.top)))];
    const crossing = g.rows.some((r) => pageOf(r.top) !== pageOf(r.bottom - 1));
    const inMargin = g.rows.some((r) => r.bottom % g.H > g.H - g.m.bottom + 1 || r.top % g.H < g.m.top - 1);
    check("Bảng dài hơn trang được ngắt GIỮA CÁC HÀNG (không hàng nào vắt qua trang/nằm trong lề)", rowPages.length >= 2 && !crossing && !inMargin && g.rowSp >= 1, JSON.stringify({ rowPages, rowSp: g.rowSp }));
    check("Hàng tiêu đề (w:tblHeader) lặp lại ở đầu mỗi trang sau", g.reps === g.rowSp * 2 && g.reps > 0, `${g.reps} ô tiêu đề lặp / ${g.rowSp} chỗ ngắt`);
    await page.screenshot({ path: path.join(shots, "tach-dong.png") }).catch(() => undefined);
    // Gõ trong phần sau của đoạn đã tách; mũi tên xuống từ dòng cuối phần trên sang dòng đầu phần dưới.
    const ed = () => view().evaluate((root) => {
      const e = root.querySelector(".ProseMirror").editor;
      const sp = root.querySelector(".ProseMirror p .dx-pgsp.is-line");
      return { sel: e.state.selection.from, sp: sp ? e.view.posAtDOM(sp, 0) : -1 };
    });
    await view().evaluate((root) => {
      const e = root.querySelector(".ProseMirror").editor;
      const sp = root.querySelector(".ProseMirror p .dx-pgsp.is-line");
      e.commands.setTextSelection(e.view.posAtDOM(sp, 0) - 15);
      e.commands.focus();
    });
    await page.waitForTimeout(100);
    const s0 = await ed();
    await page.keyboard.press("ArrowDown");
    const s1 = await ed();
    check("Mũi tên xuống qua chỗ tách: con trỏ sang dòng đầu ở trang sau", s1.sel > s0.sp && s1.sel < s0.sp + 140, JSON.stringify({ s0, s1 }));
    await page.keyboard.press("ArrowUp");
    const s2 = await ed();
    check("Mũi tên lên quay lại dòng cuối trang trước", s2.sel < s0.sp && s2.sel > s0.sp - 140, JSON.stringify(s2));
    await page.keyboard.press("ArrowDown");
    await page.keyboard.type("CHÈNW3B ");
    await page.waitForTimeout(1200);
    g = await geo15();
    check("Gõ trong đoạn đã tách: chữ vào tài liệu, vẫn tách qua hai trang, không có phần đệm trong HTML", g.html.includes("CHÈNW3B") && !g.html.includes("dx-pgsp") && g.lineSp === 1 && (await dirty()), JSON.stringify({ lineSp: g.lineSp }));
    check("Một lượt dàn trang < 100 ms (tài liệu nhỏ, đo trong trang)", g.ms >= 0 && g.ms < 100, `${g.ms} ms`);
    await page.keyboard.press("ControlOrMeta+z");
    await page.waitForTimeout(800);
    g = await geo15();
    check("Ctrl+Z hoàn tác chữ đã gõ (phần đệm không nằm trong lịch sử hoàn tác)", !g.html.includes("CHÈNW3B") && g.lineSp === 1);
    await menu("save");
    await confirmSave();
  }
} catch (e) {
  check("Không lỗi kịch bản", false, String(e.message).split("\n")[0]);
  await page.screenshot({ path: path.join(shots, "loi.png") }).catch(() => undefined);
}
check("Không có lỗi JavaScript", errors.length === 0, errors.join(" | "));
// Tài liệu còn thay đổi chưa lưu (khi một kiểm tra thất bại giữa chừng) có thể giữ cửa sổ mở → không chờ mãi.
await Promise.race([app.close().catch(() => undefined), new Promise((r) => setTimeout(r, 15000))]);
try {
  app.process()?.kill("SIGKILL");
} catch {
  /* đã thoát */
}
console.log(failed ? `\n${failed} kiểm tra THẤT BẠI` : "\nDOCX header/footer E2E đạt");
process.exit(failed ? 1 : 0);
