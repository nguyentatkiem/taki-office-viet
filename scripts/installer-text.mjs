#!/usr/bin/env node
// Sinh tệp nội dung cho trình cài Windows (NSIS) từ nguồn dễ sửa trong apps/shell/build/installer/:
//   giay-phep.md, thong-tin.md → .rtf (trang Giấy phép và trang "Thông tin cần biết" — MUI nạp RTF vào ô RichEdit)
//   gioi-thieu.txt             → gioi-thieu.rtf (trang Chào mừng: ô "Mới ở bản …" cuộn được; chỉ ASCII, ký tự Việt → \uN?)
// Markdown hỗ trợ: "# " tiêu đề lớn, "## " tiêu đề mục, "- " gạch đầu dòng, **đậm**, đoạn văn thường.
// gioi-thieu.txt: dòng "● …" là gạch đầu dòng, dòng khác là tiêu đề mục.
// Chạy: node scripts/installer-text.mjs   (dist:win tự chạy trước khi đóng gói)
import { readFileSync, writeFileSync } from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const dir = path.join(path.dirname(fileURLToPath(import.meta.url)), "..", "apps", "shell", "build", "installer");
const BS = "\\";

/** Thoát ký tự RTF; ký tự ngoài ASCII → \uN? (N là đơn vị UTF-16 dạng số có dấu). */
export function rtfEscape(s) {
  let out = "";
  for (const ch of s) {
    const cp = ch.codePointAt(0);
    if (ch === BS || ch === "{" || ch === "}") out += BS + ch;
    else if (cp < 0x80) out += ch;
    else {
      const units = cp > 0xffff ? [0xd800 + ((cp - 0x10000) >> 10), 0xdc00 + ((cp - 0x10000) & 0x3ff)] : [cp];
      for (const u of units) out += `${BS}u${u > 0x7fff ? u - 0x10000 : u}?`;
    }
  }
  return out;
}

const inline = (s) => rtfEscape(s).replace(/\*\*(.+?)\*\*/g, `{${BS}b $1}`);
const r = (s) => s.replaceAll("/", BS); // viết mã RTF bằng "/" cho dễ đọc, đổi sang "\" khi ghi

// Segoe UI 9pt; màu 1 = xanh thương hiệu #1F6FEB, màu 2 = chữ #212529.
const HEAD = r("{/rtf1/ansi/ansicpg1252/deff0{/fonttbl{/f0/fswiss Segoe UI;}}{/colortbl;/red31/green111/blue235;/red33/green37/blue41;}/uc1/f0/fs18/cf2");
const BULLET = r("{/cf1/u9679?}/tab ");

/** Markdown tối giản → một tài liệu RTF. */
export function mdToRtf(md) {
  const body = [];
  for (const raw of md.replace(/\r/g, "").split("\n")) {
    const line = raw.trimEnd();
    if (!line) continue;
    if (line.startsWith("# ")) body.push(r("/pard/sa120/cf1/b/fs24 ") + inline(line.slice(2)) + r("/b0/fs18/cf2/par"));
    else if (line.startsWith("## ")) body.push(r(`/pard/sb${body.length ? 160 : 0}/sa60/cf1/b/fs21 `) + inline(line.slice(3)) + r("/b0/fs18/cf2/par"));
    else if (line.startsWith("- ")) body.push(r("/pard/fi-220/li300/tx300/sa50") + BULLET + inline(line.slice(2)) + r("/par"));
    else body.push(r("/pard/sa80 ") + inline(line) + r("/par"));
  }
  return HEAD + "\n" + body.join("\n") + "\n}\n";
}

/** Ghi chú phát hành → một tài liệu RTF (chỉ ký tự ASCII; trang Chào mừng đọc cả tệp vào bộ nhớ rồi nạp vào RichEdit). */
export function notesToRtf(text) {
  const body = [];
  for (const raw of text.replace(/\r/g, "").split("\n")) {
    const line = raw.trim();
    if (!line) continue;
    if (line.startsWith("● ")) body.push(r("/pard/fi-200/li260/tx260/sa70") + BULLET + inline(line.slice(2)) + r("/par"));
    else body.push(r(`/pard/sb${body.length ? 160 : 0}/sa70/cf1/b/fs21 `) + inline(line) + r("/b0/fs18/cf2/par"));
  }
  return HEAD + "\n" + body.join("\n") + "\n}\n";
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  for (const name of ["giay-phep", "thong-tin"]) {
    writeFileSync(path.join(dir, `${name}.rtf`), mdToRtf(readFileSync(path.join(dir, `${name}.md`), "utf8")));
  }
  writeFileSync(path.join(dir, "gioi-thieu.rtf"), notesToRtf((readFileSync(path.join(dir, "gioi-thieu.txt"), "utf8"))));
  console.log("Đã sinh giay-phep.rtf, thong-tin.rtf, gioi-thieu.rtf trong", dir);
}
