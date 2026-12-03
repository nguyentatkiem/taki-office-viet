import JSZip from "jszip";
import { parse, NodeType, type HTMLElement } from "node-html-parser";
import { safeFileName } from "@taki/vn-tools";
import { exportDocx, type ExportOptions } from "./html-to-docx";

/**
 * Trộn thư (DOC-08): trường trộn trong HTML là <span data-merge="Tên cột">«Tên cột»</span>.
 * Kết quả: một DOCX (mỗi bản ghi một trang) hoặc ZIP nhiều DOCX.
 */
export type MergeRecord = Record<string, string>;

function esc(s: string): string {
  return s.replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[c]!);
}

/**
 * Thẻ trường trộn: `<span data-merge="Tên">` (nút Trộn thư) hoặc ô trường chèn mới qua Chèn → Trường → MERGEFIELD
 * (`<span data-tk-opaque="new:f:…" data-tk-src="MERGEFIELD Tên">`). Nhóm 1: thuộc tính của thẻ.
 */
const FIELD_RE = /<span\b([^>]*\b(?:data-merge="[^"]*"|data-tk-src="\s*MERGEFIELD\s[^"]*")[^>]*)>[\s\S]*?<\/span>/gi;

/** Tên trường trộn của một thẻ (theo thuộc tính), hoặc null nếu không phải trường trộn. */
function fieldNameOf(attrs: string): string | null {
  const dm = /\bdata-merge="([^"]*)"/.exec(attrs);
  if (dm) return unesc(dm[1]);
  if (!/\bdata-tk-opaque="new:f:[^"]*"/.test(attrs)) return null;
  const code = /\bdata-tk-src="([^"]*)"/.exec(attrs)?.[1];
  const m = code ? /^\s*MERGEFIELD\s+(?:"([^"]+)"|([^\s\\]+))/i.exec(unesc(code)) : null;
  return m ? (m[1] ?? m[2]).trim() || null : null;
}

function unesc(s: string): string {
  return s.replace(/&quot;/g, '"').replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&amp;/g, "&");
}

/** Danh sách trường trộn trong mẫu (theo thứ tự xuất hiện, không trùng). */
export function mergeFieldsIn(html: string): string[] {
  const out: string[] = [];
  for (const m of html.matchAll(FIELD_RE)) {
    const f = fieldNameOf(m[1]);
    if (f !== null && !out.includes(f)) out.push(f);
  }
  return out;
}

/** Điền một bản ghi; trường thiếu giữ nguyên «Tên» và được báo trong `missing`. */
export function fillMergeFields(html: string, record: MergeRecord): { html: string; missing: string[] } {
  const missing: string[] = [];
  const out = html.replace(FIELD_RE, (all, attrs: string) => {
    const f = fieldNameOf(attrs);
    if (f === null) return all;
    const v = record[f];
    if (v === undefined || v === null || String(v).trim() === "") {
      if (!missing.includes(f)) missing.push(f);
      return `«${esc(f)}»`;
    }
    return esc(String(v)).replace(/\r?\n/g, "<br>");
  });
  return { html: out, missing };
}

/** Bảng (dòng tiêu đề + dữ liệu) → bản ghi. Bỏ dòng trống hoàn toàn. */
export function recordsFromTable(header: string[], rows: string[][]): MergeRecord[] {
  return rows
    .filter((r) => r.some((c) => String(c ?? "").trim() !== ""))
    .map((r) => Object.fromEntries(header.map((h, i) => [h, String(r[i] ?? "")])));
}

/** Tên tệp an toàn từ mẫu tên, ví dụ "Thư mời - {Tên}" (bỏ ký tự cấm, dấu chấm/cách cuối, tên dành riêng CON/NUL…). */
export function fileNameFor(pattern: string, record: MergeRecord, index: number): string {
  const base = pattern.replace(/\{([^}]+)\}/g, (_, k: string) => record[k] ?? "").trim() || `Ban-ghi-${index + 1}`;
  const safe = safeFileName(base, 120);
  return safe === "_tai-lieu" ? `Ban-ghi-${index + 1}` : safe;
}

/** Tên không trùng (không phân biệt hoa thường): "An", "An-2", "An-3"… — hậu tố không chồng lên nhau. */
export function uniqueName(name: string, used: Set<string>): string {
  let out = name;
  for (let k = 2; used.has(out.toLowerCase()); k++) out = `${name}-${k}`;
  used.add(out.toLowerCase());
  return out;
}

/**
 * Chấp nhận mọi thay đổi theo dõi trong mẫu trước khi trộn: bỏ phần đã xóa (<del>, ảnh/trường
 * data-tracked-del), giữ phần chèn và gỡ đánh dấu. Nếu không, mỗi thư sẽ mang theo lịch sử sửa của mẫu.
 */
export function acceptAllChanges(html: string): { html: string; count: number } {
  if (!/<(ins|del)\b|data-tracked-(del|ins)/i.test(html)) return { html, count: 0 };
  const root = parse(html, { comment: false });
  let count = 0;
  const walk = (el: HTMLElement) => {
    for (const n of [...el.childNodes]) {
      if (n.nodeType !== NodeType.ELEMENT_NODE) continue;
      const c = n as HTMLElement;
      const tag = c.rawTagName?.toLowerCase();
      if (tag === "del" && c.getAttribute("data-author") !== undefined) {
        count++;
        c.remove();
        continue;
      }
      if (c.getAttribute("data-tracked-del") !== undefined) {
        count++;
        c.remove();
        continue;
      }
      if (c.getAttribute("data-tracked-ins") !== undefined) {
        count++;
        c.removeAttribute("data-tracked-ins");
        c.removeAttribute("data-tracked-date");
      }
      walk(c);
      if (tag === "ins" && c.getAttribute("data-author") !== undefined) {
        count++;
        c.replaceWith(c.innerHTML);
      }
    }
  };
  walk(root);
  return { html: root.toString(), count };
}

export async function mergeDocx(
  templateHtml: string,
  records: MergeRecord[],
  opts: ExportOptions & { mode?: "single" | "multiple"; fileNamePattern?: string } = {},
): Promise<{ bytes: Uint8Array; kind: "docx" | "zip"; missing: { index: number; fields: string[] }[]; acceptedChanges: number }> {
  const missing: { index: number; fields: string[] }[] = [];
  const accepted = acceptAllChanges(templateHtml);
  templateHtml = accepted.html;
  const filled = records.map((r, i) => {
    const f = fillMergeFields(templateHtml, r);
    if (f.missing.length) missing.push({ index: i, fields: f.missing });
    return f.html;
  });
  if ((opts.mode ?? "single") === "single") {
    const html = filled.map((h, i) => (i === 0 ? h : `<p data-page-break="true"></p>${h}`)).join("");
    return { bytes: await exportDocx(html || "<p></p>", opts), kind: "docx", missing, acceptedChanges: accepted.count };
  }
  const zip = new JSZip();
  const used = new Set<string>();
  for (let i = 0; i < filled.length; i++) {
    const name = uniqueName(fileNameFor(opts.fileNamePattern ?? "Ban-ghi-{#}", { ...records[i], "#": String(i + 1) }, i), used);
    zip.file(`${name}.docx`, await exportDocx(filled[i], opts));
  }
  return { bytes: await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" }), kind: "zip", missing, acceptedChanges: accepted.count };
}
