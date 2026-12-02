import JSZip from "jszip";
import { exportDocx, type ExportOptions } from "./html-to-docx";

/**
 * Trộn thư (DOC-08): trường trộn trong HTML là <span data-merge="Tên cột">«Tên cột»</span>.
 * Kết quả: một DOCX (mỗi bản ghi một trang) hoặc ZIP nhiều DOCX.
 */
export type MergeRecord = Record<string, string>;

function esc(s: string): string {
  return s.replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[c]!);
}

const FIELD_RE = /<span\b[^>]*\bdata-merge="([^"]*)"[^>]*>[\s\S]*?<\/span>/g;

function unesc(s: string): string {
  return s.replace(/&quot;/g, '"').replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&amp;/g, "&");
}

/** Danh sách trường trộn trong mẫu (theo thứ tự xuất hiện, không trùng). */
export function mergeFieldsIn(html: string): string[] {
  const out: string[] = [];
  for (const m of html.matchAll(FIELD_RE)) {
    const f = unesc(m[1]);
    if (!out.includes(f)) out.push(f);
  }
  return out;
}

/** Điền một bản ghi; trường thiếu giữ nguyên «Tên» và được báo trong `missing`. */
export function fillMergeFields(html: string, record: MergeRecord): { html: string; missing: string[] } {
  const missing: string[] = [];
  const out = html.replace(FIELD_RE, (_m, raw: string) => {
    const f = unesc(raw);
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

/** Tên tệp an toàn từ mẫu tên, ví dụ "Thư mời - {Tên}". */
export function fileNameFor(pattern: string, record: MergeRecord, index: number): string {
  const base = pattern.replace(/\{([^}]+)\}/g, (_, k: string) => record[k] ?? "").trim() || `Ban-ghi-${index + 1}`;
  return base.replace(/[<>:"/\\|?*\u0000-\u001f]/g, "-").slice(0, 120);
}

export async function mergeDocx(
  templateHtml: string,
  records: MergeRecord[],
  opts: ExportOptions & { mode?: "single" | "multiple"; fileNamePattern?: string } = {},
): Promise<{ bytes: Uint8Array; kind: "docx" | "zip"; missing: { index: number; fields: string[] }[] }> {
  const missing: { index: number; fields: string[] }[] = [];
  const filled = records.map((r, i) => {
    const f = fillMergeFields(templateHtml, r);
    if (f.missing.length) missing.push({ index: i, fields: f.missing });
    return f.html;
  });
  if ((opts.mode ?? "single") === "single") {
    const html = filled.map((h, i) => (i === 0 ? h : `<p data-page-break="true"></p>${h}`)).join("");
    return { bytes: await exportDocx(html || "<p></p>", opts), kind: "docx", missing };
  }
  const zip = new JSZip();
  const used = new Set<string>();
  for (let i = 0; i < filled.length; i++) {
    let name = fileNameFor(opts.fileNamePattern ?? "Ban-ghi-{#}", { ...records[i], "#": String(i + 1) }, i);
    let k = 2;
    while (used.has(name.toLowerCase())) name = `${name}-${k++}`;
    used.add(name.toLowerCase());
    zip.file(`${name}.docx`, await exportDocx(filled[i], opts));
  }
  return { bytes: await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" }), kind: "zip", missing };
}
