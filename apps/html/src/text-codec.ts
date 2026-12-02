/** Giải mã/ghi văn bản nguồn giữ BOM và kiểu xuống dòng (MD-02, HTML). */
export interface TextMeta {
  bom: boolean;
  eol: "\n" | "\r\n";
  /** Bảng mã đọc được; khác utf-8 thì lưu sẽ chuyển sang UTF-8 (có cảnh báo trước). */
  encoding?: "utf-8" | "windows-1258";
  /** Tệp gốc trộn LF và CRLF — sẽ thống nhất theo kiểu chiếm đa số. */
  mixedEol?: boolean;
}

/** Cảnh báo trước khi lưu (hiển thị qua EditorHandle.saveWarnings). */
export function textSaveWarnings(meta: TextMeta): string[] {
  const w: string[] = [];
  if (meta.encoding === "windows-1258")
    w.push("Tệp gốc không phải UTF-8 (được đọc theo bảng mã Windows-1258). Khi lưu, nội dung sẽ được ghi bằng UTF-8 — chương trình cũ chỉ đọc Windows-1258 có thể hiển thị sai dấu.");
  if (meta.mixedEol) w.push(`Tệp gốc trộn kiểu xuống dòng LF và CRLF; khi lưu sẽ thống nhất theo ${meta.eol === "\r\n" ? "CRLF" : "LF"}.`);
  return w;
}

export function decodeSource(bytes: Uint8Array | null): { text: string; meta: TextMeta } {
  if (!bytes) return { text: "", meta: { bom: false, eol: "\n", encoding: "utf-8" } };
  let bom = false;
  let b = bytes;
  if (b[0] === 0xef && b[1] === 0xbb && b[2] === 0xbf) {
    bom = true;
    b = b.subarray(3);
  }
  let raw: string;
  let encoding: TextMeta["encoding"] = "utf-8";
  try {
    raw = new TextDecoder("utf-8", { fatal: true }).decode(b);
  } catch {
    raw = new TextDecoder("windows-1258").decode(b).normalize("NFC");
    encoding = "windows-1258";
  }
  // Kiểu xuống dòng theo đa số (một dòng CRLF lạc không đổi cả tệp sang CRLF).
  const crlf = (raw.match(/\r\n/g) ?? []).length;
  const lf = (raw.match(/(^|[^\r])\n/g) ?? []).length;
  const eol: TextMeta["eol"] = crlf > lf ? "\r\n" : "\n";
  return { text: raw.replace(/\r\n?/g, "\n"), meta: { bom, eol, encoding, mixedEol: crlf > 0 && lf > 0 } };
}

export function encodeSource(text: string, meta: TextMeta): Uint8Array {
  const body = new TextEncoder().encode(meta.eol === "\r\n" ? text.replace(/\n/g, "\r\n") : text);
  if (!meta.bom) return body;
  const out = new Uint8Array(body.length + 3);
  out.set([0xef, 0xbb, 0xbf]);
  out.set(body, 3);
  return out;
}
