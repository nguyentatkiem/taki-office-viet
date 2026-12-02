/** Giải mã/ghi văn bản nguồn giữ BOM và kiểu xuống dòng (MD-02, HTML). */
export interface TextMeta {
  bom: boolean;
  eol: "\n" | "\r\n";
}

export function decodeSource(bytes: Uint8Array | null): { text: string; meta: TextMeta } {
  if (!bytes) return { text: "", meta: { bom: false, eol: "\n" } };
  let bom = false;
  let b = bytes;
  if (b[0] === 0xef && b[1] === 0xbb && b[2] === 0xbf) {
    bom = true;
    b = b.subarray(3);
  }
  let raw: string;
  try {
    raw = new TextDecoder("utf-8", { fatal: true }).decode(b);
  } catch {
    raw = new TextDecoder("windows-1258").decode(b);
  }
  const eol = raw.includes("\r\n") ? "\r\n" : "\n";
  return { text: raw.replace(/\r\n?/g, "\n"), meta: { bom, eol } };
}

export function encodeSource(text: string, meta: TextMeta): Uint8Array {
  const body = new TextEncoder().encode(meta.eol === "\r\n" ? text.replace(/\n/g, "\r\n") : text);
  if (!meta.bom) return body;
  const out = new Uint8Array(body.length + 3);
  out.set([0xef, 0xbb, 0xbf]);
  out.set(body, 3);
  return out;
}
