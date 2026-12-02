/** Chuẩn hóa NFC để tìm kiếm, vẫn hiển thị chuỗi gốc (VN-01). */
export function nfc(s: string): string {
  return s.normalize("NFC");
}

/** Bỏ dấu tiếng Việt, gồm cả đ/Đ. */
export function removeDiacritics(s: string): string {
  return s
    .normalize("NFD")
    .replace(/[̀-ͯ]/g, "")
    .replace(/đ/g, "d")
    .replace(/Đ/g, "D");
}

/** Khóa tìm kiếm không phân biệt hoa thường và dấu. */
export function foldForSearch(s: string): string {
  return removeDiacritics(nfc(s)).toLowerCase();
}

/**
 * So khớp tìm kiếm tiếng Việt: nếu truy vấn có dấu thì so có dấu (không phân biệt hoa thường),
 * nếu truy vấn không dấu thì so trên chuỗi đã bỏ dấu.
 */
export function vnIncludes(haystack: string, query: string): boolean {
  const q = nfc(query).trim().toLowerCase();
  if (!q) return true;
  const hasMarks = foldForSearch(q) !== q;
  if (hasMarks) return nfc(haystack).toLowerCase().includes(q);
  return foldForSearch(haystack).includes(q);
}

/** Tìm mọi vị trí khớp trong chuỗi gốc (theo chỉ số của chuỗi gốc đã NFC). */
export function vnFindAll(text: string, query: string, opts: { matchDiacritics?: boolean; caseSensitive?: boolean } = {}): number[] {
  const src = nfc(text);
  const q = nfc(query);
  if (!q) return [];
  const prep = (s: string) => {
    let r = s;
    if (!opts.caseSensitive) r = r.toLowerCase();
    if (!opts.matchDiacritics) r = removeDiacritics(r);
    return r;
  };
  // removeDiacritics trên chuỗi NFC giữ nguyên độ dài theo ký tự (mỗi ký tự tổ hợp → 1 ký tự cơ sở).
  const h = prep(src);
  const n = prep(q);
  const out: number[] = [];
  let i = h.indexOf(n);
  while (i >= 0) {
    out.push(i);
    i = h.indexOf(n, i + Math.max(1, n.length));
  }
  return out;
}

/** Tên tệp an toàn cho mọi hệ điều hành, giữ dấu tiếng Việt. Tối đa ~200 byte UTF-8 (giữ đuôi tệp). */
export function safeFileName(name: string, maxBytes = 200): string {
  let cleaned = nfc(name)
    .replace(/[<>:"/\\|?*\u0000-\u001f]/g, "-")
    .replace(/\s+/g, " ")
    .trim()
    .replace(/[. ]+$/, "");
  if (!cleaned) return "_tai-lieu";
  // Tên dành riêng của Windows áp cho phần trước dấu chấm đầu tiên (con.txt, NUL.docx…).
  const stem = cleaned.split(".")[0];
  if (/^(con|prn|aux|nul|com\d|lpt\d|conin\$|conout\$)$/i.test(stem.trim())) cleaned = `_${cleaned}`;
  const enc = new TextEncoder();
  if (enc.encode(cleaned).length <= maxBytes) return cleaned;
  const dot = cleaned.lastIndexOf(".");
  const ext = dot > 0 && cleaned.length - dot <= 10 ? cleaned.slice(dot) : "";
  let base = ext ? cleaned.slice(0, dot) : cleaned;
  const budget = maxBytes - enc.encode(ext).length;
  // Cắt theo ký tự (không cắt đôi ký tự nhiều byte).
  const chars = [...base];
  while (chars.length && enc.encode(chars.join("")).length > budget) chars.pop();
  base = chars.join("").replace(/[. ]+$/, "");
  return (base || "_") + ext;
}
