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

/** Tên tệp an toàn cho mọi hệ điều hành, giữ dấu tiếng Việt. */
export function safeFileName(name: string): string {
  const cleaned = nfc(name)
    .replace(/[<>:"/\\|?*\u0000-\u001f]/g, "-")
    .replace(/\s+/g, " ")
    .trim()
    .replace(/[. ]+$/, "");
  const reserved = /^(con|prn|aux|nul|com\d|lpt\d)$/i;
  return reserved.test(cleaned) || !cleaned ? `_${cleaned || "tai-lieu"}` : cleaned;
}
