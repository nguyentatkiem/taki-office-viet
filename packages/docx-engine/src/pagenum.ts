/** Định dạng số trang của Word (w:pgNumType w:fmt) — module nhỏ, không phụ thuộc, dùng được ở Main. */
export type PageNumberFormat = "decimal" | "lowerRoman" | "upperRoman" | "lowerLetter" | "upperLetter";

/** Số trang theo định dạng Word. */
export function formatPageNumber(n: number, fmt: PageNumberFormat = "decimal"): string {
  if (fmt === "decimal" || n <= 0) return String(n);
  if (fmt === "lowerRoman" || fmt === "upperRoman") {
    if (n >= 4000) return String(n);
    const map: [number, string][] = [[1000, "m"], [900, "cm"], [500, "d"], [400, "cd"], [100, "c"], [90, "xc"], [50, "l"], [40, "xl"], [10, "x"], [9, "ix"], [5, "v"], [4, "iv"], [1, "i"]];
    let r = "";
    let v = n;
    for (const [k, s] of map) while (v >= k) ((r += s), (v -= k));
    return fmt === "upperRoman" ? r.toUpperCase() : r;
  }
  // Word: a..z, aa..zz, aaa… (lặp chữ).
  const ch = String.fromCharCode(97 + ((n - 1) % 26)).repeat(Math.floor((n - 1) / 26) + 1);
  return fmt === "upperLetter" ? ch.toUpperCase() : ch;
}

