import type { LegacyEncoding } from "./convert";

export type FontKind = "tcvn3" | "vni" | "legacy-other" | "symbol" | "unicode";

export interface FontInfo {
  name: string;
  kind: FontKind;
  /** Phông TCVN3 họ "H" (.VnTimeH): chữ hiển thị HOA. */
  uppercase: boolean;
  /** Phông Unicode đề xuất thay thế. */
  suggestion: string | null;
  /** Số lần xuất hiện (runs/khai báo). */
  count: number;
}

const SUGGEST: [RegExp, string][] = [
  [/^\.?vn(time|times)|^vni-?times|^vni-?(centur|book|souvenir)/i, "Times New Roman"],
  [/^\.?vnarial|^\.?vnhelvet|^vni-?(helve|arial|univer)/i, "Arial"],
  [/^\.?vn(avant|courier)|^vni-?(cour|typewriter)/i, "Courier New"],
  [/^\.?vn(cooper|bodoni|garamond)|^vni-?(cooper|bodon|garam)/i, "Times New Roman"],
  [/^\.?vn(tahoma)|^vni-?tahoma/i, "Tahoma"],
  [/^\.?vn(verdana)|^vni-?verdana/i, "Verdana"],
];

/** Phân loại tên phông theo bảng mã. */
export function classifyFont(name: string): Omit<FontInfo, "count"> {
  const n = name.trim();
  let kind: FontKind = "unicode";
  if (/^\.vn/i.test(n)) kind = "tcvn3";
  else if (/^vni[- ]/i.test(n)) kind = "vni";
  else if (/^(vps|vk |bk |vietware|vn3|abc )/i.test(n)) kind = "legacy-other";
  else if (/^(symbol|wingdings|webdings|marlett)/i.test(n)) kind = "symbol";
  const uppercase = kind === "tcvn3" && /h$/i.test(n.replace(/\s*(bold|italic|regular)$/i, ""));
  let suggestion: string | null = null;
  if (kind === "tcvn3" || kind === "vni" || kind === "legacy-other") {
    suggestion = SUGGEST.find(([re]) => re.test(n.replace(/^\./, "").replace(/^\./, "")) || re.test(n))?.[1] ?? "Times New Roman";
  }
  return { name: n, kind, uppercase, suggestion };
}

export function encodingOfFont(name: string): LegacyEncoding | null {
  const k = classifyFont(name).kind;
  return k === "tcvn3" ? "tcvn3" : k === "vni" ? "vni" : null;
}

/** Phông thiếu trên máy (available: danh sách tên hoặc hàm kiểm tra). */
export function missingFonts(fonts: (string | FontInfo)[], available: string[] | ((name: string) => boolean)): string[] {
  const has =
    typeof available === "function"
      ? available
      : (() => {
          const set = new Set(available.map((a) => a.toLowerCase()));
          return (n: string) => set.has(n.toLowerCase());
        })();
  return fonts.map((f) => (typeof f === "string" ? f : f.name)).filter((n) => !has(n));
}
