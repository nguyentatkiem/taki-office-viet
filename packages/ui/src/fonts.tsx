/**
 * Phông tiếng Việt đóng gói sẵn trong ứng dụng (gói @fontsource, OFL-1.1 / Apache-2.0): dùng được khi không có mạng
 * và trên máy chưa cài phông đó. Mỗi phông có bộ ký tự latin + vietnamese, đậm 400/700 (nghiêng nếu phông có).
 * Hiển thị trong ứng dụng: `apps/shell/src/renderer/fonts.ts` nạp @font-face; xuất PDF/in: nhúng phông được dùng
 * dưới dạng data URI vào HTML in (cửa sổ in chỉ cho font-src data:).
 */
import type { ReactNode } from "react";

export type FontGroup = "sans" | "serif" | "display" | "mono";

export interface BundledFont {
  family: string;
  /** Tên gói @fontsource (thư mục trong node_modules/@fontsource). */
  pkg: string;
  group: FontGroup;
  /** Phông thay thế cùng số đo (dàn trang không xê dịch) cho phông văn phòng phổ biến. */
  metricFor?: string;
}

export const BUNDLED_FONTS: readonly BundledFont[] = [
  { family: "Be Vietnam Pro", pkg: "be-vietnam-pro", group: "sans" },
  { family: "Arimo", pkg: "arimo", group: "sans", metricFor: "Arial" },
  { family: "Inter", pkg: "inter", group: "sans" },
  { family: "Roboto", pkg: "roboto", group: "sans" },
  { family: "Open Sans", pkg: "open-sans", group: "sans" },
  { family: "Noto Sans", pkg: "noto-sans", group: "sans" },
  { family: "Source Sans 3", pkg: "source-sans-3", group: "sans" },
  { family: "Montserrat", pkg: "montserrat", group: "sans" },
  { family: "Nunito", pkg: "nunito", group: "sans" },
  { family: "Mulish", pkg: "mulish", group: "sans" },
  { family: "Lexend", pkg: "lexend", group: "sans" },
  { family: "Quicksand", pkg: "quicksand", group: "sans" },
  { family: "Raleway", pkg: "raleway", group: "sans" },
  { family: "Josefin Sans", pkg: "josefin-sans", group: "sans" },
  { family: "Oswald", pkg: "oswald", group: "sans" },
  { family: "Tinos", pkg: "tinos", group: "serif", metricFor: "Times New Roman" },
  { family: "Noto Serif", pkg: "noto-serif", group: "serif" },
  { family: "Source Serif 4", pkg: "source-serif-4", group: "serif" },
  { family: "Lora", pkg: "lora", group: "serif" },
  { family: "Merriweather", pkg: "merriweather", group: "serif" },
  { family: "Playfair Display", pkg: "playfair-display", group: "serif" },
  { family: "EB Garamond", pkg: "eb-garamond", group: "serif" },
  { family: "Roboto Slab", pkg: "roboto-slab", group: "serif" },
  { family: "Bitter", pkg: "bitter", group: "serif" },
  { family: "Dancing Script", pkg: "dancing-script", group: "display" },
  { family: "Pacifico", pkg: "pacifico", group: "display" },
  { family: "Lobster", pkg: "lobster", group: "display" },
  { family: "Charm", pkg: "charm", group: "display" },
  { family: "Sriracha", pkg: "sriracha", group: "display" },
  { family: "Comfortaa", pkg: "comfortaa", group: "display" },
  { family: "Cousine", pkg: "cousine", group: "mono", metricFor: "Courier New" },
  { family: "Roboto Mono", pkg: "roboto-mono", group: "mono" },
];

const BY_NAME = new Map(BUNDLED_FONTS.map((f) => [f.family.toLowerCase(), f]));

export function bundledFont(name: string | undefined | null): BundledFont | undefined {
  return name ? BY_NAME.get(name.trim().replace(/^["']|["']$/g, "").toLowerCase()) : undefined;
}

const escRe = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
/** Tên phông đứng riêng (trong font-family, thuộc tính style, CSS): không khớp “Inter” trong “Interval”. */
const DELIM = `(?:^|$|[\\s"'\`,;:]|&quot;|&#39;)`;
const FAMILY_RES = BUNDLED_FONTS.map((f) => [f, new RegExp(`${DELIM}${escRe(f.family)}(?=${DELIM})`, "i")] as const);

/** Phông đóng gói được nhắc tới trong HTML/CSS (có thể thừa — chỉ làm tăng dung lượng bản in, không sai). */
export function bundledFontsIn(html: string): BundledFont[] {
  return FAMILY_RES.filter(([, re]) => re.test(html)).map(([f]) => f);
}

const GROUP_LABEL: Record<FontGroup, string> = {
  sans: "Phông tiếng Việt — không chân",
  serif: "Phông tiếng Việt — có chân",
  display: "Phông tiếng Việt — trang trí, viết tay",
  mono: "Phông tiếng Việt — đơn cách",
};

/**
 * Các <option> cho ô chọn phông: phông đang dùng (nếu ngoài danh sách), phông của máy mà trình soạn gợi ý,
 * rồi phông đóng gói theo nhóm. Phông vừa có trong danh sách máy vừa được đóng gói chỉ hiện ở nhóm đóng gói.
 */
export function FontOptions(p: { system: readonly string[]; current?: readonly (string | undefined | null)[]; label?: (f: string) => ReactNode; preview?: boolean }): ReactNode {
  const label = p.label ?? ((f: string) => f);
  const sys = p.system.filter((f) => !bundledFont(f));
  const listed = new Set([...sys, ...BUNDLED_FONTS.map((f) => f.family)].map((f) => f.toLowerCase()));
  const extra = [...new Set((p.current ?? []).filter((f): f is string => !!f && !listed.has(f.toLowerCase())))];
  const opt = (f: string) => (
    <option key={f} value={f} style={p.preview ? { fontFamily: `"${f}"` } : undefined}>
      {label(f)}
    </option>
  );
  return (
    <>
      {extra.map(opt)}
      <optgroup label="Phông của máy">{sys.map(opt)}</optgroup>
      {(Object.keys(GROUP_LABEL) as FontGroup[]).map((g) => (
        <optgroup key={g} label={GROUP_LABEL[g]}>
          {BUNDLED_FONTS.filter((f) => f.group === g).map((f) => opt(f.family))}
        </optgroup>
      ))}
    </>
  );
}
