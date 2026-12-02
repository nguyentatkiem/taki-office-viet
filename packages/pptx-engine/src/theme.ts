import type { Para, Shape, Slide, TableModel, ThemeModel } from "./model";
import { restyle } from "./table";
import { child, el, els, find, setAttr, type XDoc } from "./xml";

/** Khóa màu theme theo thứ tự trong a:clrScheme. */
export const THEME_COLOR_KEYS = ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"] as const;

/** Ánh xạ schemeClr trong slide (tx1, bg1…) sang khóa clrScheme. */
export function schemeKey(ref: string): string {
  return ({ tx1: "dk1", tx2: "dk2", bg1: "lt1", bg2: "lt2" } as Record<string, string>)[ref] ?? ref;
}

/** Màu theo theme: có ref thì lấy màu theme hiện tại, không thì giữ hex. */
export function themed(hex: string | undefined, ref: string | undefined, theme: ThemeModel | undefined): string | undefined {
  if (ref && theme) return theme.colors[schemeKey(ref)] ?? hex;
  return hex;
}

function themedParas(paras: Para[] | undefined, theme: ThemeModel): Para[] | undefined {
  if (!paras) return paras;
  return paras.map((p) => ({
    ...p,
    runs: p.runs.map((r) => {
      if (!r.colorRef && !r.fontRef) return r;
      const n = { ...r };
      if (r.colorRef) n.color = themed(r.color, r.colorRef, theme);
      if (r.fontRef) n.font = r.fontRef === "+mj" ? theme.major : theme.minor;
      return n;
    }),
  }));
}

export function themedShape(s: Shape, theme: ThemeModel): Shape {
  const n: Shape = { ...s };
  if (s.fillRef && s.fill) n.fill = themed(s.fill, s.fillRef, theme);
  if (s.lineRef && s.line) n.line = { ...s.line, color: themed(s.line.color, s.lineRef, theme)! };
  if (s.defaultColorRef) n.defaultColor = themed(s.defaultColor, s.defaultColorRef, theme);
  if (s.defaultFontRef) n.defaultFont = s.defaultFontRef === "+mj" ? theme.major : theme.minor;
  if (s.paragraphs) n.paragraphs = themedParas(s.paragraphs, theme);
  if (s.children) n.children = s.children.map((c) => themedShape(c, theme));
  if (s.table) n.table = themedTable(s.table, theme);
  if (s.chart && !s.chart.target) {
    // Biểu đồ mới: màu chuỗi theo accent của theme
    n.chart = { ...s.chart, series: s.chart.series.map((x, i) => (x.color ? x : { ...x, color: theme.colors[`accent${(i % 6) + 1}`] })) };
  }
  return n;
}

/** Bảng: chữ ô theo theme; màu kiểu bảng (tiêu đề/xen kẽ/viền) tính lại theo bảng màu của theme hiện tại. */
function themedTable(t: TableModel, theme: ThemeModel): TableModel {
  const accent = theme.colors.accent1;
  const changed = !!t.styleInfo && THEME_COLOR_KEYS.some((k) => (t.styleInfo!.colors?.[k] ?? (k === "accent1" ? t.styleInfo!.accent : undefined))?.toUpperCase() !== theme.colors[k]?.toUpperCase());
  const n: TableModel = {
    ...t,
    styleInfo: t.styleInfo && changed ? { ...t.styleInfo, accent: accent ?? t.styleInfo.accent, colors: { ...theme.colors } } : t.styleInfo,
    rows: t.rows.map((row) => ({ ...row, cells: row.cells.map((c) => ({ ...c, paras: themedParas(c.paras, theme) ?? c.paras })) })),
  };
  if (changed) restyle(n);
  return n;
}

/** Áp theme hiện tại lên slide để hiển thị (không đổi model). */
export function themedSlide(slide: Slide, theme: ThemeModel | undefined): Slide {
  if (!theme) return slide;
  return {
    ...slide,
    background: slide.backgroundRef ? themed(slide.background, slide.backgroundRef, theme) : slide.background,
    shapes: slide.shapes.map((s) => themedShape(s, theme)),
    underlay: slide.underlay?.map((s) => themedShape(s, theme)),
  };
}

/** 6 theme dựng sẵn, phông hỗ trợ đầy đủ tiếng Việt. */
export const THEME_PRESETS: (ThemeModel & { name: string })[] = [
  {
    name: "Văn phòng",
    major: "Arial",
    minor: "Arial",
    colors: { dk1: "000000", lt1: "FFFFFF", dk2: "44546A", lt2: "E7E6E6", accent1: "4472C4", accent2: "ED7D31", accent3: "A5A5A5", accent4: "FFC000", accent5: "5B9BD5", accent6: "70AD47", hlink: "0563C1", folHlink: "954F72" },
  },
  {
    name: "Xanh TAKI",
    major: "Segoe UI",
    minor: "Segoe UI",
    colors: { dk1: "1F2937", lt1: "FFFFFF", dk2: "1A3A6B", lt2: "E8EEF8", accent1: "1F5FD1", accent2: "17A2B8", accent3: "F59E0B", accent4: "10B981", accent5: "6366F1", accent6: "EF4444", hlink: "1F5FD1", folHlink: "6B46C1" },
  },
  {
    name: "Sen hồng",
    major: "Montserrat",
    minor: "Roboto",
    colors: { dk1: "2D1B2E", lt1: "FFFFFF", dk2: "7A2E5A", lt2: "FCEEF3", accent1: "D94F86", accent2: "F2A541", accent3: "7FB069", accent4: "6C5B7B", accent5: "C06C84", accent6: "355C7D", hlink: "B83B6F", folHlink: "6C5B7B" },
  },
  {
    name: "Lúa xanh",
    major: "Roboto",
    minor: "Roboto",
    colors: { dk1: "1B2E1F", lt1: "FFFFFF", dk2: "2F5D34", lt2: "EEF6EA", accent1: "3C8D2F", accent2: "8BC34A", accent3: "C9A227", accent4: "2E7D7A", accent5: "6D8B3A", accent6: "A0522D", hlink: "2E7D32", folHlink: "6D4C41" },
  },
  {
    name: "Hoàng hôn",
    major: "Times New Roman",
    minor: "Arial",
    colors: { dk1: "2B1A12", lt1: "FFFFFF", dk2: "8A3B12", lt2: "FFF2E6", accent1: "E2621B", accent2: "F4A62A", accent3: "C0392B", accent4: "8E44AD", accent5: "D35400", accent6: "16A085", hlink: "C0392B", folHlink: "8E44AD" },
  },
  {
    name: "Mực tàu",
    major: "Noto Serif",
    minor: "Noto Sans",
    colors: { dk1: "111827", lt1: "FFFFFF", dk2: "1F2937", lt2: "F3F4F6", accent1: "374151", accent2: "B91C1C", accent3: "6B7280", accent4: "D4A017", accent5: "1E3A8A", accent6: "065F46", hlink: "1E3A8A", folHlink: "6B7280" },
  },
];

/** Ghi màu/phông vào theme part (a:theme). Trả về true nếu có thay đổi. */
export function patchThemeXml(doc: XDoc, theme: ThemeModel): boolean {
  let changed = false;
  const scheme = find(doc.root, "a:clrScheme");
  if (scheme) {
    for (const key of THEME_COLOR_KEYS) {
      const want = theme.colors[key];
      if (!want) continue;
      let node = child(scheme, `a:${key}`);
      if (!node) {
        node = el(`a:${key}`);
        scheme.children.push(node);
      }
      const cur = child(node, "a:srgbClr");
      if (cur && (cur.attrs.find(([k]) => k === "val")?.[1] ?? "").toUpperCase() === want.toUpperCase() && els(node).length === 1) continue;
      node.children = [el("a:srgbClr", { val: want.toUpperCase() })];
      changed = true;
    }
    if (theme.name) setAttr(scheme, "name", theme.name);
  }
  const setFont = (tag: string, face: string) => {
    const latin = child(find(doc.root, tag), "a:latin");
    if (!latin) return;
    const cur = latin.attrs.find(([k]) => k === "typeface")?.[1];
    if (cur !== face) {
      setAttr(latin, "typeface", face);
      // panose/charset gốc không còn đúng với phông mới
      setAttr(latin, "panose", undefined);
      changed = true;
    }
  };
  setFont("a:majorFont", theme.major);
  setFont("a:minorFont", theme.minor);
  return changed;
}

