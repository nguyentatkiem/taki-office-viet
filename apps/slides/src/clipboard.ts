/* =====================================================================
 * Bảng tạm đối tượng dùng chung giữa các bản trình chiếu đang mở (cùng cửa sổ).
 * Dán sang bản khác: giữ diện mạo nguồn — màu/phông theo theme nguồn được ghi cứng,
 * kiểu bảng không có trong tệp đích (hoặc theme khác) được "nướng" thành nền/chữ/viền trực tiếp,
 * ảnh/biểu đồ tạo part mới trong tệp đích. Video/âm thanh không dán được sang tệp khác.
 * ===================================================================== */

import { bakeTableStyle, isBuiltinTableStyle, themedShape, type Para, type Shape, type ThemeModel } from "@taki/pptx-engine";

export interface ShapeClip {
  /** Mã của trình biên tập nguồn (so sánh tham chiếu). */
  source: object;
  shapes: Shape[];
  theme?: ThemeModel;
}

let current: ShapeClip | null = null;

export const shapeClipboard = {
  get: (): ShapeClip | null => current,
  set: (c: ShapeClip | null) => {
    current = c;
  },
};

const THEME_KEYS = ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];

export function themesDiffer(a: ThemeModel | undefined, b: ThemeModel | undefined): boolean {
  if (!a || !b) return !!a !== !!b;
  return a.major !== b.major || a.minor !== b.minor || THEME_KEYS.some((k) => (a.colors[k] ?? "").toUpperCase() !== (b.colors[k] ?? "").toUpperCase());
}

function stripParas(p: Para[] | undefined): Para[] | undefined {
  return p?.map((x) => ({
    ...x,
    runs: x.runs.map((r) => {
      const n = { ...r };
      delete n.colorRef;
      delete n.fontRef;
      return n;
    }),
  }));
}

/** Bỏ tham chiếu theme (giữ giá trị hex/phông đã tính theo theme nguồn). */
function stripThemeRefs(s: Shape): Shape {
  const n: Shape = { ...s };
  delete n.fillRef;
  delete n.lineRef;
  delete n.defaultColorRef;
  delete n.defaultFontRef;
  if (n.paragraphs) n.paragraphs = stripParas(n.paragraphs);
  if (n.table) n.table = { ...n.table, rows: n.table.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, paras: stripParas(c.paras) ?? c.paras })) })) };
  if (n.children) n.children = n.children.map(stripThemeRefs);
  return n;
}

/**
 * Chuẩn bị đối tượng dán sang bản trình chiếu khác.
 * `tableStyleIds`: GUID kiểu bảng định nghĩa trong tableStyles.xml của tệp đích.
 */
export function adaptForDeck(shapes: Shape[], src: ThemeModel | undefined, dst: { theme?: ThemeModel; tableStyleIds: Set<string> }): { shapes: Shape[]; skipped: number; baked: number } {
  const differ = themesDiffer(src, dst.theme);
  let skipped = 0;
  let baked = 0;
  const out: Shape[] = [];
  for (const s0 of shapes) {
    if (s0.media) {
      skipped++;
      continue;
    }
    let s = structuredClone(s0);
    if (differ && src) s = stripThemeRefs(themedShape(s, src));
    if (s.image) s.image = { dataUri: s.image.dataUri };
    if (s.chart) {
      s.chart = { ...s.chart };
      delete s.chart.target;
    }
    if (s.table?.styleInfo) {
      const st = s.table.styleInfo;
      const id = st.styleId?.toUpperCase();
      const available = !!id && (dst.tableStyleIds.has(id) || isBuiltinTableStyle(id));
      if (differ || !available) {
        s.table = bakeTableStyle(s.table);
        baked++;
      }
    }
    out.push(s);
  }
  return { shapes: out, skipped, baked };
}
