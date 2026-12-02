/** Mô hình bản trình chiếu dùng cho editor (đơn vị EMU; 914400 EMU = 1 inch). */
export const EMU_PER_INCH = 914400;
export const EMU_PER_PX = 9525; // 96 dpi
export const EMU_PER_PT = 12700;

export interface Run {
  text: string;
  b?: boolean;
  i?: boolean;
  u?: boolean;
  strike?: boolean;
  /** Màu tô sáng (hex). */
  highlight?: string;
  /** Cỡ chữ (pt). */
  sz?: number;
  /** Màu hex không có # (ví dụ "1F2937"). */
  color?: string;
  font?: string;
}

export interface Para {
  align?: "l" | "ctr" | "r" | "just";
  runs: Run[];
  bullet?: boolean | "num";
  level?: number;
  /** Giãn dòng theo bội số (1 = đơn). */
  lineSpacing?: number;
  /** Khoảng cách trước/sau đoạn (pt). */
  spaceBefore?: number;
  spaceAfter?: number;
}

export type ShapeKind = "text" | "rect" | "ellipse" | "line" | "image" | "group" | "table" | "other";

export interface Shape {
  id: string;
  spId?: number;
  kind: ShapeKind;
  name: string;
  x: number;
  y: number;
  w: number;
  h: number;
  rot: number;
  flipH?: boolean;
  flipV?: boolean;
  fill?: string | null;
  line?: { color: string; width: number } | null;
  paragraphs?: Para[];
  /** Neo dọc của khung chữ. */
  anchor?: "t" | "ctr" | "b";
  /** Cỡ chữ mặc định kế thừa từ layout/master (pt) để hiển thị. */
  defaultSz?: number;
  defaultColor?: string;
  defaultFont?: string;
  image?: { dataUri: string; target?: string };
  placeholder?: { type?: string; idx?: string };
  editable: boolean;
  /** Mô tả loại đối tượng chưa hỗ trợ (chart, smartart…). */
  label?: string;
}

export interface Slide {
  key: string;
  /** Đường dẫn part gốc, null với slide mới. */
  path: string | null;
  /** Slide nhân bản từ part này (giữ XML/rels gốc khi lưu). */
  source?: string;
  hidden: boolean;
  layoutName?: string;
  layoutPath?: string;
  background?: string;
  shapes: Shape[];
  /** Đối tượng trang trí từ master/layout (chỉ hiển thị, không lưu). */
  underlay?: Shape[];
  notesText?: string;
}

export interface Deck {
  size: { cx: number; cy: number };
  slides: Slide[];
}

export type PptxWarning = "masterNotes" | "media" | "charts" | "transitions" | "hiddenSlides" | "smartArt" | "customGeometry" | "groups" | "tables" | "animations";

let counter = 0;
export function newId(prefix = "n"): string {
  counter++;
  return `${prefix}-${Date.now().toString(36)}-${counter.toString(36)}-${Math.random().toString(36).slice(2, 6)}`;
}

export function shapeText(s: Shape): string {
  return (s.paragraphs ?? []).map((p) => p.runs.map((r) => r.text).join("")).join("\n");
}

export function cloneDeck(d: Deck): Deck {
  return JSON.parse(JSON.stringify(d));
}
