import type { TableStyleDef } from "./tablestyles";
import type { SlideAnimation } from "./animations";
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
  /** Màu lấy từ theme (khóa scheme gốc: accent1, tx1…). Có ref → màu theo theme hiện tại. */
  colorRef?: string;
  /** Phông theme (+mj-lt / +mn-lt). */
  fontRef?: "+mj" | "+mn";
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

export type ShapeKind = "text" | "rect" | "ellipse" | "line" | "image" | "group" | "table" | "chart" | "other";

export type ChartType = "col" | "bar" | "line" | "pie" | "area";

export interface ChartSeries {
  name: string;
  values: (number | null)[];
  color?: string;
}

/** Biểu đồ (c:chartSpace). Biểu đồ có sẵn được dựng lại chỉ khi người dùng sửa dữ liệu. */
export interface ChartModel {
  type: ChartType;
  title?: string;
  categories: string[];
  series: ChartSeries[];
  showLabels?: boolean;
  showLegend?: boolean;
  /** Part biểu đồ trong gói (ppt/charts/chartN.xml); không có với biểu đồ mới. */
  target?: string;
  /** Kiểu gốc không dựng lại được (scatter, combo…): chỉ hiển thị. */
  readOnlyReason?: string;
}

export interface CellBorder {
  color: string;
  /** EMU. */
  width: number;
}

export interface TableCell {
  paras: Para[];
  /** Màu nền đặt trực tiếp trên ô (a:tcPr): hex; null = không tô (a:noFill); undefined = theo kiểu bảng. */
  fill?: string | null;
  /** Màu nền do kiểu bảng (tableStyleId + firstRow/bandRow) tạo ra — chỉ để hiển thị, không ghi. */
  styleFill?: string;
  /** Chữ mặc định do kiểu bảng (hàng tiêu đề): chỉ hiển thị, không ghi vào run. */
  styleColor?: string;
  styleBold?: boolean;
  styleItalic?: boolean;
  /** Viền do kiểu bảng tạo ra (chỉ hiển thị; viền đặt trực tiếp ưu tiên hơn). */
  styleBorders?: Partial<Record<"l" | "r" | "t" | "b", CellBorder>>;
  span?: number;
  rowSpan?: number;
  /** Ô bị gộp vào ô khác (không vẽ). */
  merged?: boolean;
  anchor?: "t" | "ctr" | "b";
  /** Viền đặt trực tiếp: undefined = giữ/không đặt; null = không viền. */
  borders?: Partial<Record<"l" | "r" | "t" | "b", CellBorder | null>>;
  /** Khóa ô gốc trong tệp (r{hàng}c{cột}) — giữ nguyên XML ô không sửa khi lưu. */
  key?: string;
}

export interface TableRow {
  h: number;
  cells: TableCell[];
  /** Khóa hàng gốc (r{chỉ số}). */
  key?: string;
}

export interface TableModel {
  cols: number[];
  rows: TableRow[];
  /** Khóa cột gốc (c{chỉ số}) song song với cols. */
  colKeys?: (string | undefined)[];
  /** Kiểu bảng gốc (tableStyleId + cờ hàng tiêu đề/xen kẽ): chỉ để tính màu hiển thị theo vị trí, không ghi. */
  styleInfo?: {
    firstRow: boolean;
    bandRow: boolean;
    firstCol?: boolean;
    lastRow?: boolean;
    lastCol?: boolean;
    bandCol?: boolean;
    /** accent1 của theme lúc tính (giữ tương thích). */
    accent: string;
    styleId?: string;
    /** Định nghĩa kiểu (đọc từ tableStyles.xml hoặc danh mục dựng sẵn) — để tính màu hiển thị. */
    def?: TableStyleDef;
    /** Bảng màu theme dùng để tính màu kiểu. */
    colors?: Record<string, string>;
  };
}

export interface MediaRef {
  kind: "video" | "audio";
  /** Part media trong gói (ppt/media/...). */
  target?: string;
  mime?: string;
  /** Liên kết ngoài (không phát trong ứng dụng). */
  external?: string;
}

export type TransitionType = "none" | "fade" | "push" | "wipe" | "split" | "cover";

export interface Transition {
  type: TransitionType;
  dir?: "l" | "r" | "u" | "d";
  /** Thời lượng (ms). */
  duration: number;
  /** Kiểu gốc không thuộc danh sách hỗ trợ (giữ nguyên khi lưu nếu không đổi). */
  original?: string;
}

export interface AnimationInfo {
  kind: string;
  target: string;
}

export interface ThemeModel {
  name?: string;
  colors: Record<string, string>;
  major: string;
  minor: string;
}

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
  fillRef?: string;
  lineRef?: string;
  defaultColorRef?: string;
  defaultFontRef?: "+mj" | "+mn";
  chart?: ChartModel;
  table?: TableModel;
  media?: MediaRef;
  /** Con của nhóm, toạ độ đã quy về slide. */
  children?: Shape[];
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
  backgroundRef?: string;
  /** Ảnh nền (data URI); có thì ưu tiên hơn màu nền. */
  backgroundImage?: { dataUri: string; target?: string };
  transition?: Transition;
  /** Hoạt ảnh đối tượng (chuỗi chính p:timing) theo thứ tự chạy. */
  anims?: SlideAnimation[];
  shapes: Shape[];
  /** Đối tượng trang trí từ master/layout (chỉ hiển thị, không lưu). */
  underlay?: Shape[];
  notesText?: string;
}

export interface Deck {
  size: { cx: number; cy: number };
  slides: Slide[];
  /** Theme hiện tại (màu, phông). Đổi theme ghi lại theme part khi lưu. */
  theme?: ThemeModel;
  /** Khi đổi kích thước slide: "scale" co giãn cả layout/master, "keep" giữ nguyên. */
  sizeMode?: "scale" | "keep";
}

export type PptxWarning = "masterNotes" | "media" | "charts" | "transitions" | "hiddenSlides" | "smartArt" | "customGeometry" | "groups" | "tables" | "tablesReadOnly" | "animations";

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
