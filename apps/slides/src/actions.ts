import type { AnimationInfo, ChartType, Para, Run, Shape, ThemeModel, Transition } from "@taki/pptx-engine";
import type { AlignMode, LayerMove, SlideRatio } from "./ops";

/** Giá trị định dạng hiện tại của vùng chọn (undefined/"mixed" = không đồng nhất). */
export interface FormatState {
  hasText: boolean;
  hasShape: boolean;
  count: number;
  editing: boolean;
  font?: string | "mixed";
  sz?: number | "mixed";
  b: boolean;
  i: boolean;
  u: boolean;
  strike: boolean;
  color?: string;
  highlight?: string;
  align?: Para["align"] | "mixed";
  anchor?: Shape["anchor"];
  bullet?: Para["bullet"] | "mixed";
  lineSpacing?: number | "mixed";
  spaceBefore?: number;
  spaceAfter?: number;
  fill?: string | null;
  line?: Shape["line"];
  geo?: { x: number; y: number; w: number; h: number; rot: number };
  canEditGeo: boolean;
  /** Bảng đang chọn (tab Bảng). */
  table?: { rows: number; cols: number; hasCells: boolean; canMerge: boolean; canSplit: boolean; fill?: string | null };
}

export interface SlideActions {
  runToggle(key: "b" | "i" | "u" | "strike"): void;
  runSet(patch: Partial<Run>): void;
  fontStep(dir: 1 | -1): void;
  paraSet(patch: Partial<Para>): void;
  indent(dir: 1 | -1): void;
  anchor(a: NonNullable<Shape["anchor"]>): void;
  fill(color: string | null): void;
  line(line: Shape["line"]): void;
  insert(kind: "text" | "rect" | "ellipse" | "line"): void;
  insertImage(): void;
  addSlide(): void;
  duplicateSlides(): void;
  deleteSlides(): void;
  toggleHidden(): void;
  clipboard(cmd: "copy" | "cut" | "paste"): void;
  align(mode: AlignMode): void;
  distribute(axis: "h" | "v"): void;
  layer(move: LayerMove): void;
  setGeo(patch: Partial<{ x: number; y: number; w: number; h: number; rot: number }>): void;
  present(fromCurrent: boolean, presenter?: boolean): void;
  applyTheme(theme: ThemeModel): void;
  setSlideSize(ratio: SlideRatio, mode: "scale" | "keep"): void;
  setBackground(color: string | null, all: boolean): void;
  backgroundImage(all: boolean): void;
  setTransition(t: Transition | undefined, all: boolean): void;
  previewTransition(): void;
  insertChart(type: ChartType): void;
  editChart(): void;
  zoom(dir: 1 | -1 | 0): void;
  insertTable(rows: number, cols: number): void;
  tableRow(below: boolean): void;
  tableCol(right: boolean): void;
  tableDeleteRows(): void;
  tableDeleteCols(): void;
  deleteTable(): void;
  tableMerge(): void;
  tableSplit(): void;
  tableBorders(mode: "all" | "none", color?: string, width?: number): void;
  togglePanel(): void;
  undo(): void;
  redo(): void;
}

/** Trạng thái tab Thiết kế / Chuyển tiếp / Hoạt ảnh. */
export interface DesignState {
  theme?: ThemeModel;
  ratio: string;
  background?: string;
  hasBgImage: boolean;
  transition?: Transition;
  animations: AnimationInfo[];
  /** Đối tượng biểu đồ đang chọn: undefined = không chọn; chuỗi = lý do chỉ đọc; "" = sửa được. */
  chartSel?: string;
}
