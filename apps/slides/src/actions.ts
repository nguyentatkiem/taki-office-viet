import type { AnimClass, AnimPreset, SlideAnimation, TableStyleDef } from "@taki/pptx-engine";
import type { ChartType, Para, Run, Shape, ThemeModel, Transition } from "@taki/pptx-engine";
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
  table?: {
    rows: number;
    cols: number;
    hasCells: boolean;
    canMerge: boolean;
    canSplit: boolean;
    fill?: string | null;
    /** Kiểu bảng hiện tại và cờ tùy chọn kiểu. */
    style: TableStyleOptions & { styleId?: string };
    /** Kiểu tùy biến có trong bản trình chiếu (đọc từ tableStyles.xml). */
    fileStyles: TableStyleDef[];
  };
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
  /** Đổi kiểu bảng (bỏ nền/viền đặt trực tiếp như PowerPoint) hoặc chỉ đổi cờ tùy chọn kiểu. */
  addAnim(cls: AnimClass, preset: AnimPreset): void;
  /** `iterate: null`: bỏ chạy theo từ/chữ cái (cả đoạn một lúc). */
  updateAnim(id: string, patch: Partial<Pick<SlideAnimation, "cls" | "preset" | "dir" | "trigger" | "duration" | "delay">> & { onShape?: string | null; iterate?: SlideAnimation["iterate"] | null }): void;
  /** Dựng theo đoạn văn: tách hiệu ứng thành một hiệu ứng cho mỗi đoạn (bấm lần lượt), hoặc gộp lại cả hình. */
  animByParagraph(id: string, on: boolean): void;
  /** Xem trước hoạt ảnh của slide trên vùng soạn (bấm lại để dừng). */
  previewAnims(): void;
  removeAnim(id: string): void;
  moveAnim(id: string, delta: number): void;
  selectAnim(id: string | undefined): void;
  toggleAnimPane(): void;
  tableStyle(patch: Partial<TableStyleOptions> & { styleId?: string; def?: TableStyleDef }): void;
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
  anims: SlideAnimation[];
  /** Hiệu ứng đang chọn trong ngăn hoạt ảnh. */
  animSel?: string;
  animPane: boolean;
  /** Đang xem trước hoạt ảnh trên vùng soạn. */
  previewing: boolean;
  /** Số đoạn văn của đối tượng theo Shape.id (cho tùy chọn dựng theo đoạn). */
  paraCounts: Record<string, number>;
  /** Tên hiển thị của đối tượng theo Shape.id (cho ngăn hoạt ảnh). */
  shapeNames: Record<string, string>;
  /** Có đối tượng sửa được đang chọn (để thêm hiệu ứng). */
  canAddAnim: boolean;
  /** Đối tượng biểu đồ đang chọn: undefined = không chọn; chuỗi = lý do chỉ đọc; "" = sửa được. */
  chartSel?: string;
}

export interface TableStyleOptions {
  firstRow: boolean;
  lastRow: boolean;
  bandRow: boolean;
  firstCol: boolean;
  lastCol: boolean;
  bandCol: boolean;
}
