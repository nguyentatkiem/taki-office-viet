import type { Para, Run, Shape } from "@taki/pptx-engine";
import type { AlignMode, LayerMove } from "./ops";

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
  present(fromCurrent: boolean): void;
  zoom(dir: 1 | -1 | 0): void;
  togglePanel(): void;
  undo(): void;
  redo(): void;
}
