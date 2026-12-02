/** Mô hình trung gian (không phụ thuộc định dạng) giữa bộ đọc tệp cũ/ODF và bộ ghi OOXML. */

export interface SheetCell {
  /** Giá trị: số (kể cả ngày dạng số sê-ri), chuỗi, logic, hoặc lỗi dạng "#DIV/0!". */
  v: number | string | boolean | null;
  error?: boolean;
  /** Công thức kiểu Excel A1, không có dấu "=". */
  f?: string;
  numFmt?: string;
  bold?: boolean;
  italic?: boolean;
}

export interface Sheet {
  name: string;
  hidden?: boolean;
  /** Khóa "r,c" (0-based). */
  cells: Map<string, SheetCell>;
  merges: { r1: number; c1: number; r2: number; c2: number }[];
  /** Độ rộng cột theo đơn vị ký tự Excel. */
  colWidths: Map<number, number>;
}

export interface Workbook {
  sheets: Sheet[];
  date1904?: boolean;
}

export type Run = { text: string; bold?: boolean; italic?: boolean; underline?: boolean; strike?: boolean; color?: string; sizePt?: number; font?: string; link?: string };
export type Para = {
  type: "p";
  runs: (Run | { image: Uint8Array; ext: "png" | "jpg" | "gif" | "bmp"; widthPx: number; heightPx: number })[];
  heading?: 1 | 2 | 3 | 4 | 5 | 6;
  align?: "left" | "center" | "right" | "justify";
  list?: { level: number; ordered: boolean };
};
export type Table = { type: "table"; /** Số cột khai báo (ODT table:table-column) — kẹp ô gộp theo bảng thật. */ cols?: number; rows: { cells: { blocks: Para[]; colSpan?: number; rowSpan?: number }[] }[] };
export type TextDoc = { blocks: (Para | Table)[] };

export interface SlideBox {
  /** Tọa độ theo inch. */
  x: number;
  y: number;
  w: number;
  h: number;
  kind: "title" | "body" | "text" | "image";
  paragraphs?: { text: string; level: number; bullet: boolean; bold?: boolean; sizePt?: number }[];
  image?: { data: Uint8Array; ext: "png" | "jpg" | "gif" | "svg" };
}
export interface Deck {
  widthIn: number;
  heightIn: number;
  slides: { boxes: SlideBox[]; notes?: string }[];
}

export const cellKey = (r: number, c: number) => `${r},${c}`;

/** Giới hạn chống tệp “nổ” khi dựng mô hình. */
export const LIMITS = {
  maxCells: 2_000_000,
  maxRows: 1_048_576,
  maxCols: 16_384,
  maxSheets: 255,
  maxSlides: 2000,
  maxBlocks: 200_000,
};
