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
/**
 * Vị trí hình nổi (neo tại đoạn chứa run): độ lệch/khung theo twip so với mốc ngang/dọc, kiểu bao chữ, lớp.
 */
export type FloatAnchor = {
  xTw: number;
  yTw: number;
  wTw: number;
  hTw: number;
  relH: "margin" | "page" | "column" | "character";
  relV: "margin" | "page" | "paragraph" | "line";
  /** Căn theo mốc (thay cho độ lệch). */
  alignH?: "left" | "center" | "right" | "inside" | "outside";
  alignV?: "top" | "center" | "bottom" | "inside" | "outside";
  wrap: "square" | "topAndBottom" | "none" | "tight" | "through";
  /** Phía bao chữ (wrap square). */
  side?: "bothSides" | "left" | "right" | "largest";
  /** Nằm sau chữ (wrap none). */
  behind?: boolean;
  /** Thứ tự lớp (tăng dần). */
  z?: number;
};
/** Ảnh trong đoạn; EMF/WMF giữ nguyên dạng siêu tệp (phần ảnh image/x-emf, image/x-wmf). `anchor`: ảnh nổi. */
export type ImageRun = { image: Uint8Array; ext: "png" | "jpg" | "gif" | "bmp" | "emf" | "wmf"; widthPx: number; heightPx: number; anchor?: FloatAnchor; /** Ảnh nổi: xoay (độ), lật. */ rotate?: number; flipH?: boolean; flipV?: boolean };
/** Hình vẽ nổi (hình khối/đường/hộp chữ) → DrawingML wps:wsp (dự phòng VML). */
export type ShapeRun = {
  shape: {
    /** prstGeom OOXML (rect, ellipse, line, roundRect, …). */
    geom: string;
    fill?: string;
    line?: string;
    /** Độ dày viền (pt). */
    lineWidth?: number;
    flipH?: boolean;
    flipV?: boolean;
    /** Độ xoay (độ). */
    rotate?: number;
    /** Chữ trong hình (hộp chữ). */
    text?: Para[];
    /** Lề chữ EMU: trái, trên, phải, dưới. */
    inset?: [number, number, number, number];
    valign?: "top" | "middle" | "bottom";
    anchor: FloatAnchor;
  };
};
/** Nhận xét (comment): đầu/cuối phạm vi và dấu tham chiếu (id trong TextDoc.comments). */
export type CommentMarkRun = { comment: number; mark: "start" | "end" | "ref" };
/** Dấu tham chiếu chú thích (id trong TextDoc.footnotes/endnotes) hoặc trường số trang. */
export type NoteRefRun = { noteRef: number; endnote?: boolean };
export type FieldRun = { field: "page" | "numpages" };
export type Para = {
  type: "p";
  runs: (Run | ImageRun | NoteRefRun | FieldRun | ShapeRun | CommentMarkRun)[];
  heading?: 1 | 2 | 3 | 4 | 5 | 6;
  align?: "left" | "center" | "right" | "justify";
  /** id: danh sách riêng (đánh số lại từ đầu); format: kiểu số của mức này (mặc định thập phân). */
  list?: { level: number; ordered: boolean; id?: number; format?: "decimal" | "lowerLetter" | "upperLetter" | "lowerRoman" | "upperRoman" };
  /** Thụt lề (twip). */
  indent?: { left?: number; right?: number; firstLine?: number; hanging?: number };
  /** Giãn đoạn (twip) và giãn dòng (auto: 240 = đơn; exact/atLeast: twip). */
  spacing?: { before?: number; after?: number; line?: number; lineRule?: "auto" | "exact" | "atLeast" };
  /** Sang trang trước đoạn. */
  pageBreakBefore?: boolean;
};
export type Table = {
  type: "table";
  /** Số cột khai báo (ODT table:table-column) — kẹp ô gộp theo bảng thật. */
  cols?: number;
  /** Độ rộng cột (twip) từ tệp nguồn, nếu đọc được. */
  colWidthsTw?: number[];
  rows: { cells: { blocks: Para[]; colSpan?: number; rowSpan?: number; /** Màu nền ô RRGGBB. */ shade?: string }[] }[];
};
export type HeaderSet = { default?: (Para | Table)[]; first?: (Para | Table)[]; even?: (Para | Table)[] };
/** Một phần (section): khổ giấy/lề theo twip, đầu/chân trang. */
export interface DocSection {
  blocks: (Para | Table)[];
  page?: { widthTw: number; heightTw: number; landscape?: boolean; margin?: { top?: number; right?: number; bottom?: number; left?: number; header?: number; footer?: number } };
  /** Trang đầu có đầu/chân trang riêng. */
  titlePage?: boolean;
  /** Kiểu ngắt: liền mạch, sang trang, sang trang chẵn/lẻ. */
  start?: "continuous" | "nextPage" | "evenPage" | "oddPage";
  headers?: HeaderSet;
  footers?: HeaderSet;
}
export type TextDoc = {
  blocks: (Para | Table)[];
  /** Khi có: dùng thay `blocks` (mỗi phần có khổ giấy/đầu-chân trang riêng). */
  sections?: DocSection[];
  /** Đầu/chân trang chẵn–lẻ khác nhau. */
  evenAndOdd?: boolean;
  /** Nội dung chú thích cuối trang / cuối tài liệu theo id (≥ 1). */
  footnotes?: Map<number, Para[]>;
  endnotes?: Map<number, Para[]>;
  /** Nhận xét theo id (≥ 0): tác giả, chữ viết tắt, nội dung. */
  comments?: Map<number, { author: string; initials?: string; paras: Para[] }>;
};

export interface SlideBox {
  /** Tọa độ theo inch. */
  x: number;
  y: number;
  w: number;
  h: number;
  kind: "title" | "body" | "text" | "image" | "shape" | "table";
  /** Xoay (độ, theo chiều kim đồng hồ) và lật. */
  rotate?: number;
  flipH?: boolean;
  flipV?: boolean;
  /** Lề chữ trong hình (điểm): trái, phải, dưới, trên. */
  margin?: [number, number, number, number];
  /** Bảng (kind "table"): độ rộng cột/chiều cao hàng (inch) và ô. */
  table?: { colW: number[]; rowH: number[]; rows: { text: NonNullable<SlideBox["paragraphs"]>; fill?: string; colspan?: number; rowspan?: number; valign?: "top" | "middle" | "bottom" }[][]; border?: string };
  paragraphs?: {
    text: string;
    level: number;
    bullet: boolean;
    bold?: boolean;
    sizePt?: number;
    align?: "left" | "center" | "right" | "justify";
    /** Đoạn có nhiều kiểu chữ (PPT): khi có thì dùng thay cho `text`. */
    runs?: { text: string; bold?: boolean; italic?: boolean; underline?: boolean; sizePt?: number; color?: string; font?: string; field?: "slidenum" | "datetime"; dateFormat?: number }[];
  }[];
  image?: { data: Uint8Array; ext: "png" | "jpg" | "gif" | "svg" | "bmp" | "emf" | "wmf" };
  /** Hình có tô/viền (RRGGBB): tên hình dựng sẵn OOXML (prstGeom), ví dụ rect, ellipse, rightArrow, line. */
  geom?: string;
  fill?: string;
  line?: string;
  /** Độ dày viền (pt). */
  lineWidth?: number;
  /** Đường viền hình tự do (geom "custGeom"): tọa độ 0–1 theo khung; c = hai điểm điều khiển Bézier bậc ba. */
  path?: { x: number; y: number; move?: boolean; close?: boolean; c?: [number, number, number, number] }[];
  valign?: "top" | "middle" | "bottom";
  /** Chỗ dành sẵn chân trang (ghi p:ph type tương ứng). */
  footer?: "dt" | "sldNum" | "ftr";
}
export interface Deck {
  widthIn: number;
  heightIn: number;
  slides: { boxes: SlideBox[]; notes?: string; background?: string; /** Chỉ số trong `masters`. */ master?: number }[];
  /** Slide cái: hình trang trí (không gồm chỗ dành sẵn) và nền, dùng chung cho các slide trỏ tới. */
  masters?: { boxes: SlideBox[]; background?: string }[];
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
