import type { Annotation } from "@taki/pdf-ops";

export type Tool = "pan" | "select" | "highlight" | "underline" | "note" | "rect" | "ink" | "eraser" | "redact" | "sign" | "edit";

export const ANNOT_COLORS: { label: string; rgb: [number, number, number]; css: string }[] = [
  { label: "Vàng", rgb: [1, 0.9, 0.2], css: "#ffe633" },
  { label: "Xanh lá", rgb: [0.45, 0.85, 0.4], css: "#73d966" },
  { label: "Xanh dương", rgb: [0.4, 0.7, 1], css: "#66b3ff" },
  { label: "Hồng", rgb: [1, 0.55, 0.75], css: "#ff8cbf" },
  { label: "Đỏ", rgb: [0.85, 0.15, 0.15], css: "#d92626" },
];

export interface PageAnnotRequest {
  build: (page: number) => Annotation;
}

export const LISTED_SUBTYPES = new Set(["Highlight", "Underline", "StrikeOut", "Squiggly", "Text", "FreeText", "Square", "Circle", "Ink", "Line", "Polygon", "PolyLine", "Stamp"]);

export const SUBTYPE_LABEL: Record<string, string> = {
  Highlight: "Tô sáng",
  Underline: "Gạch chân",
  StrikeOut: "Gạch ngang",
  Squiggly: "Gạch sóng",
  Text: "Ghi chú",
  FreeText: "Hộp chữ",
  Square: "Hình chữ nhật",
  Circle: "Hình tròn",
  Ink: "Nét bút",
  Line: "Đường thẳng",
  Polygon: "Đa giác",
  PolyLine: "Đường gấp khúc",
  Stamp: "Con dấu",
};
