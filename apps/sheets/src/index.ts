import type { EditorModule } from "@taki/ui";
import { SheetEditor } from "./SheetEditor";
import "./sheets.css";

/** Trình biên tập bảng tính (XLSX/CSV/TSV). */
export const sheetsEditor: EditorModule = { kind: "sheets", Component: SheetEditor };
export { SheetEditor };
