import "./pdf.css";
import type { EditorModule } from "@taki/ui";
import { PdfEditor } from "./PdfEditor";

export const pdfEditor: EditorModule = { kind: "pdf", Component: PdfEditor };
export { PdfEditor };
