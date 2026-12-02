import type { EditorModule } from "@taki/ui";
import { WordEditor } from "./WordEditor";
import "./docs.css";

/** Trình biên tập Word (DOCX) — UI-05. */
export const docsEditor: EditorModule = { kind: "docs", Component: WordEditor };
export { WordEditor };
export { findInDoc } from "./extensions";
