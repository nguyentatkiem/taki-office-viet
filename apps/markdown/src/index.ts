import "../../html/src/html.css";
import "./markdown.css";
import type { EditorModule } from "@taki/ui";
import { MarkdownEditor } from "./MarkdownEditor";

export const markdownEditor: EditorModule = { kind: "markdown", Component: MarkdownEditor };
export { MarkdownEditor, NEW_MARKDOWN } from "./MarkdownEditor";
export { buildPreview, standaloneHtml, printHtml, addCodeLineNumbers } from "./preview";
