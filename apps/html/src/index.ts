import "./html.css";
import type { EditorModule } from "@taki/ui";
import { HtmlEditor } from "./HtmlEditor";

export const htmlEditor: EditorModule = { kind: "html", Component: HtmlEditor };
export { HtmlEditor, NEW_HTML, LabeledTool, type ViewMode } from "./HtmlEditor";
export { SourcePane, type SourcePaneHandle } from "./source-pane";
export { decodeSource, encodeSource, textSaveWarnings, type TextMeta } from "./text-codec";
export { formatHtml } from "./format";
