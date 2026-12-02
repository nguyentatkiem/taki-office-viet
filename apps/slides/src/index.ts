import type { EditorModule } from "@taki/ui";
import { SlidesEditor } from "./SlidesEditor";
import "./slides.css";

export const slidesEditor: EditorModule = { kind: "slides", Component: SlidesEditor };
export { SlidesEditor };
