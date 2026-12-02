import { fileURLToPath } from "node:url";
import path from "node:path";

const root = path.dirname(fileURLToPath(import.meta.url));
const pkg = (p: string) => path.join(root, "packages", p, "src/index.ts");
const app = (p: string) => path.join(root, "apps", p, "src/index.ts");

/** Bí danh dùng chung cho Vite, Vitest và esbuild. */
export const aliases: Record<string, string> = {
  "@taki/core": pkg("core"),
  "@taki/i18n": pkg("i18n"),
  "@taki/vn-tools": pkg("vn-tools"),
  "@taki/zip-gate": pkg("zip-gate"),
  "@taki/docx-engine": pkg("docx-engine"),
  "@taki/xlsx-gateway": pkg("xlsx-gateway"),
  "@taki/pptx-engine": pkg("pptx-engine"),
  "@taki/pdf-ops": pkg("pdf-ops"),
  "@taki/markup": pkg("markup"),
  "@taki/agent-core": pkg("agent-core"),
  "@taki/ui": pkg("ui"),
  "@taki/app-docs": app("docs"),
  "@taki/app-sheets": app("sheets"),
  "@taki/app-slides": app("slides"),
  "@taki/app-pdf": app("pdf"),
  "@taki/app-html": app("html"),
  "@taki/app-markdown": app("markdown"),
  "@taki/vn-encoding": pkg("vn-encoding"),
  "@taki/template-fill": pkg("template-fill"),
  "@taki/recon": pkg("recon"),
  "@taki/ai-provider": pkg("ai-provider"),
  "@taki/legacy-import": pkg("legacy-import"),
  "@taki/tool-vntext": path.join(root, "apps/tools/vntext/src/index.ts"),
  "@taki/tool-profile": path.join(root, "apps/tools/profile/src/index.ts"),
  "@taki/tool-recon": path.join(root, "apps/tools/recon/src/index.ts"),
  "@shell": path.join(root, "apps/shell/src"),
};
export const repoRoot = root;
