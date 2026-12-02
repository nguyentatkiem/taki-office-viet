// Đóng gói tiến trình Main, Preload và CLI bằng esbuild.
import { build } from "esbuild";
import path from "node:path";
import { fileURLToPath } from "node:url";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const alias = {
  "@taki/core": "packages/core/src/index.ts",
  "@taki/i18n": "packages/i18n/src/index.ts",
  "@taki/vn-tools": "packages/vn-tools/src/index.ts",
  "@taki/zip-gate": "packages/zip-gate/src/index.ts",
  "@taki/docx-engine": "packages/docx-engine/src/index.ts",
  "@taki/xlsx-gateway": "packages/xlsx-gateway/src/index.ts",
  "@taki/pptx-engine": "packages/pptx-engine/src/index.ts",
  "@taki/pdf-ops": "packages/pdf-ops/src/index.ts",
  "@taki/markup": "packages/markup/src/index.ts",
  "@taki/agent-core": "packages/agent-core/src/index.ts",
  "@taki/vn-encoding": "packages/vn-encoding/src/index.ts",
  "@taki/template-fill": "packages/template-fill/src/index.ts",
  "@taki/recon": "packages/recon/src/index.ts",
  "@taki/ai-provider": "packages/ai-provider/src/index.ts",
  "@taki/legacy-import": "packages/legacy-import/src/index.ts",
};
const resolved = Object.fromEntries(Object.entries(alias).map(([k, v]) => [k, path.join(root, v)]));
const only = process.argv[2];
const common = { bundle: true, platform: "node", alias: resolved, logLevel: "info", sourcemap: false, legalComments: "none" };

const jobs = [];
if (!only || only === "main") {
  jobs.push(
    build({ ...common, entryPoints: [path.join(root, "apps/shell/src/main/index.ts")], outfile: path.join(root, "apps/shell/out/main.cjs"), format: "cjs", target: "node20", external: ["electron"] }),
    // Worker chuyển định dạng cũ/ODF (chạy ngoài luồng chính của Main, có giới hạn bộ nhớ/thời gian).
    build({ ...common, entryPoints: [path.join(root, "apps/shell/src/main/legacy-worker.ts")], outfile: path.join(root, "apps/shell/out/legacy-worker.cjs"), format: "cjs", target: "node20", external: ["electron"] }),
    // Worker ảnh → PDF (đọc/đặt ảnh ngoài luồng chính của Main).
    build({ ...common, entryPoints: [path.join(root, "apps/shell/src/main/image-worker.ts")], outfile: path.join(root, "apps/shell/out/image-worker.cjs"), format: "cjs", target: "node20", external: ["electron"] }),
    build({ ...common, entryPoints: [path.join(root, "apps/shell/src/preload/index.ts")], outfile: path.join(root, "apps/shell/out/preload.cjs"), format: "cjs", target: "node20", external: ["electron"] }),
  );
}
if (!only || only === "cli") {
  jobs.push(
    build({
      ...common,
      entryPoints: [path.join(root, "packages/cli/src/main.ts")],
      outfile: path.join(root, "packages/cli/dist/taki-office.mjs"),
      format: "esm",
      target: "node20",
      banner: { js: "#!/usr/bin/env node\nimport { createRequire as __cr } from 'node:module'; const require = __cr(import.meta.url);" },
    }),
  );
}
await Promise.all(jobs);
