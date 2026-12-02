import path from "node:path";
import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";
import { aliases, repoRoot } from "../../aliases";

export default defineConfig({
  root: path.join(repoRoot, "apps/shell/src/renderer"),
  base: "./",
  plugins: [react()],
  resolve: {
    alias: [
      { find: "@taki/ui/styles.css", replacement: path.join(repoRoot, "packages/ui/src/styles.css") },
      ...Object.entries(aliases).map(([find, replacement]) => ({ find: new RegExp(`^${find.replace("/", "\\/")}$`), replacement })),
      { find: /^@shell\/(.*)$/, replacement: path.join(repoRoot, "apps/shell/src/$1") },
    ],
  },
  build: {
    outDir: path.join(repoRoot, "apps/shell/out/renderer"),
    emptyOutDir: true,
    target: "chrome128",
    chunkSizeWarningLimit: 4000,
    sourcemap: false,
  },
  server: { port: 5173, strictPort: true },
  worker: { format: "es" },
});
