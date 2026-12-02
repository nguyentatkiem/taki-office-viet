// Chạy Vite dev server + Electron trỏ vào dev URL.
import { spawn } from "node:child_process";
import { createServer } from "vite";
import path from "node:path";
import { fileURLToPath } from "node:url";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const server = await createServer({ configFile: path.join(root, "apps/shell/vite.config.ts") });
await server.listen();
const url = server.resolvedUrls.local[0];
await new Promise((r, j) => spawn(process.execPath, [path.join(root, "scripts/build-main.mjs"), "main"], { stdio: "inherit" }).on("exit", (c) => (c ? j(c) : r())));
const electron = (await import("electron")).default;
const child = spawn(electron, [root], { stdio: "inherit", env: { ...process.env, TAKI_DEV_URL: url } });
child.on("exit", () => server.close().then(() => process.exit(0)));
