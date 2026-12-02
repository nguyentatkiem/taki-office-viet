import path from "node:path";
import { fileURLToPath } from "node:url";
import { isMainThread, workerData } from "node:worker_threads";
import { runIsolatedProcess, serveLegacyChild, serveLegacyWorker } from "@taki/legacy-import";
import { TakiError, fromSystemError } from "@taki/core";
import { checkPolicyFile, showPolicy } from "./policy";
import { capabilities, conversionRoutes, convert, createFromTemplate, info, listTemplates, PathScope, pdfPages, read, setLegacyRunner } from "@taki/agent-core";
import { runMcp } from "./mcp";

/** Mã thoát phân loại (AG-02). */
export const EXIT = { ok: 0, internal: 1, usage: 2, invalid: 3, permission: 4, conflict: 5, unavailable: 6 } as const;

function exitFor(code: string): number {
  switch (code) {
    case "INVALID_FILE":
    case "FORMAT_UNSUPPORTED":
    case "PASSWORD_REQUIRED":
    case "PASSWORD_INVALID":
    case "NOT_FOUND":
      return EXIT.invalid;
    case "PATH_NOT_GRANTED":
    case "PERMISSION_DENIED":
      return EXIT.permission;
    case "FILE_EXISTS":
    case "FILE_CHANGED":
    case "FILE_LOCKED":
      return EXIT.conflict;
    case "FEATURE_UNAVAILABLE":
    case "OCR_UNAVAILABLE":
      return EXIT.unavailable;
    default:
      return EXIT.internal;
  }
}

const HELP = `TAKI Office Việt CLI — đầu ra JSON trên stdout, tiến độ trên stderr.

Cách dùng: taki-office <lệnh> [tham số] [--tùy-chọn]

  info <tệp>                         Thông tin cấu trúc (định dạng, trang, sheet, cảnh báo)
  read <tệp> [--max-chars N] [--sheet TÊN]
                                     Đọc nội dung dạng Markdown/CSV/văn bản
  convert <vào> <ra> [--overwrite] [--sheet TÊN] [--delimiter ;] [--no-bom]
                                     Chuyển đổi, luôn tạo tệp mới. Tuyến: ${Object.entries(conversionRoutes())
                                       .map(([a, b]) => `${a}→${b.join("/")}`)
                                       .join(", ")}
                                     Tệp cũ/ODF/có macro → bản sao OOXML: doc/odt/docm/rtf*→docx, xls/ods/xlsm→xlsx, ppt/odp/pptm→pptx
  pdf rotate <vào> <ra> [--pages 1-3,5] [--degrees 90]
  pdf delete <vào> <ra> --pages 2
  pdf extract <vào> <ra> --pages 1-2
  pdf merge <ra> <vào1> <vào2> [...]
  templates list                     Danh sách mẫu local
  templates create <id> <ra>         Tạo tài liệu từ mẫu (bản sao)
  capabilities                       Năng lực của bản build
  policy check <tệp> [--allow-warnings]  Kiểm tra tệp chính sách tổ chức (ORG-01); cảnh báo cũng là lỗi trừ khi có --allow-warnings
  policy show [--file TỆP]           Chính sách đang hiệu lực trên máy này
  mcp [--root THƯ_MỤC]... [--read-only]
                                     Chạy máy chủ MCP stdio (Claude Code/Codex)

Mã thoát: 0 thành công · 2 sai cú pháp · 3 tệp/định dạng không hợp lệ · 4 quyền/đường dẫn
          5 xung đột (tệp đã tồn tại) · 6 tính năng chưa khả dụng · 1 lỗi nội bộ`;

export function parseArgs(argv: string[]) {
  const pos: string[] = [];
  const flags: Record<string, string | boolean | string[]> = {};
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a.startsWith("--")) {
      const eq = a.indexOf("=");
      const k = eq < 0 ? a.slice(2) : a.slice(2, eq);
      const v = eq < 0 ? undefined : a.slice(eq + 1);
      const next = argv[i + 1];
      const takesValue = ["pages", "degrees", "sheet", "delimiter", "max-chars", "root", "templates-dir", "file"].includes(k);
      if (takesValue && v === undefined && (next === undefined || next.startsWith("--"))) throw Object.assign(new Error("usage"), { usage: true, flag: k });
      const val = v ?? (takesValue ? (i++, next) : true);
      if (k === "root") flags.root = [...((flags.root as string[]) ?? []), String(val)];
      else flags[k] = val;
    } else pos.push(a);
  }
  return { pos, flags };
}

export function templatesDir(): string {
  if (process.env.TAKI_TEMPLATES_DIR) return process.env.TAKI_TEMPLATES_DIR;
  const here = path.dirname(fileURLToPath(import.meta.url));
  // Bản đóng gói: resources/cli/taki-office.mjs → resources/templates; mã nguồn: packages/cli/dist → taki/templates
  const candidates = [path.join(here, "../templates"), path.join(here, "../../../taki/templates")];
  return candidates.find((c) => {
    try {
      return require("node:fs").existsSync(path.join(c, "manifest.json"));
    } catch {
      return false;
    }
  }) ?? candidates[1];
}

const out = (v: unknown) => process.stdout.write(JSON.stringify(v, null, 2) + "\n");
const progress = (m: string) => process.stderr.write(m + "\n");

export async function main(argv: string[]): Promise<number> {
  let parsed: ReturnType<typeof parseArgs>;
  try {
    parsed = parseArgs(argv);
  } catch (e) {
    process.stderr.write(`Thiếu giá trị cho --${(e as { flag?: string }).flag}.\n`);
    return EXIT.usage;
  }
  const { pos, flags } = parsed;
  const [cmd, ...args] = pos;
  if (!cmd || flags.help || cmd === "help") {
    process.stdout.write(HELP + "\n");
    return cmd || flags.help ? EXIT.ok : EXIT.usage;
  }
  if (cmd === "mcp") {
    const roots = (flags.root as string[] | undefined) ?? [process.cwd()];
    await runMcp({ roots, readOnly: !!flags["read-only"], templatesDir: (flags["templates-dir"] as string) ?? templatesDir() });
    return EXIT.ok;
  }
  // CLI chạy cục bộ theo quyền của người dùng: không giới hạn thư mục, nhưng không bao giờ ghi đè nếu thiếu --overwrite.
  const scope = PathScope.unrestricted(true);
  const need = (n: number) => {
    if (args.length < n) throw Object.assign(new Error("usage"), { usage: true });
  };
  try {
    switch (cmd) {
      case "info":
        need(1);
        out(await info(scope, args[0]));
        break;
      case "read":
        need(1);
        out(await read(scope, args[0], { maxChars: flags["max-chars"] ? Number(flags["max-chars"]) : undefined, sheet: flags.sheet as string | undefined }));
        break;
      case "convert":
        need(2);
        out(await convert(scope, args[0], args[1], { overwrite: !!flags.overwrite, sheet: flags.sheet as string | undefined, delimiter: flags.delimiter as never, bom: !flags["no-bom"] }, progress));
        break;
      case "pdf": {
        const op = args[0] as "rotate" | "delete" | "extract" | "merge";
        if (!["rotate", "delete", "extract", "merge"].includes(op)) throw Object.assign(new Error("usage"), { usage: true });
        if (op === "merge") {
          if (args.length < 4) throw Object.assign(new Error("usage"), { usage: true });
          out(await pdfPages(scope, "merge", args.slice(2), args[1], { overwrite: !!flags.overwrite }));
        } else {
          if (args.length < 3) throw Object.assign(new Error("usage"), { usage: true });
          out(await pdfPages(scope, op, [args[1]], args[2], { pages: flags.pages as string | undefined, degrees: flags.degrees ? Number(flags.degrees) : undefined, overwrite: !!flags.overwrite }));
        }
        break;
      }
      case "templates":
        if (args[0] === "create") {
          need(3);
          out(await createFromTemplate(scope, templatesDir(), args[1], args[2], { overwrite: !!flags.overwrite }));
        } else out(await listTemplates(templatesDir()));
        break;
      case "capabilities":
        out(capabilities());
        break;
      case "policy": {
        if (args[0] === "check") {
          need(2);
          const r = await checkPolicyFile(args[1], { allowWarnings: !!flags["allow-warnings"] });
          out(r);
          // Tệp có lỗi hoặc cảnh báo → mã 3 (tệp không hợp lệ) để script triển khai dừng lại.
          return r.ok ? EXIT.ok : EXIT.invalid;
        }
        if (args[0] === "show") {
          out(await showPolicy(flags.file as string | undefined));
          break;
        }
        throw Object.assign(new Error("usage"), { usage: true });
      }
      default:
        process.stderr.write(`Lệnh không hợp lệ: ${cmd}\n\n${HELP}\n`);
        return EXIT.usage;
    }
    return EXIT.ok;
  } catch (e) {
    if ((e as { usage?: boolean }).usage) {
      process.stderr.write(`Thiếu tham số cho lệnh "${cmd}".\n\n${HELP}\n`);
      return EXIT.usage;
    }
    const err = e instanceof TakiError ? e : fromSystemError(e);
    out({ error: err.toPayload() });
    progress(`Lỗi: ${err.code}${err.detail ? ` (${err.detail})` : ""}`);
    return exitFor(err.code);
  }
}

// Chuyển tệp cũ/ODF (đầu vào không tin cậy) trong worker có giới hạn heap/thời gian — chính tệp bundle này ở chế độ worker.
const selfFile = (() => {
  try {
    return fileURLToPath(import.meta.url);
  } catch {
    return "";
  }
})();
// Tiến trình con chuyển đổi (CLI/MCP): heap giới hạn bằng cờ riêng, không bị NODE_OPTIONS nâng; chết không kéo theo MCP.
const legacyChild = process.env.TAKI_LEGACY_CHILD === "1" && typeof process.send === "function";
if (!isMainThread && (workerData as { takiLegacyWorker?: boolean } | null)?.takiLegacyWorker) serveLegacyWorker();
else if (legacyChild) serveLegacyChild();
else if (/\.(mjs|cjs|js)$/.test(selfFile)) setLegacyRunner((b, n) => runIsolatedProcess(selfFile, b, n));

const isEntry = (() => {
  try {
    return !!process.argv[1] && /taki-office(\.mjs)?$|cli[\\/]src[\\/]main\.ts$/.test(process.argv[1]);
  } catch {
    return false;
  }
})();
if (isEntry && isMainThread && !legacyChild) {
  main(process.argv.slice(2)).then(
    (code) => {
      // Máy chủ MCP phải sống tiếp sau khi main() trả về (dù cờ đặt trước hay sau "mcp").
      if (!process.argv.slice(2).filter((a) => !a.startsWith("-")).includes("mcp")) process.exit(code);
    },
    (e) => {
      process.stderr.write(String(e?.stack ?? e) + "\n");
      process.exit(EXIT.internal);
    },
  );
}
