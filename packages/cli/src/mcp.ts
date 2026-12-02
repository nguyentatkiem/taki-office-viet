import { appendFile, mkdir } from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { Server } from "@modelcontextprotocol/sdk/server/index.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { CallToolRequestSchema, ListToolsRequestSchema } from "@modelcontextprotocol/sdk/types.js";
import { TakiError, fromSystemError } from "@taki/core";
import { capabilities, convert, createFromTemplate, info, listTemplates, PathScope, pdfPages, read } from "@taki/agent-core";

interface Opts {
  roots: string[];
  readOnly: boolean;
  templatesDir: string;
}

type Tool = { name: string; description: string; write: boolean; inputSchema: Record<string, unknown> };

const str = (description: string) => ({ type: "string", description });

/** Danh mục công cụ lấy từ bản build (AG-03). Công cụ ghi chỉ xuất hiện khi scope cho phép ghi. */
export function toolCatalog(readOnly: boolean): Tool[] {
  const tools: Tool[] = [
    { name: "taki_capabilities", description: "Liệt kê năng lực của bản build TAKI Office Việt (P0/P1, trạng thái kiểm thử).", write: false, inputSchema: { type: "object", properties: {} } },
    { name: "taki_info", description: "Thông tin cấu trúc của tệp DOCX/XLSX/PPTX/PDF/HTML/MD/CSV: định dạng, trạng thái hỗ trợ, trang, sheet, cảnh báo.", write: false, inputSchema: { type: "object", properties: { path: str("Đường dẫn tệp trong thư mục được cấp") }, required: ["path"] } },
    {
      name: "taki_read",
      description: "Đọc nội dung tệp dưới dạng Markdown (DOCX/HTML/MD), CSV (một sheet XLSX) hoặc văn bản (PPTX). PDF chưa hỗ trợ trích chữ.",
      write: false,
      inputSchema: { type: "object", properties: { path: str("Đường dẫn tệp"), sheet: str("Tên sheet (XLSX)"), maxChars: { type: "number", description: "Giới hạn ký tự (mặc định 50000)" } }, required: ["path"] },
    },
    { name: "taki_templates_list", description: "Danh sách mẫu tài liệu tiếng Việt có sẵn (Báo giá, Thu chi, Báo cáo tuần…).", write: false, inputSchema: { type: "object", properties: {} } },
  ];
  if (!readOnly)
    tools.push(
      {
        name: "taki_convert",
        description: "Chuyển đổi tài liệu sang tệp MỚI (không ghi đè tệp nguồn). Tuyến: docx→html/md, md→html/docx, html→docx/md, csv/tsv→xlsx, xlsx→csv.",
        write: true,
        inputSchema: { type: "object", properties: { input: str("Tệp nguồn"), output: str("Tệp đích (đuôi quyết định định dạng)"), sheet: str("Sheet khi xuất CSV"), overwrite: { type: "boolean", description: "Cho phép ghi đè tệp đích đã tồn tại (mặc định false)" } }, required: ["input", "output"] },
      },
      {
        name: "taki_pdf_pages",
        description: "Thao tác trang PDF và ghi ra tệp MỚI: rotate, delete, extract (pages dạng '1-3,5'), merge (inputs nhiều tệp).",
        write: true,
        inputSchema: {
          type: "object",
          properties: {
            op: { type: "string", enum: ["rotate", "delete", "extract", "merge"] },
            inputs: { type: "array", items: { type: "string" }, description: "Tệp PDF nguồn (merge: nhiều tệp)" },
            output: str("Tệp PDF đích"),
            pages: str("Trang, ví dụ '1-3,5'"),
            degrees: { type: "number", description: "Góc xoay: 90/180/270" },
          },
          required: ["op", "inputs", "output"],
        },
      },
      {
        name: "taki_template_create",
        description: "Tạo tài liệu mới từ mẫu (bản sao, mẫu gốc không đổi).",
        write: true,
        inputSchema: { type: "object", properties: { id: str("Mã mẫu từ taki_templates_list"), output: str("Tệp đích, đuôi phải khớp định dạng mẫu") }, required: ["id", "output"] },
      },
    );
  return tools;
}

async function audit(entry: Record<string, unknown>) {
  try {
    const dir = path.join(os.homedir(), ".taki-office");
    await mkdir(dir, { recursive: true });
    await appendFile(path.join(dir, "mcp-audit.log"), JSON.stringify({ time: new Date().toISOString(), ...entry }) + "\n");
  } catch {
    /* nhật ký kiểm toán không được làm hỏng thao tác */
  }
}

export async function callTool(name: string, a: Record<string, unknown>, scope: PathScope, opts: Opts) {
  const s = (k: string) => (typeof a[k] === "string" ? (a[k] as string) : undefined);
  const must = (k: string) => {
    const v = s(k);
    if (!v) throw new TakiError("INVALID_FILE", `missing:${k}`);
    return v;
  };
  switch (name) {
    case "taki_capabilities":
      return capabilities();
    case "taki_info":
      return info(scope, must("path"));
    case "taki_read":
      return read(scope, must("path"), { sheet: s("sheet"), maxChars: typeof a.maxChars === "number" ? a.maxChars : undefined });
    case "taki_templates_list":
      return listTemplates(opts.templatesDir);
    case "taki_convert":
      return convert(scope, must("input"), must("output"), { sheet: s("sheet"), overwrite: a.overwrite === true });
    case "taki_pdf_pages": {
      const op = must("op") as "rotate" | "delete" | "extract" | "merge";
      const inputs = Array.isArray(a.inputs) ? (a.inputs as unknown[]).filter((x): x is string => typeof x === "string") : [];
      if (!inputs.length) throw new TakiError("INVALID_FILE", "missing:inputs");
      return pdfPages(scope, op, inputs, must("output"), { pages: s("pages"), degrees: typeof a.degrees === "number" ? a.degrees : undefined });
    }
    case "taki_template_create":
      return createFromTemplate(scope, opts.templatesDir, must("id"), must("output"));
    default:
      throw new TakiError("FEATURE_UNAVAILABLE", `tool:${name}`);
  }
}

export function createServer(opts: Opts) {
  const scope = new PathScope(opts.roots, !opts.readOnly);
  const tools = toolCatalog(opts.readOnly);
  const server = new Server({ name: "taki-office", version: "0.1.0" }, { capabilities: { tools: {} } });
  server.setRequestHandler(ListToolsRequestSchema, async () => ({ tools: tools.map(({ name, description, inputSchema }) => ({ name, description, inputSchema })) }));
  server.setRequestHandler(CallToolRequestSchema, async (req) => {
    const name = req.params.name;
    const args = (req.params.arguments ?? {}) as Record<string, unknown>;
    const tool = tools.find((t) => t.name === name);
    try {
      if (!tool) throw new TakiError(opts.readOnly ? "PERMISSION_DENIED" : "FEATURE_UNAVAILABLE", `tool:${name}`);
      const result = await callTool(name, args, scope, opts);
      if (tool.write) await audit({ tool: name, ok: true, output: (result as { output?: string })?.output });
      return { content: [{ type: "text", text: JSON.stringify(result, null, 2) }] };
    } catch (e) {
      const err = e instanceof TakiError ? e : fromSystemError(e);
      if (tool?.write) await audit({ tool: name, ok: false, code: err.code });
      return { isError: true, content: [{ type: "text", text: JSON.stringify({ error: err.toPayload() }) }] };
    }
  });
  return server;
}

export async function runMcp(opts: Opts) {
  const server = createServer(opts);
  await server.connect(new StdioServerTransport());
  process.stderr.write(`TAKI Office MCP sẵn sàng · phạm vi: ${opts.roots.join(", ")} · ${opts.readOnly ? "chỉ đọc" : "đọc/ghi (chỉ tạo tệp mới)"}\n`);
}
