import type { AiRequest, AiTask } from "../../ui/src/ai";

/** Dấu phân cách giữa nội dung đề xuất và lý do do model trả về. */
export const RATIONALE_SEPARATOR = "---LÝ DO---";

/** Giới hạn độ dài nội dung gửi đi (ký tự). */
export const MAX_CONTENT_CHARS = 20000;

const TASK_TEXT: Record<AiTask, string> = {
  rewrite: "Viết lại nội dung cho rõ ràng, mạch lạc hơn, giữ nguyên ý.",
  shorten: "Viết lại ngắn gọn hơn, giữ các ý chính.",
  expand: "Viết lại đầy đủ, chi tiết hơn một chút, không bịa thêm số liệu.",
  formal: "Viết lại với văn phong trang trọng, phù hợp văn bản hành chính – công việc.",
  fix: "Chỉ sửa lỗi chính tả, dấu câu và ngữ pháp tiếng Việt; không đổi ý, không đổi văn phong.",
  summarize: "Tóm tắt nội dung thành vài câu ngắn.",
  "translate-en": "Dịch nội dung sang tiếng Anh tự nhiên, giữ định dạng.",
  "translate-vi": "Dịch nội dung sang tiếng Việt tự nhiên, giữ định dạng.",
  explain: "Giải thích ngắn gọn nội dung bằng tiếng Việt.",
  formula: "Đề xuất MỘT công thức Excel đúng cho yêu cầu. Chỉ trả về công thức bắt đầu bằng dấu =.",
  outline: "Đề xuất dàn ý (danh sách đề mục) cho nội dung.",
  custom: "Thực hiện đúng yêu cầu của người dùng bên dưới.",
};

const KIND_TEXT: Record<AiRequest["kind"], string> = {
  prose: "Nội dung là văn bản thường (một hoặc vài đoạn).",
  markdown: "Nội dung là Markdown; giữ nguyên cú pháp Markdown (tiêu đề, danh sách, bảng, khối mã).",
  html: "Nội dung là mã HTML; giữ nguyên cấu trúc thẻ và thuộc tính, chỉ sửa phần chữ trừ khi được yêu cầu khác.",
  formula: "Nội dung liên quan tới công thức bảng tính Excel; dùng dấu phẩy phân tách đối số theo chuẩn Excel tiếng Anh.",
  table: "Nội dung là bảng dữ liệu (các cột ngăn bằng tab).",
};

export interface ChatMessage {
  role: "system" | "user" | "assistant";
  content: string;
}

/** Dựng prompt tiếng Việt: chỉ trả về nội dung (và lý do tùy chọn sau dấu phân cách), không bình luận. */
export function buildMessages(req: AiRequest): ChatMessage[] {
  const system = [
    "Bạn là trợ lý soạn thảo của bộ văn phòng TAKI Office Việt.",
    TASK_TEXT[req.task],
    KIND_TEXT[req.kind],
    "QUY TẮC TRẢ LỜI:",
    "- Chỉ trả về nội dung kết quả, không thêm lời chào, giải thích, tiêu đề hay dấu ``` bao quanh.",
    `- Nếu cần nêu lý do, viết sau một dòng riêng chứa đúng "${RATIONALE_SEPARATOR}" rồi ghi lý do ngắn bằng tiếng Việt.`,
    "- Không bịa thêm số liệu, tên riêng hay sự kiện không có trong nội dung.",
    req.task === "formula" ? "- Phần kết quả chỉ gồm đúng một công thức Excel trên một dòng." : "",
  ]
    .filter(Boolean)
    .join("\n");
  const parts: string[] = [];
  if (req.context) parts.push(`Ngữ cảnh (chỉ để tham khảo, không sửa):\n${req.context}`);
  if (req.instruction) parts.push(`Yêu cầu của người dùng:\n${req.instruction}`);
  parts.push(`Nội dung (${req.scopeLabel}):\n${req.content}`);
  return [
    { role: "system", content: system },
    { role: "user", content: parts.join("\n\n") },
  ];
}

/** Tách nội dung và lý do; bỏ khối ``` bọc ngoài nếu model vẫn thêm vào. */
export function parseOutput(raw: string, task: AiTask): { text: string; rationale?: string } {
  let body = raw.replace(/\r\n/g, "\n");
  let rationale: string | undefined;
  // Dấu phân cách chỉ tính khi đứng riêng một dòng; lấy lần xuất hiện CUỐI (nội dung tài liệu có thể chứa chuỗi này).
  const lines = body.split("\n");
  let sepLine = -1;
  for (let i = lines.length - 1; i >= 0; i--) {
    if (lines[i].trim() === RATIONALE_SEPARATOR) {
      sepLine = i;
      break;
    }
  }
  if (sepLine >= 0) {
    rationale = lines.slice(sepLine + 1).join("\n").trim() || undefined;
    body = lines.slice(0, sepLine).join("\n");
  }
  body = body.trim();
  // Chỉ bỏ ``` bọc ngoài khi TOÀN BỘ kết quả là đúng một khối mã (không có rào mã nào khác bên trong).
  const fence = /^```[\w-]*\n([\s\S]*)\n```$/.exec(body);
  if (fence && !/^```/m.test(fence[1])) body = fence[1];
  if (task === "formula") {
    const line = body.split("\n").map((l) => l.trim()).find((l) => l.startsWith("="));
    if (line) body = line;
  }
  return { text: body, rationale };
}
