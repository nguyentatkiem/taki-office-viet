import type { ToolModule } from "@taki/ui";
import { VnTextTool } from "./VnTextTool";
import "./vntext.css";

export const tool: ToolModule = {
  id: "vntext",
  title: "Công cụ tiếng Việt",
  icon: "text",
  description: "Chuyển văn bản TCVN3 (ABC), VNI, VIQR, Unicode tổ hợp sang Unicode trên bản sao; kiểm tra phông thiếu và phông bảng mã cũ.",
  capabilityIds: ["VN-05"],
  Component: VnTextTool,
};
