import type { ToolModule } from "@taki/ui";
import { ReconTool } from "./ReconTool";
import "./recon.css";

export const tool: ToolModule = {
  id: "recon",
  title: "Đối soát và báo cáo",
  icon: "sheet",
  description: "Đối soát tệp Shopee/TikTok Shop, xuất XLSX bốn sheet và slide báo cáo có dẫn nguồn.",
  capabilityIds: ["VN-06", "VN-07"],
  Component: ReconTool,
};
