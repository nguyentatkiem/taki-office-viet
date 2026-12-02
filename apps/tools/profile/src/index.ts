import type { ToolModule } from "@taki/ui";
import "./profile.css";
import { ProfileTool } from "./ProfileTool";

export const tool: ToolModule = {
  id: "profile",
  title: "Hồ sơ và điền mẫu",
  icon: "template",
  description: "Lưu hồ sơ doanh nghiệp (tên, MST, địa chỉ, logo, người ký) và điền vào mẫu DOCX/XLSX/PPTX trên bản sao.",
  capabilityIds: ["VN-04"],
  Component: ProfileTool,
};
