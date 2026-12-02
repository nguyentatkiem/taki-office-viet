import { orgOff, type ToolModule } from "@taki/ui";

/** Danh mục công cụ (tab công cụ). Siêu dữ liệu tĩnh để Trang chủ hiển thị mà không cần nạp mã công cụ. */
export interface ToolEntry {
  id: string;
  title: string;
  icon: string;
  description: string;
  capabilityIds: string[];
  load: () => Promise<ToolModule>;
}

export const TOOLS: ToolEntry[] = [
  {
    id: "vntext",
    title: "Công cụ tiếng Việt",
    icon: "text",
    description: "Chuyển văn bản TCVN3 (ABC), VNI, VIQR sang Unicode trên bản sao; kiểm tra phông thiếu.",
    capabilityIds: ["VN-05"],
    load: () => import("@taki/tool-vntext").then((m) => m.tool),
  },
  {
    id: "profile",
    title: "Hồ sơ và điền mẫu",
    icon: "template",
    description: "Lưu hồ sơ doanh nghiệp (tên, MST, địa chỉ, logo, người ký) và điền vào mẫu DOCX/XLSX/PPTX.",
    capabilityIds: ["VN-04"],
    load: () => import("@taki/tool-profile").then((m) => m.tool),
  },
  {
    id: "recon",
    title: "Đối soát và báo cáo",
    icon: "sheet",
    description: "Đối soát tệp Shopee/TikTok Shop, xuất XLSX bốn sheet và slide báo cáo có dẫn nguồn.",
    capabilityIds: ["VN-06", "VN-07"],
    load: () => import("@taki/tool-recon").then((m) => m.tool),
  },
];

/** Lý do công cụ bị tắt: tổ chức tắt năng lực chính (đầu tiên) của công cụ (ORG-01). */
export function toolOffReason(e: ToolEntry): string | undefined {
  return orgOff(e.capabilityIds[0]);
}

const cache = new Map<string, Promise<ToolModule>>();
export function loadTool(id: string): Promise<ToolModule> {
  const e = TOOLS.find((t) => t.id === id);
  if (!e) return Promise.reject(new Error("unknown tool"));
  let p = cache.get(id);
  if (!p) {
    p = e.load();
    cache.set(id, p);
    p.catch(() => cache.delete(id));
  }
  return p;
}
