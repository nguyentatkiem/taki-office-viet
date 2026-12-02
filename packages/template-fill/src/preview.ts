import { isBlank, PLACEHOLDER_RE, type FieldDef, type FillValues } from "./fields";

export interface PreviewImage {
  /** data:image/...;base64,... */
  dataUri: string;
}

function esc(s: string) {
  return s.replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]!);
}

/**
 * Xem trước sống: thay {{khóa}} trong HTML mẫu (manifest previewTemplate) bằng giá trị đã escape;
 * thiếu giá trị → <mark class="missing">[Nhập …]</mark>. Ảnh chỉ nhận data:image/(png|jpeg|gif|webp|svg+xml).
 */
export function previewHtml(
  template: { previewTemplate?: string; previewHtml?: string; fields?: FieldDef[] },
  values: FillValues,
  images: Record<string, PreviewImage | undefined> = {},
  opts: { markOptional?: boolean } = {},
): string {
  const markOptional = opts.markOptional ?? true;
  const src = template.previewTemplate ?? template.previewHtml ?? "";
  const fields = new Map((template.fields ?? []).map((f) => [f.key, f]));
  return src.replace(PLACEHOLDER_RE, (_m, key: string) => {
    const f = fields.get(key);
    if (f?.type === "image" || /logo$/i.test(key)) {
      const img = images[key];
      if (img && /^data:image\/(png|jpe?g|gif|webp|svg\+xml);base64,[A-Za-z0-9+/=]+$/.test(img.dataUri)) return `<img class="logo" alt="Logo" src="${img.dataUri}">`;
      if (f?.required) return `<mark class="missing">[Chọn logo]</mark>`;
      return markOptional ? `<span class="logo-ph">LOGO</span>` : "";
    }
    const v = values[key];
    if (isBlank(v)) {
      if (!markOptional && f && !f.required) return "";
      return `<mark class="missing">[Nhập ${esc((f?.label ?? key).toLocaleLowerCase("vi"))}]</mark>`;
    }
    return esc(String(v));
  });
}
