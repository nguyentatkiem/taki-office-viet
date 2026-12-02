import type { DocFormat } from "@taki/core";
import type { FieldDef } from "@taki/template-fill";

/** Hồ sơ doanh nghiệp lưu cục bộ (§4 CompanyProfile). Mã định danh luôn là chuỗi. */
export interface CompanyProfile {
  id: string;
  version: number;
  name: string;
  taxCode: string;
  address: string;
  phone: string;
  email: string;
  signer: string;
  signerTitle: string;
  color: string;
  logo: { name: string; mime: string; dataUri: string; size: number } | null;
  updatedAt: number;
}

export interface ProfileStore {
  version: 1;
  profiles: CompanyProfile[];
  defaultId: string | null;
}

export const KV_NS = "profiles";
export const EMPTY_STORE: ProfileStore = { version: 1, profiles: [], defaultId: null };

/** Bản ghi mẫu trong manifest (mở rộng TemplateRecord với schema trường). */
export interface TemplateWithFields {
  id: string;
  version: string;
  format: DocFormat;
  title: string;
  description: string;
  category: string;
  fields?: FieldDef[];
  previewTemplate?: string;
  previewHtml?: string;
}

/** Cầu nối preload (đã có sẵn ở window.taki) — chỉ dùng phần mẫu. */
export interface TemplatesBridge {
  list(): Promise<TemplateWithFields[]>;
  read(id: string): Promise<{ ok: true; value: { record: TemplateWithFields; bytes: Uint8Array } } | { ok: false; error: { messageKey: string; detail?: string } }>;
}
export function templatesBridge(): TemplatesBridge | null {
  const t = (window as unknown as { taki?: { templates?: TemplatesBridge } }).taki?.templates;
  return t ?? null;
}

export const PROFILE_KEYS: Record<keyof Omit<CompanyProfile, "id" | "version" | "color" | "logo" | "updatedAt">, string> = {
  name: "company.name",
  taxCode: "company.taxCode",
  address: "company.address",
  phone: "company.phone",
  email: "company.email",
  signer: "company.signer",
  signerTitle: "company.signerTitle",
};

export function newProfile(): CompanyProfile {
  return {
    id: `p-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 7)}`,
    version: 1,
    name: "",
    taxCode: "",
    address: "",
    phone: "",
    email: "",
    signer: "",
    signerTitle: "",
    color: "#1f5fd1",
    logo: null,
    updatedAt: Date.now(),
  };
}

/** Giá trị trường "company.*" lấy từ hồ sơ. */
export function profileValues(p: CompanyProfile | null): Record<string, string> {
  const out: Record<string, string> = {};
  if (!p) return out;
  for (const [k, key] of Object.entries(PROFILE_KEYS)) out[key] = String((p as unknown as Record<string, string>)[k] ?? "");
  return out;
}

export function formatBytes(n: number) {
  return n < 1024 ? `${n} B` : n < 1024 * 1024 ? `${(n / 1024).toFixed(0)} KB` : `${(n / 1024 / 1024).toFixed(1).replace(".", ",")} MB`;
}

export const MAX_LOGO = 2 * 1024 * 1024;

/** Ảnh logo → PNG/JPEG để nhúng (SVG được vẽ lại thành PNG qua canvas vì Office cần ảnh raster). */
export async function logoForFill(logo: CompanyProfile["logo"]): Promise<{ bytes: Uint8Array; mime: "image/png" | "image/jpeg" } | null> {
  if (!logo) return null;
  if (logo.mime === "image/png" || logo.mime === "image/jpeg") {
    const b64 = logo.dataUri.split(",")[1] ?? "";
    const bin = atob(b64);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    return { bytes, mime: logo.mime };
  }
  // SVG (hoặc định dạng khác trình duyệt hiển thị được) → PNG
  const img = new Image();
  img.src = logo.dataUri;
  await img.decode();
  const w = Math.max(1, Math.min(1200, img.naturalWidth || 600));
  const h = Math.max(1, Math.round((w * (img.naturalHeight || 200)) / (img.naturalWidth || 600)));
  const canvas = document.createElement("canvas");
  canvas.width = w;
  canvas.height = h;
  canvas.getContext("2d")!.drawImage(img, 0, 0, w, h);
  const blob: Blob = await new Promise((res, rej) => canvas.toBlob((b) => (b ? res(b) : rej(new Error("png"))), "image/png"));
  return { bytes: new Uint8Array(await blob.arrayBuffer()), mime: "image/png" };
}
