import { parseDate, parseNumber } from "@taki/vn-tools";

/** Kiểu trường của mẫu (manifest `fields`). */
export type FieldType = "text" | "date" | "number" | "image" | "taxCode" | "email";

export interface FieldDef {
  key: string;
  label: string;
  type: FieldType;
  required: boolean;
  source: "profile" | "document";
  /** Giá trị mặc định; "today" = ngày hôm nay dd/mm/yyyy, "thisMonth" = mm/yyyy. */
  default?: string;
}

/** Giá trị người dùng nhập (chuỗi thô như hiển thị). */
export type FillValues = Record<string, string | undefined>;

export interface FillImage {
  bytes: Uint8Array;
  mime: "image/png" | "image/jpeg";
}
export type FillImages = Record<string, FillImage | undefined>;

export interface FillOptions {
  fields?: FieldDef[];
  /** Placeholder không có giá trị: "empty" thay bằng chuỗi rỗng (mặc định), "keep" giữ nguyên. */
  missing?: "empty" | "keep";
}

export const PLACEHOLDER_RE = /\{\{\s*([A-Za-z][\w]*(?:\.[\w]+)*)\s*\}\}/g;

export function pad2(n: number) {
  return String(n).padStart(2, "0");
}

/** Giá trị mặc định đã giải (today/thisMonth). */
export function resolveDefault(f: FieldDef, now = new Date()): string | undefined {
  if (!f.default) return undefined;
  if (f.default === "today") return `${pad2(now.getDate())}/${pad2(now.getMonth() + 1)}/${now.getFullYear()}`;
  if (f.default === "thisMonth") return `${pad2(now.getMonth() + 1)}/${now.getFullYear()}`;
  return f.default;
}

export function isBlank(v: string | undefined | null): boolean {
  return v === undefined || v === null || String(v).trim() === "";
}

/** MST Việt Nam: 10 số, hoặc 13 ký tự dạng 10 số + "-" + 3 số (chi nhánh). */
export const TAX_CODE_RE = /^\d{10}(-\d{3})?$/;
const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

export interface ValidationResult {
  missingRequired: string[];
  invalid: { key: string; reason: string }[];
  ok: boolean;
}

/** Kiểm tra giá trị theo schema trường: thiếu trường bắt buộc, sai định dạng MST/email/ngày/số. */
export function validate(values: FillValues, fields: FieldDef[], images: FillImages = {}): ValidationResult {
  const missingRequired: string[] = [];
  const invalid: { key: string; reason: string }[] = [];
  for (const f of fields) {
    if (f.type === "image") {
      if (f.required && !images[f.key]) missingRequired.push(f.key);
      continue;
    }
    const v = values[f.key];
    if (isBlank(v)) {
      if (f.required) missingRequired.push(f.key);
      continue;
    }
    const s = String(v).trim();
    switch (f.type) {
      case "taxCode":
        if (!TAX_CODE_RE.test(s)) invalid.push({ key: f.key, reason: "Mã số thuế gồm 10 chữ số, hoặc 10 chữ số + “-” + 3 chữ số (ví dụ 0100123456-001)." });
        break;
      case "email":
        if (!EMAIL_RE.test(s)) invalid.push({ key: f.key, reason: "Email chưa đúng định dạng (ví dụ ten@congty.vn)." });
        break;
      case "date":
        if (!parseDate(s, "dmy").ok) invalid.push({ key: f.key, reason: "Ngày phải có dạng dd/mm/yyyy và là ngày có thật." });
        break;
      case "number":
        if (!parseNumber(s, "vi").ok) invalid.push({ key: f.key, reason: "Số chưa hợp lệ (ví dụ 1.250.000)." });
        break;
    }
  }
  return { missingRequired, invalid, ok: !missingRequired.length && !invalid.length };
}

/** Tìm giá trị cho khóa placeholder theo chính sách missing. Trả về undefined = giữ nguyên placeholder. */
export function resolver(values: FillValues, opts: FillOptions): (key: string) => string | undefined {
  return (key) => {
    const v = values[key];
    if (!isBlank(v)) return String(v);
    return opts.missing === "keep" ? undefined : "";
  };
}
