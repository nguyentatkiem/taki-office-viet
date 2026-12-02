/** Làm sạch dữ liệu trước khi ghi OOXML + tự kiểm đầu ra (mọi phần XML phải hợp lệ). */
import { XMLValidator } from "fast-xml-parser";
import type JSZip from "jszip";
import { TakiError } from "@taki/core";

/** Ký tự XML 1.0 không cho phép (trừ tab/LF/CR), U+FFFE/U+FFFF và surrogate đơn lẻ. */
const BAD = /[\u0000-\u0008\u000b\u000c\u000e-\u001f￾￿]|[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g;

export function cleanText(s: string | null | undefined): string {
  if (!s) return "";
  return String(s).replace(BAD, "");
}

/** Số không hữu hạn (NaN/Infinity) không ghi được vào OOXML. */
export function finite(n: unknown): number | null {
  return typeof n === "number" && Number.isFinite(n) ? n : null;
}

const MAX_CHECK_PART = 400 * 1024 * 1024;

/** Kiểm mọi phần .xml/.rels của gói OOXML vừa tạo: ký tự cấm, NaN, XML không hợp lệ → hủy chuyển đổi. */
export async function assertWellFormed(zip: JSZip): Promise<void> {
  for (const [name, f] of Object.entries(zip.files)) {
    if (f.dir || !/\.(xml|rels)$/i.test(name)) continue;
    const s = await f.async("string");
    if (s.length > MAX_CHECK_PART) continue; // không kiểm cú pháp phần quá lớn (đã giới hạn ở bước đọc)
    BAD.lastIndex = 0;
    if (BAD.test(s)) throw new TakiError("PROCESS_FAILED", "legacy.outputInvalid");
    if (/>(-?Infinity|NaN)<|="(-?Infinity|NaN)"/.test(s)) throw new TakiError("PROCESS_FAILED", "legacy.outputInvalid");
    if (XMLValidator.validate(s) !== true) throw new TakiError("PROCESS_FAILED", "legacy.outputInvalid");
  }
}
