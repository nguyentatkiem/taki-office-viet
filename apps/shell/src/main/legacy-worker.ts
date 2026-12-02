/**
 * Tiến trình tiện ích (utilityProcess) chuyển tệp cũ/ODF → OOXML: phân tích đầu vào không tin cậy trong TIẾN TRÌNH riêng
 * của hệ điều hành (giới hạn heap/RSS/thời gian do Main đặt) — tệp “nổ” bộ nhớ chỉ làm chết tiến trình này.
 */
import { TakiError, type ErrorCode } from "@taki/core";
import { convertLegacy, type ConversionResult } from "@taki/legacy-import";
import { serveUtility } from "./utility-child";

export type LegacyReply = { ok: true; value: ConversionResult } | { ok: false; code: ErrorCode; detail?: string };

serveUtility(async (req: { bytes: Uint8Array; name: string; password?: string }): Promise<LegacyReply> => {
  try {
    return { ok: true, value: await convertLegacy(new Uint8Array(req.bytes), req.name, { password: req.password }) };
  } catch (e) {
    const err = e instanceof TakiError ? e : new TakiError("INVALID_FILE", "legacy.corrupt");
    return { ok: false, code: err.code, detail: err.detail };
  }
});
