/** Mã lỗi tối thiểu theo đặc tả §4. */
export const ERROR_CODES = [
  "INVALID_FILE",
  "FORMAT_UNSUPPORTED",
  "PASSWORD_REQUIRED",
  "PASSWORD_INVALID",
  "PATH_NOT_GRANTED",
  "FILE_CHANGED",
  "FILE_LOCKED",
  "PERMISSION_DENIED",
  "STORAGE_FULL",
  "PROCESS_FAILED",
  "OCR_UNAVAILABLE",
  "FEATURE_UNAVAILABLE",
  "REVIEW_CONFLICT",
  "FILE_EXISTS",
  "NOT_FOUND",
  "CANCELED",
] as const;
export type ErrorCode = (typeof ERROR_CODES)[number];

export interface ErrorPayload {
  code: ErrorCode;
  /** Khóa thông báo dịch được trong @taki/i18n (errors.<CODE>). */
  messageKey: string;
  retryable: boolean;
  operationId?: string;
  /** Chi tiết an toàn để hiển thị; không chứa nội dung tài liệu, khóa hoặc đường dẫn đầy đủ khi gửi ra ngoài. */
  detail?: string;
  /** Máy chủ yêu cầu chờ (Retry-After) trước khi thử lại, mili giây. */
  retryAfterMs?: number;
}

const RETRYABLE: ReadonlySet<ErrorCode> = new Set(["FILE_LOCKED", "STORAGE_FULL", "PROCESS_FAILED", "FILE_CHANGED"]);

export class TakiError extends Error {
  readonly code: ErrorCode;
  readonly retryable: boolean;
  readonly detail?: string;
  operationId?: string;
  readonly retryAfterMs?: number;
  constructor(code: ErrorCode, detail?: string, opts: { retryable?: boolean; operationId?: string; cause?: unknown; retryAfterMs?: number } = {}) {
    super(detail ? `${code}: ${detail}` : code);
    this.name = "TakiError";
    this.code = code;
    this.detail = detail;
    this.retryable = opts.retryable ?? RETRYABLE.has(code);
    this.operationId = opts.operationId;
    if (opts.retryAfterMs !== undefined) this.retryAfterMs = opts.retryAfterMs;
    if (opts.cause !== undefined) (this as { cause?: unknown }).cause = opts.cause;
  }
  toPayload(): ErrorPayload {
    return { code: this.code, messageKey: `errors.${this.code}`, retryable: this.retryable, operationId: this.operationId, detail: this.detail, ...(this.retryAfterMs !== undefined ? { retryAfterMs: this.retryAfterMs } : {}) };
  }
}

/** Chuyển lỗi hệ thống (errno) sang mã nghiệp vụ. */
export function fromSystemError(err: unknown, fallback: ErrorCode = "PROCESS_FAILED"): TakiError {
  if (err instanceof TakiError) return err;
  const e = err as NodeJS.ErrnoException | undefined;
  switch (e?.code) {
    case "ENOSPC":
    case "EDQUOT":
      return new TakiError("STORAGE_FULL", undefined, { cause: err });
    case "EACCES":
    case "EPERM":
    case "EROFS":
      return new TakiError("PERMISSION_DENIED", undefined, { cause: err });
    case "EBUSY":
    case "ETXTBSY":
      return new TakiError("FILE_LOCKED", undefined, { cause: err });
    case "ENOENT":
      return new TakiError("NOT_FOUND", undefined, { cause: err });
    case "EEXIST":
      return new TakiError("FILE_EXISTS", undefined, { cause: err });
    default:
      return new TakiError(fallback, e?.message, { cause: err });
  }
}

export function isErrorPayload(v: unknown): v is ErrorPayload {
  return !!v && typeof v === "object" && typeof (v as ErrorPayload).code === "string" && typeof (v as ErrorPayload).messageKey === "string";
}
