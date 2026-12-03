import { z } from "zod";

/** Schema xác thực payload IPC trong Main (không tin renderer). */
const format = z.enum(["docx", "xlsx", "pptx", "pdf", "html", "md", "csv", "tsv"]);
const exportFormat = z.enum(["pdf", "html", "md", "docx", "csv", "xlsx", "png", "txt", "pptx", "tsv"]);
const bytes = z.instanceof(Uint8Array);

export const SaveRequestSchema = z.object({
  docId: z.string().min(1).max(100),
  mode: z.enum(["save", "saveAs", "saveCopy"]),
  bytes,
  format,
  suggestedName: z.string().max(255),
  force: z.boolean().optional(),
});

/** Mẫu đầu/chân trang cho printToPDF (HTML do trình soạn dựng; cửa sổ in không chạy script, chặn mạng). */
const hfPair = z.object({ header: z.string().max(50000), footer: z.string().max(50000) }).strict();
// Mẫu có thể chứa logo dạng data URI (giới hạn ảnh 3 MB/phần ở engine → ~4 MB base64).
const HF_MAX = 5 * 1024 * 1024;
const hfVariants = z.object({ default: z.string().max(HF_MAX).optional(), first: z.string().max(HF_MAX).optional(), even: z.string().max(HF_MAX).optional() }).strict();
const pt = (max: number) => z.number().finite().min(0).max(max);
/** DOC-05: một section của PDF Word (nội dung + khổ trang + đầu/chân trang theo loại trang). */
const pdfSection = z
  .object({
    html: z.string().max(200 * 1024 * 1024),
    widthPt: pt(2000).min(72),
    heightPt: pt(2000).min(72),
    marginLeftPt: pt(1000),
    marginRightPt: pt(1000),
    marginTopPt: pt(1000).optional(),
    marginBottomPt: pt(1000).optional(),
    headerPt: pt(1000),
    footerPt: pt(1000),
    titlePg: z.boolean(),
    numStart: z.number().int().min(0).max(999999).optional(),
    numFmt: z.enum(["decimal", "lowerRoman", "upperRoman", "lowerLetter", "upperLetter"]).optional(),
    start: z.enum(["nextPage", "evenPage", "oddPage"]).optional(),
    header: hfVariants,
    footer: hfVariants,
    footnotes: z
      .array(z.object({ id: z.string().regex(/^\d{1,9}$/), label: z.string().max(40), paras: z.array(z.string().max(100000)).max(500), html: z.string().max(4 * 1024 * 1024).optional(), custom: z.boolean().optional() }).strict())
      .max(20000)
      .optional(),
    footnoteRestartPage: z.boolean().optional(),
    footnoteFmt: z.string().max(40).optional(),
  })
  .strict();

export const ExportRequestSchema = z.object({
  docId: z.string().max(100).nullable(),
  format: exportFormat,
  suggestedName: z.string().max(255),
  bytes: bytes.optional(),
  printHtml: z.string().max(200 * 1024 * 1024).optional(),
  pdfOptions: z
    .object({
      landscape: z.boolean().optional(),
      pageSize: z.union([z.enum(["A4", "A3", "Letter"]), z.object({ width: z.number().positive(), height: z.number().positive() })]).optional(),
      headerFooter: z
        .object({
          default: hfPair,
          first: hfPair.optional(),
          even: hfPair.optional(),
        })
        .strict()
        .optional(),
      // Khớp MAX_PDF_SECTIONS của trình Word (section tương thích đã được gộp trước khi gửi).
      sections: z.array(pdfSection).min(1).max(2000).optional(),
      evenAndOdd: z.boolean().optional(),
    })
    .optional(),
});

/** In / dựng PDF không ghi tệp (DOC-05: bản in Word có đầu/chân trang theo section). */
export const RenderPdfSchema = ExportRequestSchema.pick({ printHtml: true, pdfOptions: true }).strict();

export const PathsSchema = z.array(z.string().min(1).max(4096)).max(200);
/** Mật khẩu mở tệp Office 97–2003 (Office giới hạn 255 ký tự). */
export const LegacyPasswordSchema = z.string().min(1).max(255);
/** COLLAB-01: cách mở theo đường dẫn. */
export const OpenModesSchema = z.record(z.string().min(1).max(4096), z.enum(["edit", "readOnly", "copy"])).optional();
export const DocIdSchema = z.string().min(1).max(100);

const aiProvider = z.enum(["ollama", "openai-compatible", "anthropic"]);
const aiBaseUrl = z
  .string()
  .max(500)
  .refine((u) => u === "" || /^https?:\/\/[^\s]+$/i.test(u), "url");

export const AiConfigSchema = z
  .object({
    enabled: z.boolean(),
    provider: aiProvider,
    baseUrl: aiBaseUrl.optional(),
    model: z.string().max(200).optional(),
    cloudConsent: z.boolean(),
    // Main tự tính lại consentOrigin (applyAiConfigPatch); giá trị từ renderer bị bỏ qua.
    consentOrigin: z.string().max(600).optional(),
    timeoutSec: z.number().int().min(30).max(600).optional(),
  })
  .strict();

export const AiProviderCfgSchema = z.object({ provider: aiProvider, baseUrl: aiBaseUrl.optional(), model: z.string().max(200).optional() }).strict();
export const AiKeyBaseUrlSchema = aiBaseUrl.optional();
export const AiProviderIdSchema = aiProvider;
export const AiKeySchema = z.string().min(8).max(500).regex(/^[\x21-\x7e]+$/).nullable();
export const AiRunIdSchema = z.string().regex(/^[A-Za-z0-9_-]{1,64}$/);
/** AG-07: mở lượt hàng loạt (khai số mục/ký tự/máy chủ người dùng vừa đồng ý). */
export const AiBatchBeginSchema = z
  .object({ id: z.string().regex(/^[a-z0-9]{1,40}$/i), total: z.number().int().min(1).max(10000), chars: z.number().int().min(0).max(100_000_000), host: z.string().max(300) })
  .strict();
export const AiRequestSchema = z
  .object({
    task: z.enum(["rewrite", "shorten", "expand", "formal", "fix", "summarize", "translate-en", "translate-vi", "explain", "formula", "outline", "custom"]),
    instruction: z.string().max(4000).optional(),
    scopeLabel: z.string().max(200),
    content: z.string().max(200000),
    context: z.string().max(4000).optional(),
    kind: z.enum(["prose", "markdown", "html", "formula", "table"]),
    batch: z
      .object({ id: z.string().regex(/^[a-z0-9]{1,40}$/i), index: z.number().int().min(0).max(10000), total: z.number().int().min(1).max(10000), token: z.string().regex(/^[a-f0-9]{32}$/).optional() })
      .strict()
      .optional(),
  })
  .strict();

export const SettingsPatchSchema = z
  .object({
    locale: z.enum(["vi", "en"]),
    theme: z.enum(["system", "light", "dark"]),
    restoreSession: z.boolean(),
    outputFolder: z.string().max(4096).nullable(),
    nativeMenu: z.boolean(),
    autosaveRecoverySeconds: z.number().int().min(5).max(600),
    aiConfig: AiConfigSchema,
    /** COLLAB-01: tên hiển thị trong khóa sửa; rỗng = tên người dùng hệ điều hành. */
    // COLLAB-01: tên hiện cho người khác — bỏ ký tự điều khiển/định hướng (giả tên), gộp khoảng trắng.
    displayName: z
      .string()
      .max(400)
      .transform((v) => v.replace(/[\u0000-\u001f\u007f-\u009f\u061c\u200b-\u200f\u202a-\u202e\u2060-\u2069\ufeff]/g, " ").replace(/\s+/g, " ").trim().slice(0, 100).trim()),
  })
  .partial()
  .strict();

export const RecoveryMetaSchema = z.object({
  docId: z.string().min(1).max(100),
  revision: z.number().int().nonnegative(),
  format,
  displayName: z.string().max(255),
  sourcePath: z.string().max(4096).nullable(),
  sourceFingerprint: z
    .object({ identity: z.string(), size: z.number(), mtimeMs: z.number(), hash: z.string().optional() })
    .nullable(),
});

/** Không gian tên KV: chữ thường, số, gạch nối, dấu chấm. */
export const KvNamespaceSchema = z.string().regex(/^[a-z0-9][a-z0-9.-]{0,63}$/);
export const KV_MAX_BYTES = 8 * 1024 * 1024;

export const SessionTabsSchema = z.array(z.object({ path: z.string().min(1).max(4096) })).max(100);

// TPL-01 · Kho mẫu trực tuyến
export const CatalogUrlSchema = z.string().min(8).max(2048);
export const CatalogEntryIdSchema = z.string().regex(/^[a-z0-9][a-z0-9-]{0,63}$/);
export const CatalogKeySchema = z.string().regex(/^[A-Za-z0-9+/]{43}=$/);
export const InstalledTemplateIdSchema = z.string().regex(/^[a-z0-9][a-z0-9-]{0,63}@[0-9a-f]{12}$/);

// Bảng tạm hệ thống → Dán trong PowerPoint (clipboard-read.ts). Giới hạn khớp apps/slides/src/clipboard.ts.
export const CLIPBOARD_CAPS = {
  /** Tổng (ký tự chuỗi + byte ảnh) một lần đọc. */
  total: 16 * 1024 * 1024,
  /** JSON định dạng Taki (ký tự) — CLIP_MAX_CHARS. */
  taki: 16 * 1024 * 1024,
  /** Ảnh PNG (byte). */
  image: 10 * 1024 * 1024,
  /** HTML (ký tự) — HTML_MAX_CHARS. */
  html: 12 * 1024 * 1024,
} as const;
/** Kênh không nhận tham số: mọi đối số từ renderer đều bị từ chối. */
export const ClipboardReadArgsSchema = z.tuple([]);
/** Kết quả trả renderer (Main tự kiểm lại trước khi gửi). */
export const ClipboardPasteSchema = z
  .object({
    taki: z.string().min(1).max(CLIPBOARD_CAPS.taki).optional(),
    image: z.instanceof(Uint8Array).refine((b) => b.byteLength > 0 && b.byteLength <= CLIPBOARD_CAPS.image, "image").optional(),
    html: z.string().max(CLIPBOARD_CAPS.html).optional(),
    text: z.string().max(CLIPBOARD_CAPS.total).optional(),
    tooLarge: z.array(z.enum(["taki", "image", "html", "text"])).max(4).optional(),
  })
  .strict()
  .refine((v) => (v.taki?.length ?? 0) + (v.image?.byteLength ?? 0) + (v.html?.length ?? 0) + (v.text?.length ?? 0) <= CLIPBOARD_CAPS.total, "total");
