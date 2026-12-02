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
    })
    .optional(),
});

export const PathsSchema = z.array(z.string().min(1).max(4096)).max(200);
export const DocIdSchema = z.string().min(1).max(100);

export const SettingsPatchSchema = z
  .object({
    locale: z.enum(["vi", "en"]),
    theme: z.enum(["system", "light", "dark"]),
    restoreSession: z.boolean(),
    outputFolder: z.string().max(4096).nullable(),
    nativeMenu: z.boolean(),
    autosaveRecoverySeconds: z.number().int().min(5).max(600),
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
