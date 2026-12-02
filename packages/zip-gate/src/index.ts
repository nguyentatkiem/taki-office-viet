import JSZip from "jszip";
import { formatFromName, LEGACY_EXTENSIONS, TakiError, type SniffResult } from "@taki/core";

/** Giới hạn chống zip bomb / path traversal cho mọi tệp OOXML (đầu vào không tin cậy). */
export const ZIP_LIMITS = {
  maxEntries: 20000,
  maxTotalUncompressed: 1024 * 1024 * 1024,
  maxRatio: 200,
};

const CFB_MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

function startsWith(bytes: Uint8Array, sig: number[]): boolean {
  return sig.every((b, i) => bytes[i] === b);
}

export function isZip(bytes: Uint8Array): boolean {
  return bytes.length > 4 && bytes[0] === 0x50 && bytes[1] === 0x4b && (bytes[2] === 0x03 || bytes[2] === 0x05) ;
}
export function isCfb(bytes: Uint8Array): boolean {
  return bytes.length > 8 && startsWith(bytes, CFB_MAGIC);
}
export function isPdf(bytes: Uint8Array): boolean {
  const head = new TextDecoder("latin1").decode(bytes.subarray(0, 1024));
  return head.includes("%PDF-");
}

/** Mở ZIP có kiểm tra giới hạn; lỗi → INVALID_FILE. */
export async function openZipSafely(bytes: Uint8Array): Promise<JSZip> {
  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(bytes);
  } catch (e) {
    throw new TakiError("INVALID_FILE", "zip", { cause: e });
  }
  const files = Object.values(zip.files);
  if (files.length > ZIP_LIMITS.maxEntries) throw new TakiError("INVALID_FILE", "zipTooManyEntries");
  let total = 0;
  for (const f of files) {
    const name = f.name;
    if (name.includes("..") || name.startsWith("/") || /^[a-zA-Z]:/.test(name)) throw new TakiError("INVALID_FILE", "zipPathTraversal");
    const data = (f as unknown as { _data?: { uncompressedSize?: number; compressedSize?: number } })._data;
    const u = data?.uncompressedSize ?? 0;
    const c = data?.compressedSize ?? 0;
    total += u;
    if (c > 0 && u / c > ZIP_LIMITS.maxRatio && u > 10 * 1024 * 1024) throw new TakiError("INVALID_FILE", "zipRatio");
  }
  if (total > ZIP_LIMITS.maxTotalUncompressed) throw new TakiError("INVALID_FILE", "zipTooLarge");
  return zip;
}

/**
 * Giải nén thử từng mục với bộ đếm byte thật (không tin kích thước khai báo trong header).
 * Dừng ngay khi vượt giới hạn — chống zip bomb khai báo sai kích thước.
 */
export async function verifyZipInflation(zip: JSZip, limit = ZIP_LIMITS.maxTotalUncompressed): Promise<void> {
  let total = 0;
  for (const f of Object.values(zip.files)) {
    if (f.dir) continue;
    await new Promise<void>((resolve, reject) => {
      let done = false;
      const stream = (f as unknown as { internalStream(t: string): { on(ev: string, cb: (x?: unknown) => void): unknown; resume(): void; pause(): void } }).internalStream("uint8array");
      stream.on("data", (chunk) => {
        if (done) return;
        total += (chunk as Uint8Array).byteLength;
        if (total > limit) {
          done = true;
          stream.pause();
          reject(new TakiError("INVALID_FILE", "zipTooLarge"));
        }
      });
      stream.on("error", (e) => {
        if (done) return;
        done = true;
        reject(new TakiError("INVALID_FILE", "zipCorrupt", { cause: e }));
      });
      stream.on("end", () => {
        if (done) return;
        done = true;
        resolve();
      });
      stream.resume();
    });
  }
}

/**
 * Phân loại bằng extension kết hợp header và cấu trúc (§2).
 * ZIP đổi tên thành DOCX → INVALID_FILE có hướng xử lý.
 */
export async function sniff(bytes: Uint8Array, fileName: string): Promise<SniffResult> {
  const lower = fileName.toLowerCase();
  const byExt = formatFromName(fileName);
  const warnings: string[] = [];

  if (LEGACY_EXTENSIONS.some((e) => lower.endsWith(e))) {
    // Chi tiết (mật khẩu, BIFF5, RTF…) do @taki/legacy-import kiểm ở tiến trình Main khi phân loại/mở.
    if (/\.(docm|dotm|xlsm|xltm|pptm|potm)$/.test(lower)) return { format: null, status: "needsConversion", reasonKey: "sniff.macroFormat", warnings: ["macro"] };
    return { format: null, status: "needsConversion", reasonKey: "sniff.legacy", warnings };
  }

  if (byExt === "docx" || byExt === "xlsx" || byExt === "pptx") {
    if (isCfb(bytes)) {
      // OOXML mã hóa được bọc trong CFB với EncryptionInfo.
      return { format: byExt, status: "unsupported", reasonKey: "sniff.encrypted", warnings };
    }
    if (!isZip(bytes)) return { format: byExt, status: "unsupported", reasonKey: "sniff.notZip", warnings };
    let zip: JSZip;
    try {
      zip = await openZipSafely(bytes);
      await verifyZipInflation(zip);
    } catch {
      return { format: byExt, status: "unsupported", reasonKey: "sniff.corrupt", warnings };
    }
    const part = { docx: "word/document.xml", xlsx: "xl/workbook.xml", pptx: "ppt/presentation.xml" }[byExt];
    if (!zip.file("[Content_Types].xml") || !zip.file(part)) {
      const actual = zip.file("word/document.xml") ? "docx" : zip.file("xl/workbook.xml") ? "xlsx" : zip.file("ppt/presentation.xml") ? "pptx" : null;
      return { format: byExt, status: "unsupported", reasonKey: actual ? "sniff.wrongExtension" : "sniff.plainZip", warnings: actual ? [actual] : [] };
    }
    if (Object.keys(zip.files).some((n) => /vbaProject\.bin$/i.test(n))) warnings.push("macro");
    return { format: byExt, status: "editable", warnings };
  }

  if (byExt === "pdf") {
    if (!isPdf(bytes)) return { format: "pdf", status: "unsupported", reasonKey: "sniff.notPdf", warnings };
    const tail = new TextDecoder("latin1").decode(bytes.length > 4096 ? bytes.subarray(bytes.length - 4096) : bytes);
    const whole = bytes.length < 8 * 1024 * 1024 ? new TextDecoder("latin1").decode(bytes) : tail;
    // PDF-07: PDF có mật khẩu vẫn mở được — trình PDF hỏi mật khẩu (không lưu mật khẩu ở đâu cả).
    if (/\/Encrypt\s/.test(whole)) warnings.push("encrypted");
    if (/\/ByteRange\s*\[/.test(whole)) warnings.push("signature");
    if (/\/AcroForm/.test(whole)) warnings.push("form");
    return { format: "pdf", status: "editable", warnings };
  }

  if (byExt === "html" || byExt === "md" || byExt === "csv" || byExt === "tsv") {
    if (isZip(bytes) || isCfb(bytes) || isPdf(bytes)) return { format: byExt, status: "unsupported", reasonKey: "sniff.binaryText", warnings };
    if (bytes.subarray(0, 8192).includes(0) && !(bytes[0] === 0xff || bytes[0] === 0xfe)) {
      return { format: byExt, status: "unsupported", reasonKey: "sniff.binaryText", warnings };
    }
    return { format: byExt, status: "editable", warnings };
  }

  return { format: null, status: "unsupported", reasonKey: "sniff.unknown", warnings };
}
