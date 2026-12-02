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

/** Kích thước tối đa của thư mục trung tâm (danh mục mục) — đủ cho maxEntries mục tên dài. */
const MAX_CENTRAL_DIR = 64 * 1024 * 1024;

/**
 * Đọc bản ghi cuối thư mục trung tâm (EOCD, kể cả Zip64) TRƯỚC khi đưa cho JSZip: JSZip phân tích toàn bộ danh mục
 * (hàng triệu mục → chặn luồng chính hàng chục giây, hàng GB bộ nhớ) rồi mới đếm. Vượt giới hạn → từ chối ngay.
 */
export function preflightZip(bytes: Uint8Array): { entries: number; centralDirSize: number } {
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const n = bytes.length;
  if (n < 22) throw new TakiError("INVALID_FILE", "zip");
  // EOCD nằm trong 22 + 65535 byte cuối (chú thích tối đa 64 KB); lấy bản ghi gần cuối nhất như JSZip.
  let eocd = -1;
  for (let i = n - 22; i >= Math.max(0, n - 22 - 0xffff); i--) {
    if (dv.getUint32(i, true) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) throw new TakiError("INVALID_FILE", "zip");
  let entries = dv.getUint16(eocd + 10, true);
  let cdSize = dv.getUint32(eocd + 12, true);
  let cdOffset = dv.getUint32(eocd + 16, true);
  let cdEnd = eocd;
  // Zip64: trường đầy (0xFFFF/0xFFFFFFFF) → đọc bản ghi Zip64 qua bộ định vị ngay trước EOCD.
  if (entries === 0xffff || cdSize === 0xffffffff || dv.getUint32(eocd + 16, true) === 0xffffffff) {
    const loc = eocd - 20;
    if (loc >= 0 && dv.getUint32(loc, true) === 0x07064b50) {
      const off = Number(dv.getBigUint64(loc + 8, true));
      if (!(off >= 0 && off + 56 <= n) || dv.getUint32(off, true) !== 0x06064b50) throw new TakiError("INVALID_FILE", "zip");
      const e64 = dv.getBigUint64(off + 32, true);
      const s64 = dv.getBigUint64(off + 40, true);
      if (e64 > BigInt(ZIP_LIMITS.maxEntries) || s64 > BigInt(MAX_CENTRAL_DIR)) throw new TakiError("INVALID_FILE", "zipTooManyEntries");
      entries = Number(e64);
      cdSize = Number(s64);
      cdOffset = Number(dv.getBigUint64(off + 48, true));
      cdEnd = off;
    }
  }
  if (entries > ZIP_LIMITS.maxEntries) throw new TakiError("INVALID_FILE", "zipTooManyEntries");
  if (cdSize > MAX_CENTRAL_DIR) throw new TakiError("INVALID_FILE", "zipTooManyEntries");
  // Thư mục trung tâm phải kết thúc đúng ở bản ghi cuối (như JSZip dò khi có dữ liệu chèn trước tệp ZIP).
  const start = cdEnd - cdSize;
  if (start < 0 || (cdOffset !== start && !(cdOffset < start && start - cdOffset <= n))) throw new TakiError("INVALID_FILE", "zip");
  // Tự đếm mục trong phạm vi khai báo (JSZip đọc MỌI tiêu đề liền nhau bất kể số mục khai báo).
  let count = 0;
  let p = start;
  while (p < cdEnd) {
    if (p + 46 > cdEnd || dv.getUint32(p, true) !== 0x02014b50) throw new TakiError("INVALID_FILE", "zip");
    if (++count > ZIP_LIMITS.maxEntries) throw new TakiError("INVALID_FILE", "zipTooManyEntries");
    p += 46 + dv.getUint16(p + 28, true) + dv.getUint16(p + 30, true) + dv.getUint16(p + 32, true);
  }
  if (p !== cdEnd) throw new TakiError("INVALID_FILE", "zip");
  return { entries: count, centralDirSize: cdSize };
}

/** Mở ZIP có kiểm tra giới hạn; lỗi → INVALID_FILE. */
export async function openZipSafely(bytes: Uint8Array): Promise<JSZip> {
  preflightZip(bytes);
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
