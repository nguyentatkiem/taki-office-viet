import { randomUUID } from "node:crypto";
import { promises as fsp } from "node:fs";
import path from "node:path";
import {
  baseName,
  formatFromName,
  fromSystemError,
  isImageName,
  LEGACY_EXTENSIONS,
  TakiError,
  type DocFormat,
  type DocumentRef,
  type FileFingerprint,
} from "@taki/core";
import { sniff } from "@taki/zip-gate";
import type { OpenedDocument, SaveRequest, SaveResult } from "../shared/api";
import { atomicWrite, fingerprintOf, sameFingerprint, withFileLock } from "./fs-utils";

export const MAX_OPEN_BYTES = 512 * 1024 * 1024;

interface OpenDoc {
  ref: DocumentRef;
}

export interface SaveDialogPort {
  /** Hỏi đường dẫn đích; null nếu người dùng hủy. */
  chooseSavePath(suggestedName: string, format: DocFormat): Promise<string | null>;
}

/** Thông tin cho bước kiểm đích trước khi ghi (COLLAB-01: không ghi lên tệp người khác đang giữ khóa). */
export interface SaveTargetInfo {
  mode: "save" | "saveAs" | "saveCopy";
  /** Đích là tệp nguồn của chính tài liệu. */
  ontoSource: boolean;
  /** Tài liệu đang ở chế độ chỉ đọc (trước lần lưu này). */
  readOnly: boolean;
}

/** Tên gợi ý cho bản sao: "Báo giá.docx" → "Báo giá (bản sao).docx". */
export function copyDisplayName(p: string): string {
  const b = baseName(p);
  const i = b.lastIndexOf(".");
  return i > 0 ? `${b.slice(0, i)} (bản sao)${b.slice(i)}` : `${b} (bản sao)`;
}

export function samePath(a: string, b: string): boolean {
  const na = path.resolve(a);
  const nb = path.resolve(b);
  return process.platform === "win32" || process.platform === "darwin" ? na.toLowerCase() === nb.toLowerCase() : na === nb;
}

/**
 * Dịch vụ tệp trong Main: giữ mapping docId → đường dẫn được cấp, fingerprint, lưu nguyên tử, kiểm xung đột.
 */
export class FileService {
  private docs = new Map<string, OpenDoc>();

  constructor(
    private dialogs: SaveDialogPort,
    private beforeOverwrite?: (target: string) => Promise<void>,
    /** Ném lỗi để từ chối ghi vào đích (gọi trong khóa tệp, trước khi ghi). */
    private guardTarget?: (target: string, info: SaveTargetInfo) => Promise<void>,
  ) {}

  list(): DocumentRef[] {
    return [...this.docs.values()].map((d) => d.ref);
  }
  get(docId: string): DocumentRef | undefined {
    return this.docs.get(docId)?.ref;
  }
  findByPath(p: string): DocumentRef | undefined {
    for (const d of this.docs.values()) if (d.ref.path && samePath(d.ref.path, p)) return d.ref;
    return undefined;
  }

  /** Kiểm tra đường dẫn được phép mở: tệp thường, đuôi được nhận diện. */
  private async validateOpenPath(p: string): Promise<void> {
    if (!path.isAbsolute(p)) throw new TakiError("PATH_NOT_GRANTED", "relative");
    const lower = p.toLowerCase();
    if (!formatFromName(p) && !LEGACY_EXTENSIONS.some((e) => lower.endsWith(e)) && !isImageName(p)) throw new TakiError("FORMAT_UNSUPPORTED");
    let st;
    try {
      st = await fsp.stat(p);
    } catch (e) {
      throw fromSystemError(e);
    }
    if (!st.isFile()) throw new TakiError("INVALID_FILE", "notAFile");
    if (st.size > MAX_OPEN_BYTES) throw new TakiError("FORMAT_UNSUPPORTED", "tooLarge");
  }

  /** Kiểm đường dẫn nguồn như open() nhưng không đọc (ảnh được đọc trong worker, từng tệp một). */
  async checkSource(p: string): Promise<void> {
    await this.validateOpenPath(p);
  }

  /** Đọc tệp nguồn để chuyển đổi (định dạng cũ/ODF) — cùng kiểm tra đường dẫn như open(); không đăng ký tài liệu. */
  async readSource(p: string): Promise<Uint8Array> {
    await this.validateOpenPath(p);
    try {
      return new Uint8Array(await fsp.readFile(p));
    } catch (e) {
      throw fromSystemError(e);
    }
  }

  /** `readOnly`: mở chỉ đọc theo lựa chọn người dùng (COLLAB-01 — tệp đang được người khác sửa); Lưu sẽ thành Lưu thành. */
  async open(p: string, opts: { readOnly?: boolean } = {}): Promise<OpenedDocument> {
    await this.validateOpenPath(p);
    const existing = this.findByPath(p);
    let bytes: Uint8Array;
    let fp: FileFingerprint;
    try {
      bytes = new Uint8Array(await fsp.readFile(p));
      fp = await fingerprintOf(p);
    } catch (e) {
      throw fromSystemError(e);
    }
    const s = await sniff(bytes, baseName(p));
    if (!s.format || s.status === "unsupported" || s.status === "needsConversion") {
      throw new TakiError(s.status === "needsConversion" ? "FORMAT_UNSUPPORTED" : "INVALID_FILE", s.reasonKey ?? "unknown");
    }
    let access: DocumentRef["access"] = opts.readOnly ? "read" : "readwrite";
    if (!opts.readOnly) try {
      await fsp.access(p, (await import("node:fs")).constants.W_OK);
    } catch {
      access = "read";
    }
    if (existing) {
      return { ref: existing, bytes, sniff: s };
    }
    const ref: DocumentRef = {
      id: randomUUID(),
      format: s.format,
      displayName: baseName(p),
      path: p,
      fileGrantId: randomUUID(),
      access,
      fingerprint: fp,
      openedAt: Date.now(),
    };
    this.docs.set(ref.id, { ref });
    return { ref, bytes, sniff: s };
  }

  /** Tải lại nội dung từ đĩa và chốt fingerprint mới. */
  async reload(docId: string): Promise<OpenedDocument> {
    const d = this.docs.get(docId);
    if (!d?.ref.path) throw new TakiError("NOT_FOUND");
    const bytes = new Uint8Array(await fsp.readFile(d.ref.path).catch((e) => Promise.reject(fromSystemError(e))));
    d.ref.fingerprint = await fingerprintOf(d.ref.path);
    const s = await sniff(bytes, d.ref.displayName);
    return { ref: d.ref, bytes, sniff: s };
  }

  /** Mở nội dung tệp thành tài liệu chưa đặt tên (COLLAB-01 "Mở bản sao") — không giữ đường dẫn nguồn. */
  async openCopy(p: string, displayName: string): Promise<OpenedDocument> {
    await this.validateOpenPath(p);
    let bytes: Uint8Array;
    try {
      bytes = new Uint8Array(await fsp.readFile(p));
    } catch (e) {
      throw fromSystemError(e);
    }
    const s = await sniff(bytes, baseName(p));
    if (!s.format || s.status === "unsupported" || s.status === "needsConversion") {
      throw new TakiError(s.status === "needsConversion" ? "FORMAT_UNSUPPORTED" : "INVALID_FILE", s.reasonKey ?? "unknown");
    }
    return { ref: this.registerUntitled(s.format, displayName), bytes, sniff: s };
  }

  registerUntitled(format: DocFormat, displayName: string): DocumentRef {
    const ref: DocumentRef = {
      id: randomUUID(),
      format,
      displayName,
      path: null,
      fileGrantId: null,
      access: "readwrite",
      fingerprint: null,
      openedAt: Date.now(),
    };
    this.docs.set(ref.id, { ref });
    return ref;
  }

  close(docId: string) {
    this.docs.delete(docId);
  }

  /** Kiểm tra tệp nguồn có bị sửa ngoài không. */
  async checkExternal(docId: string): Promise<{ changed: boolean; deleted: boolean; fingerprint: FileFingerprint | null }> {
    const d = this.docs.get(docId);
    if (!d?.ref.path || !d.ref.fingerprint) return { changed: false, deleted: false, fingerprint: null };
    try {
      const fp = await fingerprintOf(d.ref.path);
      return { changed: !sameFingerprint(fp, d.ref.fingerprint), deleted: false, fingerprint: fp };
    } catch {
      return { changed: true, deleted: true, fingerprint: null };
    }
  }

  /**
   * saveDocument (§4): lock theo tệp đích, kiểm xung đột, ghi tệp tạm cùng filesystem rồi thay.
   * - save: ghi vào tệp nguồn; tệp chưa đặt tên → Save As.
   * - saveAs: đổi reference sang tệp mới.
   * - saveCopy: giữ reference cũ.
   */
  async save(req: SaveRequest): Promise<SaveResult | null> {
    const d = this.docs.get(req.docId);
    if (!d) throw new TakiError("NOT_FOUND", "doc");
    let mode = req.mode;
    const readOnly = d.ref.access === "read";
    if (mode === "save" && (!d.ref.path || d.ref.access === "read" || d.ref.format !== req.format)) mode = "saveAs";

    let target: string;
    if (mode === "save") {
      target = d.ref.path!;
    } else {
      const chosen = await this.dialogs.chooseSavePath(req.suggestedName, req.format);
      if (!chosen) return null;
      target = chosen;
      const other = this.findByPath(target);
      if (other && other.id !== d.ref.id) throw new TakiError("FILE_LOCKED", "openInTab");
    }

    return withFileLock(target, async () => {
      const ontoSource = mode === "save" || (!!d.ref.path && samePath(d.ref.path, target));
      if (ontoSource && !req.force) {
        const ext = await this.checkExternal(d.ref.id);
        if (ext.changed) throw new TakiError("FILE_CHANGED", ext.deleted ? "deleted" : "modified");
      }
      if (this.guardTarget) await this.guardTarget(target, { mode, ontoSource, readOnly });
      if (ontoSource && this.beforeOverwrite) await this.beforeOverwrite(target).catch(() => undefined);
      await atomicWrite(target, req.bytes);
      const fp = await fingerprintOf(target);
      if (mode === "saveCopy") {
        if (d.ref.path && samePath(d.ref.path, target)) d.ref.fingerprint = fp;
        return { ref: d.ref, path: target };
      }
      d.ref.path = target;
      d.ref.displayName = baseName(target);
      d.ref.format = req.format;
      d.ref.fingerprint = fp;
      d.ref.access = "readwrite";
      d.ref.fileGrantId ??= randomUUID();
      return { ref: d.ref, path: target };
    });
  }

  /** Ghi tệp xuất đến đường dẫn đã được dialog cấp. */
  async writeOutput(target: string, data: Uint8Array): Promise<void> {
    if (this.findByPath(target)) throw new TakiError("FILE_LOCKED", "openInTab");
    await withFileLock(target, () => atomicWrite(target, data));
  }
}
