import path from "node:path";
import { TakiError } from "@taki/core";

/**
 * Quyền truy cập đường dẫn của renderer (mô hình: renderer có thể bị chiếm bởi nội dung tài liệu độc hại).
 *
 * Renderer KHÔNG được tự đưa đường dẫn tùy ý cho Main để đọc/ghi/mở. Một đường dẫn chỉ được dùng khi nó đến
 * từ nguồn do Main sở hữu:
 *  - hộp thoại hệ thống (Mở, Lưu, Tìm lại vị trí);
 *  - hệ điều hành (tham số dòng lệnh, open-file, second-instance);
 *  - kéo thả: preload lấy đường dẫn bằng webUtils.getPathForFile(File) — trang không thể tạo File có đường dẫn;
 *  - dữ liệu Main tự lưu (Gần đây, phiên đã lọc, bản phục hồi đã kiểm, tệp đang mở, tệp vừa xuất).
 */
export class PathGrants {
  private set = new Set<string>();
  constructor(
    private opts: {
      /** Nguồn tin cậy được tra lúc kiểm (Gần đây, phiên, phục hồi, tài liệu đang mở…). */
      trusted?: (p: string) => Promise<boolean> | boolean;
      /** Chỉ dùng cho kiểm thử E2E ở bản chưa đóng gói. */
      grantAll?: boolean;
      platform?: NodeJS.Platform;
    } = {},
  ) {}

  private get win() {
    return (this.opts.platform ?? process.platform) === "win32";
  }

  /** Khóa so sánh: đường dẫn tuyệt đối chuẩn hóa; Windows/macOS không phân biệt hoa thường. */
  key(p: string): string {
    const pp = this.win ? path.win32 : path.posix;
    const r = pp.normalize(p);
    const plat = this.opts.platform ?? process.platform;
    return plat === "win32" || plat === "darwin" ? r.toLowerCase() : r;
  }

  grant(p: string): void {
    if (typeof p === "string" && p && isAbsoluteFor(p, this.opts.platform)) this.set.add(this.key(p));
  }
  grantAll(paths: Iterable<string>): void {
    for (const p of paths) this.grant(p);
  }

  async isGranted(p: unknown): Promise<boolean> {
    if (typeof p !== "string" || !p || p.length > 4096 || p.includes("\0")) return false;
    if (!isAbsoluteFor(p, this.opts.platform)) return false;
    if (this.opts.grantAll) return true;
    if (this.set.has(this.key(p))) return true;
    return !!(await this.opts.trusted?.(p));
  }

  /** Ném PATH_NOT_GRANTED — gọi TRƯỚC mọi truy cập hệ tệp (kể cả stat: tránh lộ NTLM qua đường dẫn UNC). */
  async assert(p: unknown): Promise<string> {
    if (!(await this.isGranted(p))) throw new TakiError("PATH_NOT_GRANTED", isUncPath(String(p)) ? "unc" : "notGranted");
    return p as string;
  }
}

function isAbsoluteFor(p: string, platform?: NodeJS.Platform): boolean {
  return (platform ?? process.platform) === "win32" ? path.win32.isAbsolute(p) : path.posix.isAbsolute(p);
}

/** Đường dẫn mạng/thiết bị Windows: \\server\share, //server/share, \\?\…, \\.\… */
export function isUncPath(p: string): boolean {
  return /^[\\/]{2}/.test(p);
}

/**
 * Đuôi tệp được phép mở bằng ứng dụng mặc định của hệ thống ("Mở tệp" sau khi xuất).
 * Danh sách trắng: chỉ định dạng tài liệu ứng dụng tự xuất — không bao giờ là tệp chạy được
 * (.exe, .bat, .cmd, .lnk, .desktop, .command, .app, .sh, .js, .vbs, .scr, .jar…).
 */
const LAUNCHABLE = new Set([".pdf", ".docx", ".xlsx", ".pptx", ".csv", ".tsv", ".md", ".markdown", ".txt", ".png", ".jpg", ".jpeg", ".html", ".htm"]);
export function isLaunchableOutput(p: string): boolean {
  const ext = path.extname(p).toLowerCase();
  return LAUNCHABLE.has(ext);
}
