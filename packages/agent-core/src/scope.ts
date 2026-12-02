import { promises as fsp, realpathSync } from "node:fs";
import path from "node:path";
import { TakiError } from "@taki/core";

/**
 * Phạm vi đường dẫn cho CLI/MCP: chỉ đọc/ghi trong các thư mục được cấp.
 * Symlink được giải bằng realpath để không thoát khỏi phạm vi.
 */
export class PathScope {
  readonly roots: string[];
  constructor(roots: string[], readonly allowWrite: boolean) {
    this.roots = roots.map((r) => {
      const abs = path.resolve(r);
      try {
        return realpathSync.native(abs);
      } catch {
        return abs;
      }
    });
  }
  static unrestricted(allowWrite = true): PathScope {
    return new PathScope([], allowWrite);
  }
  private inside(real: string): boolean {
    if (!this.roots.length) return true;
    const ci = process.platform === "win32" || process.platform === "darwin";
    const norm = (s: string) => (ci ? s.toLowerCase() : s);
    return this.roots.some((r) => {
      const rel = path.relative(norm(r), norm(real));
      return rel === "" || (rel !== ".." && !rel.startsWith(".." + path.sep) && !path.isAbsolute(rel));
    });
  }
  async forRead(p: string): Promise<string> {
    const abs = path.resolve(p);
    let real: string;
    try {
      real = await fsp.realpath(abs);
    } catch {
      throw new TakiError("NOT_FOUND", path.basename(abs));
    }
    if (!this.inside(real)) throw new TakiError("PATH_NOT_GRANTED", path.basename(abs));
    return real;
  }
  async forWrite(p: string, overwrite = false): Promise<string> {
    if (!this.allowWrite) throw new TakiError("PERMISSION_DENIED", "readOnlyScope");
    const abs = path.resolve(p);
    let dirReal: string;
    try {
      dirReal = await fsp.realpath(path.dirname(abs));
    } catch {
      throw new TakiError("NOT_FOUND", "outputDir");
    }
    const target = path.join(dirReal, path.basename(abs));
    if (!this.inside(target)) throw new TakiError("PATH_NOT_GRANTED", path.basename(abs));
    const exists = await fsp.lstat(target).then(() => true, () => false);
    if (exists && !overwrite) throw new TakiError("FILE_EXISTS", path.basename(abs));
    return target;
  }
}
