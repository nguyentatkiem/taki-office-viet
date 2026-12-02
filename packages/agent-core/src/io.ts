import { randomBytes } from "node:crypto";
import { promises as fsp } from "node:fs";
import path from "node:path";
import { fromSystemError } from "@taki/core";

export async function readBytes(p: string): Promise<Uint8Array> {
  try {
    return new Uint8Array(await fsp.readFile(p));
  } catch (e) {
    throw fromSystemError(e);
  }
}

/** Ghi nguyên tử: tệp tạm cùng thư mục → rename. Không để lại tệp dở khi lỗi. */
export async function writeAtomic(target: string, data: Uint8Array): Promise<void> {
  const tmp = path.join(path.dirname(target), `.${path.basename(target)}.taki-${randomBytes(4).toString("hex")}.tmp`);
  try {
    await fsp.writeFile(tmp, data, { flag: "wx" });
    await fsp.rename(tmp, target);
  } catch (e) {
    await fsp.rm(tmp, { force: true }).catch(() => undefined);
    throw fromSystemError(e);
  }
}
