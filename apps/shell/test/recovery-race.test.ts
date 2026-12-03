// Hồi quy tự kiểm tra 0.7: discard() gọi xen khi write() còn đang tạo thư mục không được để bản nháp "sống lại".
import { mkdtempSync, promises as fsp } from "node:fs";
import os from "node:os";
import path from "node:path";
import { afterEach, expect, it, vi } from "vitest";
import { RecoveryStore } from "../src/main/stores";

afterEach(() => vi.restoreAllMocks());

it("bỏ bản nháp khi write() đang chờ mkdir: không còn bản nháp", async () => {
  const dir = mkdtempSync(path.join(os.tmpdir(), "taki-rec-race-"));
  const r = new RecoveryStore(path.join(dir, "rec"));
  const real = fsp.mkdir.bind(fsp);
  // Giả lập threadpool bận: mkdir mất 20 ms.
  vi.spyOn(fsp, "mkdir").mockImplementation(async (...a: Parameters<typeof fsp.mkdir>) => {
    await new Promise((s) => setTimeout(s, 20));
    return real(...a);
  });
  const w = r.write({ docId: "d1", revision: 1, format: "md", displayName: "x", sourcePath: null, sourceFingerprint: null }, new Uint8Array(10));
  await new Promise((res) => setTimeout(res, 1));
  await Promise.all([w, r.discard("d1")]);
  expect(await r.list()).toEqual([]);
  await fsp.rm(dir, { recursive: true, force: true });
});
