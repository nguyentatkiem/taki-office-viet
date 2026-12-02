/**
 * Mở tệp định dạng cũ/ODF/có macro thành bản sao OOXML (spec §2): tệp gốc không bao giờ bị ghi.
 * - Bộ chuyển có sẵn (@taki/legacy-import) chạy trong tiến trình tiện ích riêng (utilityProcess: giới hạn heap, RSS, thời gian).
 * - Tùy chọn: LibreOffice trên máy người dùng (chất lượng cao hơn cho DOC/PPT/RTF) — không bao giờ bắt buộc.
 */
import { execFile, spawn, type ChildProcess } from "node:child_process";
import { existsSync, promises as fsp } from "node:fs";
import os from "node:os";
import path from "node:path";
import { pathToFileURL } from "node:url";
import { TakiError } from "@taki/core";
import { convertLegacy, FIDELITY, legacyKindFromName, TARGET_OF, type ConversionResult, type LegacyKind } from "@taki/legacy-import";
import type { LegacyReply } from "./legacy-worker";
import { startUtility } from "./utility-host";
import { sniff } from "@taki/zip-gate";

export const LEGACY_TIMEOUT_MS = 120_000;
const WORKER_HEAP_MB = 2048;
/** Trần bộ nhớ thường trú của tiến trình chuyển đổi (gồm cả ArrayBuffer ngoài heap V8). */
const WORKER_RSS_MB = 3072;
const LO_MAX_OUTPUT = 512 * 1024 * 1024;

/** Thông tin chuyển đổi gửi kèm tài liệu đã mở (hiển thị dải thông báo). */
export interface ConversionInfo {
  from: LegacyKind;
  sourceName: string;
  engine: "builtin" | "libreoffice";
  fidelity: string;
  notes: string[];
  fonts: string[];
  legacyVnFonts: string[];
  /** Có LibreOffice trên máy để chuyển lại chất lượng cao hơn. */
  libreOffice: boolean;
}

function workerFile(): string | null {
  const f = path.join(__dirname, "legacy-worker.cjs");
  return existsSync(f) ? f : null;
}

/**
 * Chuyển trong tiến trình tiện ích riêng (giới hạn heap/RSS/thời gian); khi chạy test/dev chưa bundle thì chạy trực tiếp.
 * `password`: mật khẩu mở tệp do người dùng nhập (chỉ dùng cho lần chuyển này, không lưu).
 */
export async function runBuiltin(bytes: Uint8Array, name: string, timeoutMs = LEGACY_TIMEOUT_MS, password?: string): Promise<ConversionResult> {
  const wf = workerFile();
  if (!wf) return convertLegacy(bytes, name, { password });
  const rpc = startUtility(wf, {
    name: "TAKI chuyển tệp cũ",
    heapMb: WORKER_HEAP_MB,
    rssMb: WORKER_RSS_MB,
    opTimeoutMs: timeoutMs,
    errors: { timeout: "legacy.timeout", tooLarge: "legacy.tooLarge", died: "legacy.corrupt" },
  });
  try {
    const r = await rpc.call<LegacyReply>({ bytes, name, password });
    if (!r.ok) throw new TakiError(r.code, r.detail);
    return { ...r.value, bytes: new Uint8Array(r.value.bytes) };
  } finally {
    rpc.close();
  }
}

// ---------- LibreOffice (tùy chọn) ----------

let soffice: string | null | undefined;

/** Tìm soffice ở vị trí cài đặt chuẩn và trong PATH. Không bao giờ tải về hay cài đặt. */
export function findLibreOffice(env: NodeJS.ProcessEnv = process.env, platform = process.platform): string | null {
  if (soffice !== undefined && env === process.env) return soffice;
  const cands: string[] = [];
  if (platform === "win32") {
    for (const base of [env.ProgramFiles, env["ProgramFiles(x86)"], "C:\\Program Files", "C:\\Program Files (x86)"]) if (base) cands.push(path.win32.join(base, "LibreOffice", "program", "soffice.exe"));
  } else if (platform === "darwin") cands.push("/Applications/LibreOffice.app/Contents/MacOS/soffice");
  else cands.push("/usr/bin/soffice", "/usr/bin/libreoffice", "/usr/local/bin/soffice", "/opt/libreoffice/program/soffice", "/snap/bin/libreoffice");
  for (const dir of (env.PATH ?? "").split(path.delimiter)) if (dir && path.isAbsolute(dir)) cands.push(path.join(dir, platform === "win32" ? "soffice.exe" : "soffice"));
  const found = cands.find((c) => {
    try {
      return existsSync(c);
    } catch {
      return false;
    }
  }) ?? null;
  if (env === process.env) soffice = found;
  return found;
}

const LO_FILTER: Record<"docx" | "xlsx" | "pptx", string> = {
  docx: "docx:MS Word 2007 XML",
  xlsx: "xlsx:Calc MS Excel 2007 XML",
  pptx: "pptx:Impress MS PowerPoint 2007 XML",
};

/**
 * Hồ sơ LibreOffice tạm: chặn tải nội dung từ xa (proxy chết, không danh sách bỏ qua; chặn liên kết từ tài liệu
 * không tin cậy), tắt kiểm tra cập nhật. Không đảm bảo tuyệt đối — LibreOffice là chương trình ngoài.
 */
const LO_PROFILE = `<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Inet/Settings"><prop oor:name="ooInetProxyType" oor:op="fuse"><value>2</value></prop></item>
<item oor:path="/org.openoffice.Inet/Settings"><prop oor:name="ooInetHTTPProxyName" oor:op="fuse"><value>127.0.0.1</value></prop></item>
<item oor:path="/org.openoffice.Inet/Settings"><prop oor:name="ooInetHTTPProxyPort" oor:op="fuse"><value>9</value></prop></item>
<item oor:path="/org.openoffice.Inet/Settings"><prop oor:name="ooInetHTTPSProxyName" oor:op="fuse"><value>127.0.0.1</value></prop></item>
<item oor:path="/org.openoffice.Inet/Settings"><prop oor:name="ooInetHTTPSProxyPort" oor:op="fuse"><value>9</value></prop></item>
<item oor:path="/org.openoffice.Inet/Settings"><prop oor:name="ooInetNoProxy" oor:op="fuse"><value></value></prop></item>
<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="BlockUntrustedRefererLinks" oor:op="fuse"><value>true</value></prop></item>
<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="MacroSecurityLevel" oor:op="fuse"><value>3</value></prop></item>
<item oor:path="/org.openoffice.Office.Jobs/Jobs/org.openoffice.Office.Jobs:Job['UpdateCheck']/Arguments"><prop oor:name="AutoCheckEnabled" oor:op="fuse"><value>false</value></prop></item>
</oor:items>
`;

const DEAD_PROXY = "http://127.0.0.1:9";

/** Kết thúc cả cây tiến trình LibreOffice (oosplash → soffice.bin) và chờ chúng thoát hẳn. */
async function killTree(child: ChildProcess): Promise<void> {
  if (!child.pid) return;
  if (process.platform === "win32") {
    await new Promise<void>((r) => execFile("taskkill", ["/PID", String(child.pid), "/T", "/F"], { windowsHide: true }, () => r()));
    return;
  }
  try {
    process.kill(-child.pid, "SIGKILL");
  } catch {
    /* đã thoát */
  }
  for (let i = 0; i < 50; i++) {
    try {
      process.kill(-child.pid, 0);
    } catch {
      return; // nhóm tiến trình không còn
    }
    await new Promise((r) => setTimeout(r, 100));
  }
}

/**
 * Chuyển bằng LibreOffice headless: tệp nguồn được CHÉP vào thư mục tạm 0700 (bản gốc không bị chạm tới),
 * hồ sơ LibreOffice riêng (tạm, chặn mạng), giới hạn thời gian (giết cả nhóm tiến trình), đọc lại kết quả,
 * rồi mới xóa thư mục tạm sau khi mọi tiến trình đã thoát.
 */
export async function runLibreOffice(bytes: Uint8Array, name: string, timeoutMs = LEGACY_TIMEOUT_MS): Promise<{ format: "docx" | "xlsx" | "pptx"; bytes: Uint8Array }> {
  const exe = findLibreOffice();
  if (!exe) throw new TakiError("FORMAT_UNSUPPORTED", "legacy.noLibreOffice");
  const kind = legacyKindFromName(name);
  if (!kind) throw new TakiError("FORMAT_UNSUPPORTED", "legacy.unknown");
  const format = TARGET_OF[kind];
  const tmp = await fsp.mkdtemp(path.join(os.tmpdir(), "taki-lo-"));
  let child: ChildProcess | null = null;
  try {
    await fsp.chmod(tmp, 0o700).catch(() => undefined);
    const ext = path.extname(name).toLowerCase().replace(/[^.a-z]/g, "") || ".bin";
    const input = path.join(tmp, "nguon" + ext);
    const outDir = path.join(tmp, "out");
    const profileDir = path.join(tmp, "profile");
    await fsp.mkdir(outDir, { mode: 0o700 });
    await fsp.mkdir(path.join(profileDir, "user"), { recursive: true, mode: 0o700 });
    await fsp.writeFile(path.join(profileDir, "user", "registrymodifications.xcu"), LO_PROFILE, { mode: 0o600 });
    await fsp.writeFile(input, bytes, { mode: 0o600 });
    const env: NodeJS.ProcessEnv = { ...process.env, SAL_USE_VCLPLUGIN: "svp", http_proxy: DEAD_PROXY, https_proxy: DEAD_PROXY, HTTP_PROXY: DEAD_PROXY, HTTPS_PROXY: DEAD_PROXY, no_proxy: "", NO_PROXY: "" };
    const args = [`-env:UserInstallation=${pathToFileURL(profileDir).href}`, "--headless", "--norestore", "--nolockcheck", "--nodefault", "--nologo", "--convert-to", LO_FILTER[format], "--outdir", outDir, input];
    const c = spawn(exe, args, { detached: process.platform !== "win32", stdio: "ignore", windowsHide: true, env });
    child = c;
    await new Promise<void>((resolve, reject) => {
      let timedOut = false;
      const timer = setTimeout(() => {
        timedOut = true;
        void killTree(c);
      }, timeoutMs);
      c.on("error", () => {
        clearTimeout(timer);
        reject(new TakiError("PROCESS_FAILED", "legacy.libreOfficeFailed"));
      });
      c.on("close", (code) => {
        clearTimeout(timer);
        if (timedOut) reject(new TakiError("PROCESS_FAILED", "legacy.timeout"));
        else if (code === 0) resolve();
        else reject(new TakiError("PROCESS_FAILED", "legacy.libreOfficeFailed"));
      });
    });
    const outFile = path.join(outDir, "nguon." + format);
    const st = await fsp.stat(outFile).catch(() => null);
    if (!st || st.size === 0 || st.size > LO_MAX_OUTPUT) throw new TakiError("PROCESS_FAILED", "legacy.libreOfficeFailed");
    const out = new Uint8Array(await fsp.readFile(outFile));
    const check = await sniff(out, "x." + format);
    if (check.status !== "editable") throw new TakiError("PROCESS_FAILED", "legacy.outputInvalid");
    return { format, bytes: out };
  } finally {
    // Không xóa thư mục khi LibreOffice còn chạy (nó có thể tạo lại thư mục với nội dung người dùng).
    if (child) await killTree(child);
    await fsp.rm(tmp, { recursive: true, force: true }).catch(() => undefined);
  }
}

export function conversionInfo(r: { kind: LegacyKind; notes: string[]; fonts: string[]; legacyVnFonts: string[] }, sourceName: string, engine: "builtin" | "libreoffice"): ConversionInfo {
  return {
    from: r.kind,
    sourceName,
    engine,
    fidelity: engine === "libreoffice" ? "Chuyển bằng LibreOffice trên máy — kiểm tra lại bố cục trước khi lưu." : FIDELITY[r.kind],
    notes: r.notes,
    fonts: r.fonts,
    legacyVnFonts: r.legacyVnFonts,
    libreOffice: engine === "builtin" && !!findLibreOffice(),
  };
}
