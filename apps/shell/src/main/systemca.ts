import { execFile } from "node:child_process";
import { X509Certificate } from "node:crypto";
import { promises as fsp } from "node:fs";
import tls from "node:tls";

/**
 * Chứng chỉ gốc tin cậy của hệ điều hành cho tầng tải Node (`netfetch.ts`).
 *
 * Electron 33 dùng Node 20: chưa có `tls.getCACertificates('system')`, và Node `https` chỉ tin bộ CA đóng gói sẵn
 * (`tls.rootCertificates`). Công ty cài CA riêng (proxy giải mã TLS, máy chủ nội bộ) vào kho hệ điều hành → cần đọc thêm:
 * - Windows: kho "Trusted Root Certification Authorities" (LocalMachine\Root + CurrentUser\Root + AuthRoot) qua PowerShell
 *   gọi bằng ĐƯỜNG DẪN TUYỆT ĐỐI trong %SystemRoot% (không tìm theo thư mục hiện hành/PATH).
 * - macOS: `/usr/bin/security find-certificate -a -p` CHỈ trên SystemRootCertificates.keychain và /Library/Keychains/System.keychain
 *   (nơi MDM/IT cài CA tin cậy cho cả máy). Không đọc keychain đăng nhập: chứng chỉ ở đó có thể chỉ được lưu, chưa được tin.
 * - Linux: tệp gói CA của bản phân phối (/etc/ssl/certs/ca-certificates.crt…), SSL_CERT_FILE.
 * Cộng thêm NODE_EXTRA_CA_CERTS (khi truyền `ca` riêng, Node KHÔNG tự cộng bộ mặc định → phải gộp tay).
 *
 * Giới hạn đã biết: chỉ lấy chứng chỉ trong kho, không đọc thiết lập tin cậy chi tiết (macOS trust settings, chứng chỉ
 * bị đánh dấu "không tin" trong kho Disallowed của Windows không được loại). Chỉ dùng chứng chỉ phân tích được và còn hạn.
 */

export type RunFn = (cmd: string, args: string[]) => Promise<string>;
export type ReadFn = (p: string) => Promise<string>;

const MAX_CERTS = 3000;
const MAX_BYTES = 16 * 1024 * 1024;

const defaultRun: RunFn = (cmd, args) =>
  new Promise((resolve, reject) =>
    // cwd cố định: không chạy trong thư mục tài liệu của người dùng.
    execFile(cmd, args, { timeout: 15000, maxBuffer: MAX_BYTES, windowsHide: true, encoding: "utf8", cwd: process.platform === "win32" ? windowsPowerShellPath().replace(/\\[^\\]+$/, "") : "/" }, (err, stdout) => (err ? reject(err) : resolve(stdout))),
  );
const defaultRead: ReadFn = (p) => fsp.readFile(p, "utf8");

const LINUX_BUNDLES = [
  "/etc/ssl/certs/ca-certificates.crt",
  "/etc/pki/tls/certs/ca-bundle.crt",
  "/etc/pki/ca-trust/extracted/pem/tls-ca-bundle.pem",
  "/etc/ssl/ca-bundle.pem",
  "/etc/ssl/cert.pem",
];

/** Tách chuỗi PEM nhiều chứng chỉ; chỉ giữ chứng chỉ phân tích được, còn hạn; bỏ trùng. */
export function splitPems(text: string, now = Date.now()): string[] {
  const out = new Set<string>();
  const re = /-----BEGIN CERTIFICATE-----[\s\S]+?-----END CERTIFICATE-----/g;
  for (const m of text.matchAll(re)) {
    if (out.size >= MAX_CERTS) break;
    const pem = m[0].replace(/\r/g, "");
    try {
      const c = new X509Certificate(pem);
      if (Date.parse(c.validTo) < now) continue;
      out.add(pem);
    } catch {
      /* hỏng → bỏ */
    }
  }
  return [...out];
}

const b64ToPem = (b64: string) => `-----BEGIN CERTIFICATE-----\n${b64.replace(/\s+/g, "").replace(/(.{64})/g, "$1\n").replace(/\n$/, "")}\n-----END CERTIFICATE-----`;

/** Đường dẫn powershell.exe tuyệt đối từ SystemRoot (đã kiểm dạng "X:\\…"); sai dạng → C:\\Windows. */
export function windowsPowerShellPath(env: NodeJS.ProcessEnv = process.env): string {
  const root = env.SystemRoot ?? env.SYSTEMROOT ?? env.windir ?? "";
  const ok = /^[A-Za-z]:\\[^"<>|?*\x00-\x1f;%]{1,200}$/.test(root) && !root.includes("..");
  return `${(ok ? root : "C:\\Windows").replace(/\\+$/, "")}\\System32\\WindowsPowerShell\\v1.0\\powershell.exe`;
}

export async function loadSystemCAs(platform: NodeJS.Platform = process.platform, run: RunFn = defaultRun, read: ReadFn = defaultRead, env: NodeJS.ProcessEnv = process.env): Promise<string[]> {
  const getCa = (tls as unknown as { getCACertificates?: (t: string) => string[] }).getCACertificates;
  if (typeof getCa === "function" && run === defaultRun && read === defaultRead) {
    try {
      return splitPems(getCa("system").join("\n"));
    } catch {
      /* rơi xuống cách theo nền tảng */
    }
  }
  let text = "";
  try {
    if (platform === "win32") {
      const ps =
        "$ErrorActionPreference='SilentlyContinue';" +
        "Get-ChildItem -Path Cert:\\LocalMachine\\Root,Cert:\\CurrentUser\\Root,Cert:\\LocalMachine\\AuthRoot | ForEach-Object { [Convert]::ToBase64String($_.RawData) }";
      const out = await run(windowsPowerShellPath(env), ["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", ps]);
      text = out
        .split(/\r?\n/)
        .map((l) => l.trim())
        .filter((l) => /^[A-Za-z0-9+/=]{100,}$/.test(l))
        .map(b64ToPem)
        .join("\n");
    } else if (platform === "darwin") {
      const keychains = ["/System/Library/Keychains/SystemRootCertificates.keychain", "/Library/Keychains/System.keychain"];
      const parts = await Promise.all(keychains.map((k) => run("/usr/bin/security", ["find-certificate", "-a", "-p", k]).catch(() => "")));
      text = parts.join("\n");
    } else {
      const files = [env.SSL_CERT_FILE, ...LINUX_BUNDLES].filter((x): x is string => !!x);
      for (const f of files) {
        const t = await read(f).catch(() => "");
        if (t.includes("BEGIN CERTIFICATE")) {
          text += `\n${t}`;
          if (f !== env.SSL_CERT_FILE) break; // một gói của bản phân phối là đủ
        }
      }
    }
  } catch {
    text = "";
  }
  return splitPems(text);
}

/** Đọc NODE_EXTRA_CA_CERTS (nếu có). */
export async function loadExtraCAs(env: NodeJS.ProcessEnv = process.env, read: ReadFn = defaultRead): Promise<string[]> {
  const f = env.NODE_EXTRA_CA_CERTS;
  if (!f) return [];
  return splitPems(await read(f).catch(() => ""));
}

/**
 * Kho hệ điều hành đọc một lần cho cả tiến trình (kho mẫu và Trợ lý AI dùng chung; PowerShell chậm). Kết quả rỗng/lỗi
 * KHÔNG được nhớ mãi: thử lại sau `RETRY_MS` (máy vừa khởi động, PowerShell bị chặn tạm thời…).
 */
const RETRY_MS = 60_000;
let systemCache: { p: Promise<string[]>; until: number } | null = null;
export function cachedSystemCAs(now = Date.now(), load: () => Promise<string[]> = () => loadSystemCAs()): Promise<string[]> {
  if (systemCache && now < systemCache.until) return systemCache.p;
  const entry = { p: load().catch(() => [] as string[]), until: Number.POSITIVE_INFINITY };
  entry.p.then((v) => {
    if (!v.length) entry.until = Date.now() + RETRY_MS;
  });
  systemCache = entry;
  return entry.p;
}
/** Chỉ cho kiểm thử. */
export const resetSystemCaCache = () => (systemCache = null);
const defaultSystem = () => cachedSystemCAs();

/** Bộ CA đầy đủ: gốc đóng gói của Node + hệ điều hành + NODE_EXTRA_CA_CERTS + `extra` (kiểm thử). */
export async function buildTrustStore(opts: { system?: () => Promise<string[]>; env?: NodeJS.ProcessEnv; extra?: (string | Buffer)[] } = {}): Promise<string[]> {
  return (await buildTrust(opts)).ca;
}

/** Như buildTrustStore, kèm `systemOk` = đọc được ít nhất một chứng chỉ từ kho hệ điều hành (để người gọi biết có nên thử lại). */
export async function buildTrust(opts: { system?: () => Promise<string[]>; env?: NodeJS.ProcessEnv; extra?: (string | Buffer)[] } = {}): Promise<{ ca: string[]; systemOk: boolean }> {
  const [sys, extra] = await Promise.all([(opts.system ?? defaultSystem)().catch(() => [] as string[]), loadExtraCAs(opts.env ?? process.env)]);
  const set = new Set<string>([...tls.rootCertificates, ...sys, ...extra]);
  for (const e of opts.extra ?? []) set.add(typeof e === "string" ? e : e.toString("utf8"));
  return { ca: [...set], systemOk: sys.length > 0 };
}
