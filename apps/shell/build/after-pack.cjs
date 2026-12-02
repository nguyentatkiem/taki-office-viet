/**
 * Bật/tắt Electron fuses trên tệp thực thi đã đóng gói (electron-builder 25 chưa có tùy chọn `electronFuses`).
 *
 * - EnableNodeOptionsEnvironmentVariable = false: NODE_OPTIONS không chèn được mã vào tiến trình Main.
 * - EnableNodeCliInspectArguments = false: --inspect/--inspect-brk không mở cổng gỡ lỗi để chạy mã
 *   trong Main (ví dụ gỡ chính sách tổ chức đã nạp).
 * - OnlyLoadAppFromAsar = true: chỉ nạp ứng dụng từ app.asar, không nạp thư mục `app/` đặt cạnh.
 * - RunAsNode GIỮ BẬT: CLI/MCP đi kèm bản cài chạy bằng `ELECTRON_RUN_AS_NODE=1 <ứng dụng> resources/cli/taki-office.mjs`
 *   (đăng ký Claude Code/Codex dựa vào đó). Chế độ này chạy một tiến trình Node riêng với quyền của người
 *   dùng — không chạm được vào tiến trình Main đang chạy — nên không gỡ được chính sách đã nạp; nó chỉ làm được
 *   những gì người dùng vốn làm được với tệp của mình (xem docs/QUAN_TRI_TO_CHUC.md, “Giới hạn”).
 * - EnableEmbeddedAsarIntegrityValidation: chưa bật (cần electron-builder tạo hash asar cho từng nền tảng).
 */
const fs = require("node:fs");
const path = require("node:path");
const { flipFuses, FuseVersion, FuseV1Options } = require("@electron/fuses");

exports.FUSES = {
  version: FuseVersion.V1,
  [FuseV1Options.RunAsNode]: true,
  [FuseV1Options.EnableNodeOptionsEnvironmentVariable]: false,
  [FuseV1Options.EnableNodeCliInspectArguments]: false,
  [FuseV1Options.OnlyLoadAppFromAsar]: true,
};

exports.default = async function afterPack(context) {
  const { electronPlatformName, appOutDir, packager } = context;
  const name = packager.appInfo.productFilename;
  let exe;
  if (electronPlatformName === "darwin") exe = path.join(appOutDir, `${name}.app`);
  else if (electronPlatformName === "win32") {
    const want = [packager.executableName, packager.config.executableName, name].filter(Boolean).map((n) => `${n}.exe`.toLowerCase());
    const exes = fs.readdirSync(appOutDir).filter((f) => f.toLowerCase().endsWith(".exe"));
    const hit = exes.find((f) => want.includes(f.toLowerCase())) ?? (exes.length === 1 ? exes[0] : null);
    if (!hit) throw new Error(`after-pack: không tìm thấy tệp .exe chính trong ${appOutDir}: ${exes.join(", ")}`);
    exe = path.join(appOutDir, hit);
  } else exe = path.join(appOutDir, packager.executableName ?? packager.config.executableName ?? name);
  // macOS: ký lại ad-hoc sau khi sửa nhị phân (bản ký thật do bước ký số của CI thực hiện sau đó).
  await flipFuses(exe, { ...exports.FUSES, resetAdHocDarwinSignature: electronPlatformName === "darwin" && process.arch === "arm64" });
};
