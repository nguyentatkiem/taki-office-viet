/** Cấu hình đóng gói đa nền tảng. Ký số/notarize chỉ bật khi có chứng chỉ trong CI. */
/** Mỗi mục một đuôi tệp: AppImage/DEB chỉ nhận chuỗi, không nhận mảng. */
const fileAssoc = [
  ["docx", "Văn bản Word", "application/vnd.openxmlformats-officedocument.wordprocessingml.document"],
  ["xlsx", "Bảng tính Excel", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"],
  ["pptx", "Trình chiếu PowerPoint", "application/vnd.openxmlformats-officedocument.presentationml.presentation"],
  ["pdf", "Tài liệu PDF", "application/pdf", "Viewer"],
  ["html", "Trang HTML", "text/html"],
  ["htm", "Trang HTML", "text/html"],
  ["md", "Markdown", "text/markdown"],
  ["markdown", "Markdown", "text/markdown"],
  ["csv", "Bảng dữ liệu CSV", "text/csv"],
  ["tsv", "Bảng dữ liệu TSV", "text/tab-separated-values"],
].map(([ext, name, mimeType, role = "Editor"]) => ({ ext, name, mimeType, role }));

module.exports = {
  appId: "vn.taki.office",
  productName: "TAKI Office Viet",
  // executableName chỉ đặt cho Linux/Windows: electron-builder 26 dùng nó làm tên gói .app trên macOS
  // (thành "taki-office.app" thay vì "TAKI Office Viet.app").
  copyright: "© TAKI Office Việt contributors — MIT",
  directories: { output: "release", buildResources: "apps/shell/build" },
  files: ["apps/shell/out/**", "package.json", "!**/*.map", "!node_modules/**"],
  extraResources: [
    { from: "taki/templates", to: "templates", filter: ["**/*"] },
    { from: "packages/cli/dist", to: "cli", filter: ["**/*"] },
    { from: "LICENSE", to: "LICENSE" },
    { from: "NOTICE.md", to: "NOTICE.md" },
  ],
  asar: true,
  // Tất cả phụ thuộc đã được bundle vào out/ — không cần node_modules trong gói.
  // (electron-builder 26 bỏ tùy chọn includeSubNodeModules; mẫu "files" bên dưới đã loại node_modules.)
  npmRebuild: false,
  // Electron fuses (chặn NODE_OPTIONS/--inspect vào Main, chỉ nạp app.asar) — xem build/after-pack.cjs.
  afterPack: "apps/shell/build/after-pack.cjs",
  // Không tự giành quyền mở tệp mặc định (NFR-07). Windows: build/installer.nsh tự đăng ký «Mở bằng»
  // (fileAssociations của electron-builder trên NSIS ghi đè chương trình mặc định nên không dùng ở đó).
  icon: "apps/shell/build/icon.png",
  linux: {
    executableName: "taki-office",
    target: ["AppImage", "deb"],
    maintainer: "TAKI Office Việt contributors",
    category: "Office",
    fileAssociations: fileAssoc,
    synopsis: "Bộ văn phòng tiếng Việt chạy local",
    artifactName: "TAKI-Office-Viet-${version}-linux-${arch}.${ext}",
  },
  deb: { packageName: "taki-office-viet" },
  mac: {
    target: [{ target: "dmg", arch: ["arm64", "x64"] }, { target: "zip", arch: ["arm64", "x64"] }],
    category: "public.app-category.productivity",
    hardenedRuntime: true,
    fileAssociations: fileAssoc,
    artifactName: "TAKI-Office-Viet-${version}-mac-${arch}.${ext}",
  },
  win: {
    executableName: "taki-office",
    target: [{ target: "nsis", arch: ["x64"] }],
    artifactName: "TAKI-Office-Viet-${version}-win-${arch}.${ext}",
  },
  // Trình cài có hướng dẫn, tiếng Việt; các trang tuỳ biến ở build/installer.nsh (có trang chọn thư mục riêng
  // nên tắt trang mặc định). Chữ trên trang: node scripts/installer-text.mjs; ảnh: scripts/installer-art.py.
  nsis: {
    oneClick: false,
    perMachine: false,
    allowToChangeInstallationDirectory: false,
    deleteAppDataOnUninstall: false,
    installerLanguages: ["vi_VN"],
    language: "1066",
    shortcutName: "TAKI Office Việt",
    uninstallDisplayName: "TAKI Office Việt ${version}",
  },
  publish: null,
};
