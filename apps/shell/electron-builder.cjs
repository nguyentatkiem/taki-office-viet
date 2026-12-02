/** Cấu hình đóng gói đa nền tảng. Ký số/notarize chỉ bật khi có chứng chỉ trong CI. */
const fileAssoc = [
  { ext: "docx", name: "Văn bản Word", role: "Editor" },
  { ext: "xlsx", name: "Bảng tính Excel", role: "Editor" },
  { ext: "pptx", name: "Trình chiếu PowerPoint", role: "Editor" },
  { ext: "pdf", name: "Tài liệu PDF", role: "Viewer" },
  { ext: ["html", "htm"], name: "Trang HTML", role: "Editor" },
  { ext: ["md", "markdown"], name: "Markdown", role: "Editor" },
  { ext: ["csv", "tsv"], name: "Bảng dữ liệu CSV", role: "Editor" },
];

module.exports = {
  appId: "vn.taki.office",
  productName: "TAKI Office Viet",
  executableName: "taki-office",
  copyright: "© TAKI Office Việt contributors — MIT",
  directories: { output: "release", buildResources: "apps/shell/build" },
  files: ["apps/shell/out/**", "package.json", "!**/*.map"],
  extraResources: [
    { from: "taki/templates", to: "templates", filter: ["**/*"] },
    { from: "packages/cli/dist", to: "cli", filter: ["**/*"] },
    { from: "LICENSE", to: "LICENSE" },
    { from: "NOTICE.md", to: "NOTICE.md" },
  ],
  asar: true,
  // Tất cả phụ thuộc đã được bundle vào out/ — không cần node_modules trong gói.
  includeSubNodeModules: false,
  npmRebuild: false,
  fileAssociations: fileAssoc,
  // Không tự giành quyền mở tệp mặc định (NFR-07): chỉ đăng ký "Open With".
  linux: {
    target: ["AppImage", "deb"],
    category: "Office",
    synopsis: "Bộ văn phòng tiếng Việt chạy local",
    artifactName: "TAKI-Office-Viet-${version}-linux-${arch}.${ext}",
  },
  deb: { packageName: "taki-office-viet" },
  mac: {
    target: [{ target: "dmg", arch: ["arm64", "x64"] }, { target: "zip", arch: ["arm64", "x64"] }],
    category: "public.app-category.productivity",
    hardenedRuntime: true,
    artifactName: "TAKI-Office-Viet-${version}-mac-${arch}.${ext}",
  },
  win: {
    target: [{ target: "nsis", arch: ["x64"] }],
    artifactName: "TAKI-Office-Viet-${version}-win-${arch}.${ext}",
  },
  nsis: { oneClick: false, perMachine: false, allowToChangeInstallationDirectory: true, deleteAppDataOnUninstall: false },
  publish: null,
};
