# Hướng dẫn cho agent (Claude Code, Codex) và người đóng góp

- Đặc tả nguồn: `TAKI_OFFICE_VIET_01_DAC_TA_CHUC_NANG.md` (đã tóm lược trong README). Trạng thái thật: `taki/AUDIT.md` và `packages/core/src/capabilities.ts` — cập nhật cả hai khi bật/tắt chức năng.
- Không bật nút cho chức năng chưa chạy. Dùng registry năng lực + lý do (khóa i18n `capability.*`).
- Trước khi báo cáo: `npm run typecheck && npm test && npm run build:all && node taki/smoke.mjs`, và `xvfb-run -a npm run test:e2e` khi chạm UI. Không suy rộng kết quả headless thành “giao diện đã kiểm thử”.
- Renderer không dùng Node/fs. Kênh IPC mới: khai báo trong `apps/shell/src/shared/api.ts`, schema trong `schemas.ts`, xác thực trong main (`handle()` đã kiểm tra sender).
- Lưu tệp luôn qua `FileService.save` (khóa, fingerprint, ghi tạm + rename). Không ghi thẳng vào tệp người dùng.
- Trình biên tập mới cài đặt `EditorModule` trong `packages/ui/src/editor.ts`; gọi `host.changed()` chỉ khi dữ liệu thật đổi (không khi cuộn/zoom/chọn). Phím tắt bỏ qua khi `isComposing`.
- Chuỗi giao diện tiếng Việt trước; khóa dùng chung trong `packages/i18n`.
- Fixture và mẫu chỉ dùng dữ liệu hư cấu.
