# Kiểm kê năng lực — TAKI Office Việt 0.1.0 (P0)

Trạng thái theo quy ước đặc tả: **Có và đã kiểm thử** · **Có, cần kiểm thử** · **Cần bổ sung** · **Không khả dụng trong build**.
“Đã kiểm thử” ở đây chỉ nghĩa là đã chạy trên **Linux x64 (Electron 33, Xvfb)** bằng unit test, smoke CLI/MCP và E2E giao diện tự động. **Chưa** kiểm thử cài đặt Windows/macOS, chưa đo hiệu năng NFR-02, chưa kiểm thử trợ năng bằng screen reader, chưa mở tệp đầu ra bằng Microsoft Office.

## Bằng chứng chạy

| Bộ kiểm thử | Lệnh | Kết quả (Linux x64) |
| --- | --- | --- |
| Unit test (9 tệp) | `npm test` | 85/85 đạt |
| Typecheck | `npm run typecheck` | sạch |
| Smoke CLI + MCP stdio | `node taki/smoke.mjs` | 16/16 đạt |
| E2E Electron thật | `xvfb-run -a npm run test:e2e` | 26/26 đạt, ảnh tại `tests/e2e/.tmp/screenshots` |

## Shell và thao tác chung

| ID | Trạng thái | Ghi chú |
| --- | --- | --- |
| CORE-01 Mở/kéo thả/Open With/CLI | Có và đã kiểm thử (Linux) | Mở 6 định dạng, tên tiếng Việt có dấu cách, không tab trùng, tệp hỏng báo lỗi không chặn batch; nhiều tệp → hộp thoại phân loại (UI-02). Open With trên Win/macOS cần kiểm thử |
| CORE-02 Tạo mới | Có, cần kiểm thử | 5 định dạng tạo trắng; PDF mở tệp. Tệp chưa đặt tên → Lưu thành (unit test) |
| CORE-03 Gần đây/ghim/tìm | Có và đã kiểm thử (Linux) | Tìm không dấu khớp có dấu; tệp mất → “Định vị lại”; bỏ khỏi danh sách không xóa tệp |
| CORE-04 Tab và phiên | Có và đã kiểm thử (Linux) | Đóng tab chưa lưu hỏi Lưu/Không lưu/Hủy; Hủy giữ tab; kéo sắp xếp tab; khôi phục tab phiên trước |
| CORE-05 Lưu/Lưu thành/Lưu bản sao | Có và đã kiểm thử (Linux) | Ghi tạm + rename, khóa theo tệp; Lưu bản sao giữ nguyên byte nguồn và tab vẫn dirty (FLOW-01) |
| CORE-06 Tự phục hồi | Có và đã kiểm thử (Linux) | Dừng đột ngột (SIGKILL) giữa lúc dirty → hộp thoại khôi phục, nội dung đúng, tệp nguồn không bị ghi |
| CORE-07 Sửa ngoài | Có, cần kiểm thử | Unit test FILE_CHANGED + banner; poll fingerprint 2 s. Chưa E2E |
| CORE-08 Hoàn tác/clipboard | Có, cần kiểm thử | Theo từng editor; phím tắt bỏ qua khi IME composition |
| CORE-09 Tìm/thay/zoom | Có, cần kiểm thử | Tìm có/không dấu trong cả 6 editor |
| CORE-10 In/xuất | Có và đã kiểm thử (Linux) | Xuất PDF từ Markdown qua printToPDF; hộp thoại Xuất có hàng đợi tác vụ (UI-22) |
| CORE-11 Cài đặt | Có, cần kiểm thử | Theme hệ thống/sáng/tối, ngôn ngữ, thư mục xuất, phím tắt, giới thiệu, đặt lại có xác nhận |
| CORE-12 | Không khả dụng trong build | P1 |

## Trình biên tập

| ID | Trạng thái | Ghi chú |
| --- | --- | --- |
| DOC-01..04, 06 | Có, cần kiểm thử | Tiptap + mammoth/docx. **Hạn chế:** mở DOCX có sẵn rồi lưu chỉ giữ cấu trúc (đề mục, danh sách, bảng, ảnh, đậm/nghiêng); phông/cỡ/màu/khoảng cách gốc có thể mất — có banner cảnh báo và gợi ý Lưu bản sao |
| DOC-05 Header/footer | Không khả dụng trong build | Cảnh báo trước khi lưu tệp có header/footer |
| XLS-01..06 | Có, cần kiểm thử | Lưới ảo, công thức (fast-formula-parser + hàm bổ sung), định dạng vi-VN, lọc/sắp xếp, nhập CSV 3 bước (FLOW-02 unit test). Biểu đồ/pivot có thể mất khi lưu — có cảnh báo |
| PPT-01..04 | Có, cần kiểm thử | Vá XML tại chỗ; slide không sửa giữ nguyên byte và ID. Nhóm/bảng/biểu đồ chỉ hiển thị khung giữ chỗ và được giữ nguyên |
| PDF-01..03 | Có, cần kiểm thử | pdf.js xem/tìm; chú thích PDF thật (pdf-lib); tổ chức trang. Trang không có lớp chữ được báo rõ |
| PDF-04 | Không khả dụng trong build | Không dùng lớp phủ giả |
| HTML-01..03, MD-01..03 | Có và đã kiểm thử (Linux) một phần | Preview `sandbox=""` + CSP, không chạy script (E2E); lưu giữ BOM/line ending; xuất PDF/DOCX/HTML |

## Tiếng Việt, mẫu, tích hợp

| ID | Trạng thái | Ghi chú |
| --- | --- | --- |
| VN-01 | Có, cần kiểm thử | Tìm NFC/không dấu; chưa thử Telex/VNI trên OS thật |
| VN-02 | Có và đã kiểm thử (unit) | 1.234,5 / dd/mm/yyyy / ₫; ngày 31/02 bị từ chối; giá trị mơ hồ được đánh dấu |
| VN-03 | Có, cần kiểm thử | Báo giá (DOCX), Thu chi (XLSX), Báo cáo tuần (PPTX) — dữ liệu giả, sinh bởi `scripts/build-templates.mjs` |
| VN-04..08 | Không khả dụng trong build | P1, hiển thị ở trang Công cụ kèm lý do |
| AG-01 | Có, cần kiểm thử | `node taki/office.mjs setup/open/cli/mcp-config/mcp-register` |
| AG-02 CLI | Có và đã kiểm thử (Linux) | JSON stdout, tiến độ stderr, mã thoát phân loại, không ghi đè |
| AG-03 MCP | Có và đã kiểm thử (Linux, headless) | Handshake, list, đọc trong phạm vi, từ chối ngoài phạm vi/ghi đè, `--read-only`. Đăng ký qua `claude mcp add`/`codex mcp add` chưa chạy trên máy có cài hai trợ lý |
| AG-04..07 | Không khả dụng trong build | P1 |

## Đóng gói

| Nền tảng | Trạng thái |
| --- | --- |
| Linux x64 AppImage/DEB | Cấu hình có (`apps/shell/electron-builder.cjs`), CI build trong `.github/workflows/taki-desktop.yml`; cài đặt trên máy sạch cần kiểm thử |
| Windows x64 NSIS, macOS arm64/x64 DMG | Cấu hình có, **chưa build/chưa ký số**. Cập nhật tự động tắt (chưa có feed ký) |
