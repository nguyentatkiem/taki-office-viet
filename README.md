# TAKI Office Việt

Bộ văn phòng desktop **miễn phí, chạy trên máy (local-first), mặc định tiếng Việt** cho Windows, macOS và Linux. Một cửa sổ, sáu trình biên tập: **Word (DOCX), Excel (XLSX/CSV), PowerPoint (PPTX), PDF, HTML, Markdown**. Không cần đăng nhập, dùng được khi ngắt mạng. Có CLI và máy chủ MCP để Claude Code / Codex làm việc với tài liệu.

> Bản 0.3.0 gồm **P0, các tính năng nâng cao P1** (công cụ tiếng Việt, hồ sơ và điền mẫu, đối soát Shopee/TikTok Shop, OCR, theo dõi thay đổi, biểu đồ, trợ lý AI có duyệt…) **và P2 không cần máy chủ** (chính sách tổ chức, kho mẫu trực tuyến có chữ ký, đồng bộ qua thư mục đám mây/NAS, cộng tác trên thư mục dùng chung — xem [`docs/P2_DAC_TA.md`](docs/P2_DAC_TA.md), tài liệu cho IT [`docs/QUAN_TRI_TO_CHUC.md`](docs/QUAN_TRI_TO_CHUC.md)). Đây là bản dựa trên theo đặc tả [`docs/TAKI_OFFICE_VIET_01_DAC_TA_CHUC_NANG.md`](docs/TAKI_OFFICE_VIET_01_DAC_TA_CHUC_NANG.md). Trạng thái thực của từng chức năng nằm ở [`taki/AUDIT.md`](taki/AUDIT.md) và trong ứng dụng (Cài đặt → Năng lực bản build). Chức năng chưa có hoặc bị tổ chức tắt được hiển thị “Không khả dụng” kèm lý do — không có nút giả.

![TAKI Office Việt — Trang chủ](docs/images/01-trang-chu.png)

📘 **[Hướng dẫn sử dụng chi tiết (có ảnh chụp)](docs/HUONG_DAN_SU_DUNG.md)** — cài đặt, sáu trình biên tập, nhập CSV, trình chiếu, PDF, lưu/khôi phục, Claude Code/Codex, phím tắt, hỏi đáp.

| Văn bản | Bảng tính | Trình chiếu |
| --- | --- | --- |
| ![Word](docs/images/10-word-soan-thao.png) | ![Excel](docs/images/20-excel-bang-tinh.png) | ![PowerPoint](docs/images/30-powerpoint-chinh-sua.png) |
| **PDF** | **HTML** | **Markdown** |
| ![PDF](docs/images/40-pdf-doc-chu-thich.png) | ![HTML](docs/images/50-html-ma-va-xem-truoc.png) | ![Markdown](docs/images/51-markdown-chia-doi.png) |

## Bắt đầu nhanh

```bash
node taki/office.mjs setup      # kiểm tra Node ≥ 20, cài phụ thuộc, build
node taki/office.mjs open       # mở ứng dụng
```

Phát triển (Vite hot reload + Electron):

```bash
npm ci
npm run dev
```

## Lệnh

| Lệnh | Việc làm |
| --- | --- |
| `npm run typecheck` | Kiểm tra kiểu TypeScript toàn repo |
| `npm test` | Unit test (Vitest) cho engine, dịch vụ tệp, tiếng Việt |
| `npm run build:all` | Sinh mẫu, build giao diện (Vite), main/preload/CLI (esbuild) |
| `node taki/smoke.mjs` | Smoke CLI + MCP stdio headless |
| `xvfb-run -a npm run test:e2e` | E2E Electron thật (Linux cần Xvfb), lưu ảnh chụp ở `tests/e2e/.tmp/screenshots` |
| `xvfb-run -a node tests/e2e/editors.mjs` | E2E thao tác từng trình biên tập, đọc lại tệp bằng LibreOffice |
| `xvfb-run -a node tests/e2e/p1.mjs` | E2E tính năng nâng cao: công cụ tiếng Việt, điền mẫu, đối soát, OCR, biểu đồ, theo dõi thay đổi, công thức, chuyển tiếp |
| `xvfb-run -a npm run docs:screenshots` | Chụp lại toàn bộ ảnh trong `docs/images` từ ứng dụng thật |
| `npm run dist:linux` / `dist:mac` / `dist:win` | Đóng gói AppImage+DEB / DMG+ZIP / NSIS |

## CLI và MCP

```bash
node taki/office.mjs cli info "Báo giá.docx"
node taki/office.mjs cli convert "Ghi chú.md" "Ghi chú.docx"
node taki/office.mjs cli convert "đơn hàng.csv" "đơn hàng.xlsx"
node taki/office.mjs cli pdf extract "Hồ sơ.pdf" "Trang 1-2.pdf" --pages 1-2
node taki/office.mjs cli templates create bao-gia "Báo giá Minh An.docx"
node taki/office.mjs mcp-register claude      # hoặc codex; dùng CLI chính thức của trợ lý
node taki/office.mjs mcp-config claude        # chỉ in cấu hình để tự thêm
```

JSON trên stdout, tiến độ trên stderr. Mã thoát: `0` thành công, `2` sai cú pháp, `3` tệp/định dạng không hợp lệ, `4` quyền/đường dẫn, `5` xung đột (đích đã tồn tại), `6` chưa khả dụng. Mọi lệnh ghi **luôn tạo tệp mới**; ghi đè chỉ khi có `--overwrite`.

MCP stdio (`taki-office mcp --root <thư mục> [--read-only]`) chỉ đọc/ghi trong thư mục được cấp (giải symlink), không ghi đè tệp, ghi nhật ký kiểm toán thao tác ghi tại `~/.taki-office/mcp-audit.log`. Công cụ: `taki_capabilities`, `taki_info`, `taki_read`, `taki_templates_list`, `taki_convert`, `taki_pdf_pages`, `taki_template_create`.

## Kiến trúc

```
apps/shell        Electron: main (dịch vụ tệp, quyền, lưu nguyên tử, phục hồi), preload (IPC có schema), renderer (Home, tab, hộp thoại)
apps/docs         Word editor (Tiptap)            packages/docx-engine   DOCX ⇄ HTML (mammoth + docx)
apps/sheets       Excel editor (lưới ảo)          packages/xlsx-gateway  XLSX (exceljs) + công thức + CSV
apps/slides       PowerPoint editor + trình chiếu packages/pptx-engine   PPTX vá XML tại chỗ
apps/pdf          PDF viewer/chú thích/tổ chức    packages/pdf-ops       pdf-lib: trang, chú thích thật
apps/html         HTML nguồn + xem trước cô lập   packages/markup        Markdown, sanitize, CSP preview
apps/markdown     Markdown GFM chia đôi
packages/core     mã lỗi, định dạng, năng lực     packages/zip-gate      nhận diện tệp, chống zip bomb
packages/vn-tools tìm có/không dấu, số/ngày vi-VN, CSV
packages/agent-core, packages/cli                 CLI + MCP dùng chung engine
taki/             office.mjs, smoke.mjs, templates/, AUDIT.md
```

Nguyên tắc bảo mật: renderer không truy cập filesystem (contextIsolation + sandbox), IPC chỉ nhận từ khung chính và được xác thực bằng zod, nội dung tài liệu/HTML/ZIP là dữ liệu không tin cậy, preview HTML chạy trong iframe `sandbox` + CSP chặn mạng, không bao giờ chạy VBA/script của tệp.

## Giấy phép

MIT — xem [`LICENSE`](LICENSE) và [`NOTICE.md`](NOTICE.md).
