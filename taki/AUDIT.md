# Kiểm kê năng lực — TAKI Office Việt 0.5.1 (P0–P2)

Trạng thái theo quy ước đặc tả: **Có và đã kiểm thử** · **Có, cần kiểm thử** · **Cần bổ sung** · **Không khả dụng trong build**.
“Đã kiểm thử” ở đây chỉ nghĩa là đã chạy trên **Linux x64 (Electron 33, Xvfb)** bằng unit test, smoke CLI/MCP và E2E giao diện tự động. **Chưa** kiểm thử cài đặt Windows/macOS, chưa đo hiệu năng NFR-02, chưa kiểm thử trợ năng bằng screen reader, chưa mở tệp đầu ra bằng Microsoft Office.

## Bằng chứng chạy

| Bộ kiểm thử | Lệnh | Kết quả (Linux x64) |
| --- | --- | --- |
| Unit test (101 tệp, bản 0.5.1) | `npm test` | 1178/1178 đạt |
| Typecheck + lint (biến thừa) | `npm run typecheck && npm run lint` | sạch |
| Smoke CLI + MCP stdio | `node taki/smoke.mjs` | 16/16 đạt |
| E2E Electron — luồng chung | `xvfb-run -a npm run test:e2e` | 26/26 đạt, ảnh tại `tests/e2e/.tmp/screenshots` |
| E2E Electron — thao tác từng editor + đọc lại bằng LibreOffice | `xvfb-run -a node tests/e2e/editors.mjs` | 37/37 đạt (Word/Excel/PowerPoint lưu rồi mở bằng LibreOffice; PDF xoay trang kiểm bằng pdf-lib; theme tối; cửa sổ 800×600; không lỗi JS) |
| Hiệu năng (1 lần đo, container 4 lõi) | `xvfb-run -a node tests/e2e/perf.mjs` | Home 0,08 s · XLSX 10.000×20 1,75 s · PDF 100 trang 0,23 s · DOCX 30 trang 0,44 s · gõ p95 33 ms. Chưa đo đủ 20 lần trên máy chuẩn theo NFR-02 |

## Vòng rà soát và sửa lỗi (02/12/2026)

Ba agent rà mã độc lập (shell/bảo mật; Word/Excel; PowerPoint/PDF/HTML/Markdown) tái hiện được 43 lỗi; tất cả đã sửa kèm test hồi quy. Các nhóm chính:
- **Dữ liệu:** công thức tham chiếu sheet khác/vùng bị dời sai khi chèn-xóa hàng; sắp xếp làm công thức trỏ nhầm hàng; mất hyperlink/rich text ở ô không sửa; ô gộp không dời; tên định nghĩa bị ghi đè `#NAME?`; ký tự điều khiển làm DOCX/PPTX không mở được; mất đoạn trống; mất ghi chú khi nhân bản slide; mất đối tượng trùng id; thuộc tính `b="0"` bị bỏ; liên kết nội bộ PDF hỏng khi sắp xếp/trích trang; thao tác PDF nhanh liên tiếp làm mất chú thích; “Định dạng” HTML xóa ký tự `<`.
- **Lưu và phục hồi:** bản nháp “hồi sinh” sau khi lưu/bỏ; khôi phục ghi đè tệp đã đổi bên ngoài mà không hỏi; tự động lưu nháp từng xóa lịch sử hoàn tác (Excel) và đẩy người dùng ra khỏi chế độ sửa chữ (PowerPoint); mở nhiều tệp làm mất mục Gần đây; trạng thái xung đột không hiển thị; Cmd+Q trên macOS bỏ qua hỏi lưu.
- **Bảo mật:** cửa sổ in tải tài nguyên mạng từ HTML không tin cậy và chặn mạng nhầm trên phiên chính; nhiều cách vượt qua bộ lọc HTML; doctype bị biến thành chữ làm CSP xem trước mất hiệu lực (phát hiện bởi E2E); zip bomb khai báo sai kích thước; trích dẫn tham số khi đăng ký Claude/Codex trên Windows; chèn công thức CSV; tên tệp dành riêng của Windows.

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
| DOC-01..04, 06 | Có, cần kiểm thử | Tiptap + mammoth/docx. Lưu đè tệp DOCX có sẵn ghép vào **gói gốc**: khối chưa sửa chép nguyên XML; đoạn đã sửa giữ pPr/rPr gốc (căn theo ký tự); styles/theme/numbering/header/footer/section/chú thích giữ nguyên (xem mục "Lưu đè giữ định dạng" bên dưới). **Còn mất khi sửa đúng đoạn đó:** trường khác PAGE/NUMPAGES/TOC, hộp văn bản, SmartArt, biểu đồ, công thức; hàng/ô thêm vào bảng dùng định dạng mặc định |
| DOC-05 Header/footer | Có, cần kiểm thử | Sửa đầu/chân trang theo section: mặc định, khác ở trang đầu, chẵn/lẻ; chữ + căn lề/đậm/nghiêng/cỡ; trường PAGE/NUMPAGES; phần có ảnh/bảng/hình giữ nguyên, chỉ đọc. Xuất PDF và In theo từng section: khổ/hướng giấy, đầu/chân trang (đầu, chẵn, mặc định), đánh số lại/kiểu số, trang trắng cho section bắt đầu trang chẵn/lẻ (mỗi section dựng riêng, đầu/chân trang là lớp phủ ghép bằng pdf-lib). In = PDF đó dựng thành ảnh từng trang (pdf.js) qua cửa sổ in cô lập |
| XLS-01..06 | Có, cần kiểm thử | Lưới ảo, công thức (fast-formula-parser + hàm bổ sung), định dạng vi-VN, lọc/sắp xếp, nhập CSV 3 bước (FLOW-02 unit test). Biểu đồ/pivot có thể mất khi lưu — có cảnh báo |
| PPT-01..04 | Có, cần kiểm thử | Vá XML tại chỗ; slide không sửa giữ nguyên byte và ID. Nhóm/SmartArt chỉ hiển thị khung giữ chỗ và được giữ nguyên; bảng sửa được (xem PPT-06) |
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

## Lỗi phát hiện khi chụp ảnh tài liệu (02/12/2026)

- Font mono mặc định trên Linux (DejaVu Sans Mono) thiếu chữ Việt dựng sẵn → dấu lệch trong khung mã HTML/Markdown. Đã đóng gói JetBrains Mono (OFL, có tập ký tự tiếng Việt, dùng offline).
- Thanh trạng thái Excel hiển thị trung bình 9 chữ số thập phân → làm tròn 2 chữ số.
- Nhập CSV giữ độ rộng cột mặc định làm cắt chữ → tự giãn cột theo nội dung.
- Xem trước khi in trong hộp thoại Xuất hiện trang A4 nguyên cỡ trong khung hẹp → thu nhỏ vừa khung.
- Thêm lớp bắt lỗi gốc: lỗi giao diện không còn để lại cửa sổ trống.

## Bản 0.2.0 — tính năng nâng cao P1 (02/12/2026)

Tất cả mục dưới đây ở trạng thái **Có, cần kiểm thử** (đã có unit test và E2E trên Linux x64; chưa kiểm trên Windows/macOS, chưa kiểm với dữ liệu thật của người dùng).

| ID | Nội dung | Bằng chứng |
| --- | --- | --- |
| CORE-12 | Bảng lệnh (Alt+Q, Ctrl+Shift+P), lịch sử phiên bản (20 bản/tệp, 300 MB) | unit + E2E `editors.mjs` |
| VN-04 | Hồ sơ doanh nghiệp, điền mẫu DOCX/XLSX/PPTX 3 bước | unit (LibreOffice đọc lại) + E2E `p1.mjs` |
| VN-05 | TCVN3/VNI/VIQR/NFD → Unicode, nhận diện, chuyển DOCX/XLSX trên bản sao | unit (≥300 từ khứ hồi) + E2E |
| VN-06/07 | Đối soát Shopee/TikTok Shop, XLSX 4 sheet, slide báo cáo | unit (7 tình huống đặc tả) + E2E. **Adapter chỉ kiểm với tệp mẫu hư cấu** |
| VN-08 | Chính tả tiếng Việt theo cấu trúc âm tiết, gợi ý theo tần suất | unit; chưa có từ điển đầy đủ |
| DOC-07/08 | Nhận xét, theo dõi thay đổi, so sánh, mục lục, trộn thư | unit (LibreOffice đọc lại) + E2E |
| XLS-07/08/09 | Biểu đồ thật, định dạng có điều kiện, xác thực, công cụ dữ liệu, tên vùng, truy vết | unit (LibreOffice hiển thị biểu đồ) + E2E |
| PPT-05/06 | Theme, cỡ slide, nền, chuyển tiếp, ghi chú, người thuyết trình, biểu đồ, bảng, media | unit (LibreOffice/python-pptx) + E2E |
| PDF-05 | OCR tiếng Việt/Anh offline (tesseract.js đóng gói), PDF sang Word, **PDF tìm kiếm được** (lớp chữ vô hình theo từng từ, phông JetBrains Mono subset có ToUnicode) | unit + E2E nhận dạng đúng “CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM” trong app; `ocr-layer.test.ts` (xoay 0/90/180/270, CropBox lệch, `cm` chưa đóng, chữ ký, tesseract thật) và E2E `pdf-searchable.mjs` đọc lại bằng **pdftotext** (poppler) — chưa thử Acrobat/trình đọc trên Windows/macOS |
| PDF-06/07 | Biểu mẫu, chữ ký ảnh, che dữ liệu thật, PDF có mật khẩu | unit (chữ bị che không còn trong tệp) |
| MD-04, HTML-04 | KaTeX, Mermaid không CDN; tài nguyên/liên kết, đóng gói | unit + E2E |
| AG-04/05/06 | Trợ lý AI: Ollama/OpenAI-compatible/Anthropic, khóa mã hóa, duyệt diff | unit với phản hồi giả lập; **chưa gọi model thật** |

Lỗi phát hiện bởi E2E P1 và đã sửa: CSP chặn WebAssembly làm OCR không chạy trong app (thêm `'wasm-unsafe-eval'`, không mở `eval` cho JS); trang Công cụ hiển thị sai trạng thái “chưa khả dụng” cho tính năng đã có.

## Vòng rà soát P1 (02/12/2026)

Bốn agent rà mã P1 độc lập; các lỗi tái hiện được (~37) đã sửa kèm test hồi quy (`*review-fixes*`, `*regress-v2*`, `w2-regress`, `redact-leak`, `ocr-cancel`). Đã chạy lại: `npm run typecheck`, `npm run lint`, `npm test` (740/740), `npm run build:all`, `taki/smoke.mjs`, E2E `run.mjs`, `editors.mjs`, `p1.mjs` (đều đạt, headless Xvfb), và bản đóng gói AppImage khởi động không lỗi JS, CLI đi kèm chạy được.
- **Bảo mật:** che dữ liệu PDF từng để lại trang gốc qua widget/liên kết/chú thích (nay gỡ tham chiếu, xóa object mồ côi, dừng nếu còn sót; không chép tiêu đề/metadata); thoát khỏi `<style>` và lách bộ lọc CSS/Mermaid `themeCSS`; khóa API AI nay gắn với nhà cung cấp + máy chủ, bắt buộc `https` ngoài máy cục bộ, URL không được chứa thông tin đăng nhập.
- **Word:** xuất DOCX song song lẫn trạng thái; `$'`/`$&` trong tiêu đề mục lục hỏng tệp; xóa qua nhiều đoạn, ảnh, trường trộn khi theo dõi thay đổi; so sánh mất định dạng (nay theo từ, bảng theo ô); tên tệp trộn thư dành riêng của Windows; kiểm chính tả chạy đồng bộ (nay chia lát ≤8 ms, bộ đệm theo đoạn).
- **Excel/PowerPoint:** nhân bản slide/sheet dùng chung dữ liệu biểu đồ; công thức CF/DV và “Xóa trùng lặp” không dời; xác thực nhiều vùng chồng nhau; co giãn cỡ slide bỏ qua nhóm hình; biểu đồ mồ côi khi xóa slide; cache biểu đồ cũ.
- **Công cụ tiếng Việt:** đọc sai số tiền VND (`1.250` vs `12,5`); Unicode chỉ có dấu Latin-1 bị nhận nhầm là TCVN3; dấu VNI/VIQR tách run; khớp shop/đơn hủy có tiền; tệp XLSX điền mẫu giữ giá trị công thức cũ.
- **PDF/OCR:** kích thước trang che theo CropBox; chữ ký méo trên trang xoay; danh sách chọn nhiều; hủy OCR báo sai và rò worker. In PDF trực tiếp: nút In tắt kèm lý do (Cần bổ sung).

Giới hạn còn lại: sheet nhân bản chưa chép ảnh; so sánh không báo thay đổi chỉ về định dạng; chuỗi TCVN3 rất ngắn có thể bị nhận là Unicode (chọn tay được); khi theo dõi thay đổi, Backspace đầu mục danh sách bị chặn.

## Bản 0.3.0 — P2 không cần máy chủ (02/12/2026)

Đặc tả riêng: `docs/P2_DAC_TA.md`; tài liệu cho IT: `docs/QUAN_TRI_TO_CHUC.md`. Cả bốn mục ở trạng thái **Có, cần kiểm thử**: unit test + E2E Electron headless trên Linux x64; **chưa** thử với OneDrive/Google Drive/Dropbox thật, chưa thử triển khai chính sách bằng GPO/Intune/MDM, chưa thử trên Windows/macOS.

| ID | Nội dung | Bằng chứng |
| --- | --- | --- |
| ORG-01 | Tệp chính sách hệ thống, “hỏng thì đóng”; áp ở Main cho AI, cài đặt ép buộc, tắt năng lực, đăng ký MCP, hồ sơ tổ chức; Cài đặt → Tổ chức; `taki-office policy check/show` | unit + smoke CLI + E2E `p2-org.mjs` (có chính sách, chính sách hỏng) |
| TPL-01 | Danh mục mẫu ký Ed25519 trên web tĩnh; kiểm chữ ký → SHA-256 → zip-gate → không macro; cài/cập nhật/gỡ; bản đệm khi mất mạng; `scripts/catalog.mjs` | unit (sửa byte, sai khóa, chuyển hướng sang http, zip bomb, vbaProject…) + E2E `p2-templates.mjs` qua máy chủ loopback |
| SYNC-01 | Đồng bộ hồ sơ, ánh xạ đối soát, danh sách danh mục, 4 cài đặt qua thư mục dùng chung; xung đột giữ cả hai bản | unit (2 thiết bị giả lập, lệch đồng hồ, xóa vs sửa, tệp tải dở) + E2E `p2-sync.mjs` (2 thư mục dữ liệu) |
| COLLAB-01 | Khóa sửa `.~taki-lock.*`, nhận khóa Office/LibreOffice, mở chỉ đọc/bản sao, “X đang sửa”, tên người lưu khi tệp đổi | unit + E2E `p2-collab.mjs` (2 phiên trên cùng tệp) |

Quyết định bảo mật khi tích hợp: khóa tin cậy của danh mục mẫu **không** được đồng bộ (kv `template-trust` chỉ trên máy); danh mục đến qua đồng bộ phải xác nhận dấu vân tay trên từng máy — tránh việc ai ghi được thư mục chung cài khóa giả cho mọi máy.

Giới hạn còn lại:
- Tải danh mục không qua proxy hệ thống.
- CLI/MCP chưa áp `features.disabled` và chưa dùng khóa cộng tác.
- Tắt năng lực theo chính sách chỉ phủ các nút đã liệt kê trong `docs/QUAN_TRI_TO_CHUC.md`.
- Chính sách chỉ đọc lúc khởi động.
- Từ điển chính tả riêng chưa được đồng bộ.
- Máy offline quá 90 ngày có thể làm mục đã xóa xuất hiện lại.
- Định dạng tệp chủ sở hữu của Office mới chỉ thử bằng dữ liệu mẫu tự tạo.
- Trong E2E, Ctrl+S được kích hoạt qua mục menu, không phải phím thật.

## Vòng rà soát P2 (02/12/2026)

Bốn agent rà mã P2 độc lập, mỗi lỗi đều tái hiện bằng test trước khi báo; ~30 lỗi đã sửa kèm test hồi quy (`org-review`, `catalog-review`, `sync-review`, `locks-review`, `ai-provider/redirect`). Đã chạy lại: typecheck, lint, `npm test` (896/896), `build:all`, smoke, 7 bộ E2E (`run`, `editors`, `p1`, `p2-org`, `p2-templates`, `p2-sync`, `p2-collab`) đều đạt; bản AppImage 0.3.0: fuses đúng, chính sách `/etc` gõ nhầm khóa bị đóng, AI bị chặn ở Main, CLI đi kèm chạy.
- **ORG-01:** đồng bộ ghi hồ sơ dù tổ chức khóa; gõ nhầm khóa con bị bỏ qua im lặng (nay `.strict()` → đóng mục đó); một mã năng lực sai làm mất cả danh sách tắt; tắt COLLAB-01 không có tác dụng; Windows đọc `%ProgramData%` do người dùng đặt (nay đường cố định ở bản đóng gói); biến môi trường đổi được thư mục ép buộc; tệp UTF-16 bị coi hỏng. Thêm: AI không theo chuyển hướng (không lộ khóa), Electron fuses (tắt NODE_OPTIONS, `--inspect`, chỉ nạp từ asar; RunAsNode giữ cho CLI/MCP — rủi ro còn lại ghi trong `docs/QUAN_TRI_TO_CHUC.md`).
- **TPL-01:** danh mục lạ hiện “tin cậy” khi chính sách có khóa; lỗi băm khi dùng mẫu đang cập nhật; mỗi ảnh xem trước tải lại danh mục; `.sig` sai với URL có query; script tạo id trùng/URL chưa mã hóa; mẫu đã cài không gỡ được khi danh mục mất; 404 vẫn dùng bản đệm. Gia cố: tham chiếu từ danh mục https phải https, chặn IP nội bộ/loopback, cảnh báo khóa đổi, kiểm kích thước điểm ảnh xem trước.
- **SYNC-01:** tệp tải dở bị ghi đè bằng bản cũ (mất sửa); mục đã xóa sống lại khi đồng hồ máy xóa chậm; sửa trong lúc đồng bộ bị ghi đè; mất ghi kv đồng thời; máy đồng bộ sau luôn thắng xung đột; hồ sơ mặc định bị đặt lại; `seq` cực lớn. Thêm: mã máy riêng tệp, phát hiện thư mục bị thay (`folderId`), danh mục mẫu đồng bộ theo từng URL, kiểm dữ liệu hồ sơ kéo về.
- **COLLAB-01:** khóa sống lại sau khi đóng tài liệu; Lưu thành ghi đè tệp người khác đang khóa; heartbeat tương lai khóa vĩnh viễn và đồng hồ chậm làm khóa sống bị chiếm (nay xét theo mtime của tệp khóa); hai máy cùng giành khóa; tên khóa chứa ký tự điều khiển/đảo chiều; tên LibreOffice có dấu phẩy; “Tìm vị trí” và khôi phục bỏ qua khóa.

Giới hạn còn lại: chưa chống DNS rebinding cho kho mẫu; máy offline quá 90 ngày vẫn có thể làm mục đã xóa sống lại; RunAsNode còn bật; khóa với tên tệp quá dài bị bỏ qua không báo; “Tìm vị trí” hỏi bằng hộp thoại hệ thống.

## Nhập định dạng cũ/ODF/có macro — CORE-13 (02/12/2026)

**Có, cần kiểm thử.** Mở DOC/DOT, XLS/XLT, PPT/POT/PPS, ODT/ODS/ODP (+ mẫu OTT/OTS/OTP), DOCM/XLSM/PPTM thành bản sao OOXML chưa đặt tên; tệp gốc chỉ được đọc (`packages/legacy-import`, chạy trong worker của Main, giới hạn 2 GB heap/120 giây).
- Bộ chuyển có sẵn, **không thêm thư viện mới**: bộ đọc CFB/OLE2 riêng (kiểm biên, chống vòng lặp FAT), Word 97 (bảng mảnh + PAPX để dựng hàng bảng), BIFF8 (SST/CONTINUE, RK/MULRK, định dạng số, ô gộp, công thức RPN → A1 kể cả SHRFMLA), PPT (CurrentUser → UserEdit → PersistDirectory → SlideListWithText, ghi chú), ODF qua zip-gate + fast-xml-parser (từ chối DOCTYPE/ENTITY); ghi OOXML bằng `docx`, `exceljs`, `pptxgenjs` có sẵn. Không dùng `xlsx@0.18.5` (lỗi bảo mật đã biết).
- Mức chuyển: ODT/ODS/ODP/XLS giữ cấu trúc; **DOC/PPT chỉ chữ**; DOCM/XLSM/PPTM gỡ macro (XLM 4.0 bị từ chối). RTF/Excel 95 chỉ qua LibreOffice.
- Tùy chọn LibreOffice trên máy (không bắt buộc): chép tệp vào thư mục tạm, hồ sơ LibreOffice tạm, giới hạn thời gian, kiểm đầu ra bằng sniff.
- Bằng chứng: `packages/legacy-import/test` (23 test: nhận diện theo nội dung, mật khẩu DOC/XLS/ODF, zip bomb ODF, DOCTYPE, lặp hàng khổng lồ, tệp cắt ngắn và 75 tệp đảo byte ngẫu nhiên, công thức OpenFormula), `apps/shell/test/legacy.test.ts` (LibreOffice nếu có), `packages/agent-core/test/convert-legacy.test.ts` (CLI convert, không ghi đè), E2E `tests/e2e/legacy-import.mjs` (6 định dạng mở trong đúng trình, dải thông báo, Lưu tạo tệp mới, tệp gốc không đổi theo SHA-256, chuyển lại bằng LibreOffice). Đầu ra mở lại được bằng LibreOffice.
- Giới hạn: fixture được tạo bằng LibreOffice, **chưa thử với tệp do Microsoft Office 97–2003 tạo ra**; DOC/PPT mất định dạng khi không có LibreOffice; ô bảng DOC nhiều đoạn có thể bị tách; biểu đồ/hình/định dạng có điều kiện XLS/ODS không chuyển; phông thiếu dò bằng đo chữ trên canvas (có thể sót); không thêm liên kết tệp (Open With) cho đuôi cũ trong bộ cài.

## Lưu đè giữ định dạng DOCX + DOC-05 (02/12/2026)

- **Cách làm:** trước khi đưa document.xml cho mammoth, mỗi đoạn được gắn bookmark mang mã khối; HTML trong trình soạn giữ `data-tk-id`/`data-tk-table`; ảnh HTML từng khối chụp ngay sau khi mở. Khi lưu, `exportDocx` đánh dấu khối và `mergeIntoSource` dựng document.xml mới trong gói gốc (`packages/docx-engine/src/fidelity.ts`). Quan hệ ảnh/liên kết, đánh số, style, nhận xét của phần sinh ra được ánh xạ vào gói gốc; thuộc tính có tiền tố không khai báo (w14/w15) bị bỏ khi chép sang gói LibreOffice.
- **Bằng chứng:** `packages/docx-engine/test/fidelity.test.ts` (12: mở-lưu không sửa giữ mọi khối/sectPr/styles/numbering/footnotes; sửa một chữ giữ rPr/pPr; tách đoạn thừa hưởng pPr; xóa đoạn mang ngắt section vẫn giữ section; thêm danh sách/ảnh; bảng cùng/khác cấu trúc; nhận xét + thay đổi theo dõi; đổi lề; căn lề; tệp do LibreOffice lưu; LibreOffice dựng PDF có phông Times và số trang), `apps/docs/test/fidelity-editor.test.ts` (qua Tiptap thật), `headerfooter.test.ts` (5, LibreOffice hiện "Trang 1/N", trang đầu riêng, chẵn/lẻ), `apps/docs/test/header-footer-ui.test.ts` (hộp thoại), E2E `tests/e2e/docx-hf.mjs` (16 kiểm tra trong app: mở tệp có header/footer, sửa chữ + header, lưu đè: 70 đoạn không sửa y nguyên XML, đoạn sửa giữ màu đỏ/Times 13/giãn dòng; PDF xuất có đầu trang và "Trang X/N" mỗi trang; tài liệu mới với trang đầu riêng).
- **Giới hạn:** chưa thử với tệp do Microsoft Word thật tạo (chỉ docx-lib + biến thể kiểu Word và tệp LibreOffice lưu); trình soạn hiển thị phông/cỡ/màu gốc giản lược (chỉ căn lề trực tiếp được hiển thị); thiết lập trang trong trình soạn chỉ đổi section cuối; ~~In trực tiếp không in đầu/chân trang~~ (đã có — xem “Đầu/chân trang theo section khi xuất PDF và in”); tên tệp/kiểu theo ngôn ngữ (styleId bản địa hóa) được ánh xạ theo tên style khi thiếu.

### Rà soát độc lập lưu đè DOCX + DOC-05 (02/12/2026)

Đã sửa, mỗi mục có test hồi quy (`packages/docx-engine/test/fidelity-review.test.ts`, `headerfooter-review.test.ts`, `apps/docs/test/fidelity-review-editor.test.ts`, bước mới trong E2E `docx-hf.mjs`):
- **Nghiêm trọng:** `<w:p/>` tự đóng (ô gộp dọc, ô trống) bị ghép thành `<w:p/></w:p>` → LibreOffice không mở được. Nay chuẩn hóa thẻ tự đóng ở mọi chỗ ghép; mọi phần XML được kiểm tra hợp lệ trước khi lưu — lỗi thì từ chối lưu, không ghi tệp hỏng.
- rId trùng sau nhiều vòng mở/lưu (cấp mã theo tập mã đã có); không thêm comments.xml rỗng; nhận xét gắn trong header/footer/chú thích được giữ; ảnh trùng nội dung dùng lại tệp media, ảnh bị xóa không để lại quan hệ/tệp mồ côi.
- Dời đoạn lên trên qua ngắt section từng nhân đôi ngắt section (nay tính trước khối nào còn dùng); dán bản sao đoạn mang ngắt section từng "cướp" ngắt section (trình soạn bỏ mã khối khi dán, trừ kéo-thả di chuyển; bộ ghép ưu tiên bản ở đúng vị trí cũ); tách đoạn: ngắt section thuộc nửa sau; xóa hết nội dung không để lại đoạn ngắt section trống.
- Đổi loại/cấp danh sách, bật/tắt trích dẫn từng bị bỏ qua (nay ảnh khối gồm ngữ cảnh danh sách/trích dẫn).
- Hộp văn bản: chữ trong hộp hiện khối chỉ đọc; sửa đoạn chứa hộp/biểu đồ/OLE giữ đối tượng; bookmark và phạm vi nhận xét lạ của đoạn đã sửa được đặt lại theo vị trí ký tự; bảng lồng có mã riêng, giữ định dạng; khối mã (style Code) giữ style khi sửa.
- Đầu/chân trang: ngắt dòng/gạch nối không ngắt khứ hồi; ptab, ký hiệu, liên kết, chữ xóa theo dõi, nhiều kiểu chữ trong một đoạn → chỉ đọc; hộp thoại sửa từng đoạn với định dạng riêng; phần dùng chung giữa section → tạo bản riêng; bỏ ký tự điều khiển; tạo settings.xml khi bật chẵn/lẻ trên gói thiếu nó.
- Esc trong lúc gõ bộ gõ (IME) không đóng hộp thoại; xuất PDF chỉ dựng lại trang đầu/trang chẵn cần mẫu riêng (pageRanges).

Còn lại: ~~PDF nhiều section dùng đầu/chân trang của section 1; In trực tiếp không in đầu/chân trang~~ (đã sửa, xem mục cuối); trường tự động khác PAGE/NUMPAGES/TOC và công thức trong đoạn bị sửa vẫn mất; chưa thử với tệp do Microsoft Word thật tạo.

### Rà soát + fuzz CORE-13 (02/12/2026)

Rà soát độc lập + fuzz (≈9.000 tệp đột biến) tìm ra 15 lỗi; đã sửa, mỗi lỗi có test hồi quy sinh đầu vào nhỏ lúc chạy (`packages/legacy-import/test/review.test.ts`, `build.ts`).
- **Bộ nhớ/thời gian:**
  - Vùng gộp khổng lồ: kẹp theo giới hạn Excel, ngân sách 250.000 ô; ODS ô có nội dung lặp hàng triệu lần: ngân sách 200.000 ô lặp.
  - DOC: PAPX tra nhị phân, bỏ trang FKP trùng; trường lồng có bộ đếm + giới hạn độ sâu.
  - PPT: nhớ container theo offset, giới hạn 4 triệu ký tự.
  - ODF: giải nén ảnh một lần theo href, ngân sách ảnh 100 MB; giới hạn giải nén ODF 256 MB; phân loại chỉ đọc mimetype/manifest; chỉ mục kiểu danh sách dựng một lần.
- **Cách ly:** CLI/MCP chạy chuyển đổi trong worker (heap 2 GB, 120 giây) — dùng chung `runIsolated` với ứng dụng.
- **Đầu ra hợp lệ:** một bộ làm sạch chung (ký tự XML cấm, U+FFFE/FFFF, surrogate lẻ, NaN) và tự kiểm mọi phần XML trước khi trả tệp. Fuzz lại sau khi sửa (6 định dạng × 1.500 tệp, seed 7): **0 đầu ra hỏng, 0 lỗi lọt ra ngoài TakiError**, 0 quá hạn sau khi chỉnh ngân sách.
- **Bảo mật công thức:** ODS chỉ giữ công thức dùng hàm trong danh sách cho phép, không có DDE `|`; WEBSERVICE/HYPERLINK/DDE/INFO… bị bỏ, giữ giá trị và báo số lượng. Tên sheet bị đổi (quá 31 ký tự, trùng, ký tự cấm) được viết lại trong công thức.
- **Gỡ macro:** DOTM/XLTM/POTM thành tài liệu thường; bỏ `vbaProject.bin.rels`, customUI, phím tắt/thanh công cụ gắn macro, liên kết **mẫu đính kèm bên ngoài** (chống tải mẫu từ xa).
- **LibreOffice:** chạy trong nhóm tiến trình riêng, quá hạn thì giết cả cây (Windows: `taskkill /T /F`) và chờ thoát hẳn mới xóa thư mục tạm (0700). Hồ sơ tạm đặt proxy chết không có ngoại lệ, chặn liên kết từ tài liệu không tin cậy, tắt kiểm tra cập nhật — thử với ảnh từ xa trong ODT, RTF/HTML, ODS WEBSERVICE/nguồn bảng: 0 yêu cầu mạng.
- **Khác:** XLS có biểu đồ nhúng không còn cắt ngắn sheet; mọi sheet ẩn thì hiện sheet đầu; ô gộp ODT kẹp theo số cột thật (lưới bảng khớp); mã hóa ODF nhận ra với mọi tiền tố namespace; XLS được mã hóa/"chống sửa" báo cụ thể và thử LibreOffice nếu có; Word 6/95, `.doc` thực chất là HTML → LibreOffice hoặc báo rõ; `.doc` thực chất là DOCX mở thẳng; ngày ODS trước 1900 giữ dạng chữ, trước 01/03/1900 đúng sê-ri Excel, thời lượng âm.
- Còn lại: chưa giải mã RC4 (XLS "VelvetSweatshop") trong bộ có sẵn; chặn mạng của LibreOffice dựa vào cấu hình của chính LibreOffice, không phải tường lửa.

## Bản 0.4.0 — giữ định dạng DOCX, đầu/chân trang, mở tệp cũ, PDF tìm kiếm được (02/12/2026)

Ba nhánh làm song song; mỗi nhánh được một agent rà mã độc lập (tái hiện lỗi bằng test, fuzz 15.000 tệp hỏng cho bộ đọc tệp cũ) rồi sửa: Word 12 lỗi (có lỗi làm hỏng tệp khi sửa bảng có ô gộp dọc), tệp cũ 15 lỗi (có lỗi tràn bộ nhớ từ tệp 2 KB, CLI/MCP chưa cách ly, công thức ODS thành DDE), PDF 4 lỗi (ligature làm chép sai `http://`, lỗi trang > 11.000 từ). Đã chạy: typecheck, lint, `npm test` 1005/1005, `build:all`, smoke, 10 bộ E2E (`run`, `editors`, `p1`, `p2-org`, `p2-templates`, `p2-collab`, `docx-hf`, `legacy-import`, `pdf-searchable` đạt; `p2-sync` chập chờn — xem dưới).

| ID | Nội dung | Trạng thái |
| --- | --- | --- |
| DOC-05 | Đầu/chân trang theo section (mặc định, trang đầu, chẵn/lẻ), số trang “Trang 1/N”, PDF xuất có đầu/chân trang | Có, cần kiểm thử |
| DOC (lưu đè) | Đoạn/bảng không sửa chép nguyên văn; đoạn sửa giữ pPr/rPr gốc; kiểm XML trước khi ghi | Có, cần kiểm thử — chưa thử tệp do Word thật tạo |
| CORE-13 | DOC/XLS/PPT, ODT/ODS/ODP, DOCM/XLSM/PPTM → bản sao OOXML; LibreOffice (nếu có) cho chất lượng cao hơn | Có, cần kiểm thử — DOC/PPT không có LibreOffice chỉ chuyển chữ |
| PDF-05 | PDF tìm kiếm được sau OCR (lớp chữ ẩn, phông nhúng có ToUnicode) | Có, cần kiểm thử — kiểm bằng pdf.js/poppler |

`p2-sync` chập chờn khi chạy cổng cuối — đã xác định là lỗi của **kịch bản kiểm thử**: `page.waitForFunction(async …)` của Playwright không chờ Promise nên trả về ngay, máy B đọc hồ sơ trước khi lượt đồng bộ đầu xong. Ứng dụng không xóa trắng hồ sơ (mọi đường ghi đều nguyên tử và ghi bản đầy đủ). Kịch bản đã sửa (15/15 lần đạt) và có test tĩnh cấm mẫu này trong `tests/e2e`.

Giới hạn còn lại: ~~PDF nhiều section dùng đầu/chân trang của section 1; in trực tiếp chưa có đầu/chân trang~~ (đã sửa, xem mục cuối); sửa đoạn chứa trường đặc biệt/công thức làm mất đối tượng đó; ~~OCR chưa tự nhận hướng trang~~ (đã làm, xem “OCR tự nhận hướng trang, ảnh → PDF”); XLS khóa chống sửa (RC4) chưa giải mã; chặn mạng của LibreOffice dựa vào cấu hình của LibreOffice.

### Đầu/chân trang theo section khi xuất PDF và in (02/12/2026)

- PDF Word dựng **từng section riêng** (khổ/hướng/lề gốc của section; section cuối theo thiết lập trong trình soạn), rồi đầu/chân trang mỗi trang được dựng thành lớp phủ (Chromium, cửa sổ in cô lập) và ghép bằng pdf-lib. Trang đầu riêng, chẵn/lẻ, đánh số lại (`w:pgNumType w:start`), kiểu số (`decimal/lowerRoman/upperRoman/lowerLetter/upperLetter`), section bắt đầu trang chẵn/lẻ (chèn trang trắng). Cảnh báo “PDF dùng đầu/chân trang của section 1” đã bỏ.
- **In** (Ctrl+P): tài liệu có đầu/chân trang hoặc nhiều section → Main dựng đúng PDF trên, renderer dựng ảnh từng trang bằng pdf.js (200/150/110 dpi theo độ dài) và in qua cửa sổ in cô lập; khổ dọc/ngang theo từng trang (`@page` có tên). Tài liệu một section không đầu/chân trang vẫn in HTML (chữ vector).
- Sửa kèm: thiết lập trang của trình soạn lấy nhầm `pgSz/pgMar` của section **đầu** thay vì section cuối (biểu thức lười bắt từ `sectPr` đầu tiên).
- Bằng chứng: unit `packages/docx-engine/test/sections.test.ts`, `apps/shell/test/wordpdf.test.ts`, `apps/docs/test/pdf-sections.test.ts`; E2E `tests/e2e/docx-hf.mjs` mục 7–8 (tệp 2 section: A dọc có “Bìa A”/“Phần A”, B ngang “Phần B”; kiểm từng trang bằng pdftotext/pdfinfo, đối chiếu LibreOffice; bản in cùng số trang và khổ từng trang). Headless — chưa in ra máy in thật.
- Rà soát độc lập, đã sửa kèm test: (1) **nghiêm trọng** — In/xuất hỏng với tài liệu > ~7 trang hoặc có ảnh lớn vì HTML nạp qua URL `data:` (giới hạn ~2 MB): nay HTML phục vụ từ bộ nhớ qua giao thức riêng `taki-print:` trên **một** phiên in dùng chung (chặn mạng, không JS, mã tài liệu chỉ tồn tại lúc nạp), có giới hạn thời gian nạp/dựng và tổng dung lượng; (2) thiết lập trang của section cuối lấy nhầm `sectPr` cũ trong `w:sectPrChange`; (3) section liền mạch khác khổ/hướng bị gộp chung trang; (4) ngắt section trong mục danh sách không tách được (nay tách danh sách, danh sách số đánh số tiếp; một khối kết thúc nhiều section); (5) section rỗng bị bỏ (nay là một trang có đầu/chân trang, giữ đánh số lại) và section cuối khổ A5/Legal… bị ép A4/Letter khi người dùng chưa đổi thiết lập. Thêm: không gửi kèm HTML cả tài liệu khi đã có section; In có nút Hủy; đầu/chân trang có ảnh/bảng → cảnh báo “chỉ in phần chữ”. E2E thêm tài liệu 16 trang có ảnh ~3 MB (xuất và in đủ trang).
- Giới hạn: section “liền mạch” cùng khổ gộp vào section trước; bản in là ảnh (không phải chữ vector); đầu/chân trang có ảnh/bảng chỉ in phần chữ; trình soạn (khung trang trên màn hình) vẫn đánh số liên tục, chưa hiện khổ ngang của section giữa.

### Rà soát lượt 2 — Word (sau 0.5.0)

Agent rà soát độc lập (tệp mẫu nhiều tính năng, LibreOffice, Electron thật) xác nhận 9 lỗi; đã sửa kèm test hồi quy:
- **Nghiêm trọng — lưu lần 2 mất định dạng cả tài liệu:** sau khi Lưu, shell thay đối tượng `doc` → trình Word nhập lại tệp với tiền tố mã khối mới, ảnh chụp khối và HTML trong trình soạn vẫn mang tiền tố cũ → lần lưu sau dựng lại cả tài liệu từ HTML (mất phông, cỡ, giãn dòng, viền bảng, một ngắt section…). Nay chỉ nạp lại khi `docId`/nội dung đổi.
- Bảng có ô gộp sau khi thêm/xóa hàng cột, gộp/tách: lưới cột theo tổng gridSpan, ô còn lại giữ tcPr gốc (nền, viền), độ rộng bảng giữ.
- Tăng/giảm cấp mục danh sách có sẵn: giữ numId gốc, chỉ đổi ilvl (không tạo danh sách mới bắt đầu lại từ 1); không thêm định nghĩa đánh số thừa.
- Sửa chữ trong điều khiển nội dung (w:sdt) cấp thân: bọc lại trong sdtPr/sdtContent gốc.
- Chỉ đổi lề trên A5/Legal/khổ riêng: giữ pgSz gốc (DOCX và PDF); chỉ đổi hướng: giữ kích thước, đổi chiều.
- Xóa vắt qua ngắt section: PDF tách section đúng như tệp DOCX lưu ra.
- PDF/In: in nội dung chú thích cuối trang (cuối section) và cuối tài liệu; danh sách số theo numFmt/lvlText của numbering.xml (1. / a) / i.); số chú thích cuối tài liệu i, ii… theo endnotePr.
- Hơn 500 section (trộn thư): gộp section tương thích khi dựng PDF (giữ ngắt trang), giới hạn IPC 2000.
- Dán bản sao đoạn có nhận xét/chú thích: mỗi nhận xét/chú thích chỉ một tham chiếu (giữ lần đầu).
- Kèm theo: quét khối theo dấu nháy (thuộc tính có ">"); ngắt section trong w:sdt/w:customXml cấp thân; hộp thoại đầu/chân trang xóa đoạn 1 không làm định dạng gốc trượt sang đoạn khác, cỡ chữ hiện đúng (thêm 16–24 pt); đầu/chân trang cao hơn lề → đẩy thân xuống; partHtml theo cỡ chữ/khoảng cách đoạn gốc; liên kết sửa lại dùng lại quan hệ sẵn có, gỡ quan hệ liên kết thừa.
- Bằng chứng: `apps/docs/test/fidelity-review2.test.ts` (trình soạn thật + `packages/docx-engine/test/fixtures/review-hand.docx`), `packages/docx-engine/test/{fidelity-review2,printinfo}.test.ts`, `apps/docs/test/{pdf-sections,header-footer-ui}.test.ts`; E2E `tests/e2e/docx-hf.mjs` mục 4b (sửa → lưu → sửa → lưu: 69/70 đoạn không sửa giữ nguyên byte). Tệp kết quả các kịch bản (bảng gộp, thụt cấp, sdt, lưu 2 lần, xóa vắt section) mở được bằng LibreOffice; danh sách thụt cấp hiện “b) Mục hai”.
- Giới hạn còn lại: chú thích cuối trang in ở cuối section (không ở chân từng trang); chiều cao đầu/chân trang khi in là ước tính; odd/even page theo số trang hiển thị (như Word). Chưa thử với tệp do Microsoft Word thật tạo.

### OCR tự nhận hướng trang, ảnh → PDF (02/12/2026)

- **Tự nhận hướng trang (PDF-05):** bản build không có dữ liệu OSD của tesseract (chỉ lõi LSTM), nên khi kết quả 0° kém (độ tin cậy TB < 70 hoặc < 60% từ tin cậy), ứng dụng nhận dạng ảnh thu nhỏ (×0,6) ở 0/90/270/180°, chấm điểm = số chữ cái trong từ ≥ 2 chữ có độ tin cậy ≥ 60 (nhân tỉ lệ tin cậy), chỉ xoay khi hướng mới ≥ 1,5 lần và ≥ 20 điểm; dừng sớm khi một hướng vượt trội. Ma trận ảnh-đã-xoay → ảnh gốc ghép với nghịch đảo viewport pdf.js nên lớp chữ khớp trang như đang hiển thị; tùy chọn “Tự xoay trang theo chữ” cộng góc vào /Rotate của bản sao.
- **Ảnh → PDF:** PNG/JPEG đặt nguyên dữ liệu ảnh bằng pdf-lib (hướng EXIF 1–8 bằng ma trận `cm`, khổ theo DPI pHYs/JFIF/EXIF, không DPI → 96 dpi thu vào A4); WebP/GIF/BMP (và PNG/JPEG pdf-lib không đọc được) giải mã bằng Chromium trong cửa sổ ẩn sandbox, phiên riêng, chặn mạng, hết hạn 30 giây. Kích thước đọc từ phần đầu tệp và chặn > 100 triệu điểm ảnh **trước** khi giải mã; tối đa 200 ảnh. TIFF báo chưa hỗ trợ. Nhiều ảnh mở cùng lúc → một PDF. Tệp ảnh gốc chỉ được đọc.
- Sửa kèm: lưu PDF tìm kiếm được bỏ sót trang chưa từng cuộn tới (danh sách “trang không có lớp chữ” chỉ có các trang đã dựng) — nay kiểm lớp chữ trực tiếp từng trang.
- Bằng chứng: unit `packages/pdf-ops/test/images-orient.test.ts` (8 test: nhận dạng ảnh/DPI/EXIF, bom điểm ảnh, ma trận 8 hướng EXIF, poppler dựng đúng hướng; tesseract thật trên ảnh xoay 90/180/270 chọn đúng hướng; lớp chữ trang nằm ngang được pdftotext đọc và đúng vị trí theo `-bbox`). E2E `tests/e2e/ocr-image.mjs`: 4 ảnh (PNG, PNG nằm ngang, WebP, JPEG EXIF 6) → một PDF 4 trang → OCR tự xoay → PDF tìm kiếm được, cả 4 trang pdftotext đọc ra tiêu đề tiếng Việt, trang nằm ngang đặt /Rotate 270; TIFF bị từ chối có lý do; ảnh gốc không đổi. Headless Linux.
- Giới hạn: trang rất ít chữ/toàn hình có thể không được xoay; chưa nắn nghiêng nhỏ (deskew); dò hướng tốn thêm tối đa 4 lượt nhận dạng ảnh thu nhỏ cho mỗi trang kết quả kém; TIFF chưa hỗ trợ; danh sách phạm vi “Trang không có lớp chữ” vẫn chỉ biết các trang đã hiển thị.

## PowerPoint — sửa ô bảng (PPT-06)

**Có, cần kiểm thử.** Bảng có sẵn và bảng mới sửa được trong trình chiếu: gõ chữ trong ô (an toàn với IME), Tab/Shift+Tab/mũi tên giữa các ô, chọn vùng ô, chèn/xóa hàng cột, gộp/tách ô (gridSpan/rowSpan/hMerge/vMerge), nền ô, viền, căn ngang/dọc, đậm/nghiêng/cỡ/màu theo run, kéo đổi độ rộng cột/chiều cao hàng, hoàn tác/làm lại.

- **Lưu không mất dữ liệu:** `a:tbl` được vá tại chỗ (`packages/pptx-engine/src/save.ts` · `patchTable`). Ô/hàng/cột gốc mang khóa (`r{i}c{j}`, `r{i}`, `c{j}`); ô không đổi dùng lại nguyên node XML (kể cả `extLst` lạ), `tblPr` (kiểu bảng) không bị đụng. Màu do kiểu bảng chỉ để hiển thị (`styleFill`/`styleColor`), không bị ghi thành định dạng trực tiếp.
- **Bằng chứng:** `packages/pptx-engine/test/table.test.ts` (16 test: thao tác mô hình, ô không sửa giữ nguyên từng byte, extLst lạ còn sau khi sửa ô, nền/viền/neo/run đọc lại đúng, thứ tự con của `tcPr` đúng lược đồ, gộp/tách/thêm/xóa hàng cột đọc lại bằng **python-pptx** và **LibreOffice**, bảng mới, ký tự đặc biệt); `apps/slides/test/table-ui.test.ts` (8 test happy-dom: chọn ô, Shift+nhấp, nhấp đúp sửa, Tab ghi ô và sang ô kế, Esc, không ghi khi không đổi, isComposing, Tab ở ô cuối thêm hàng, hiển thị ô gộp); E2E `tests/e2e/ppt-table.mjs` (24 kiểm tra trên ứng dụng thật, headless Xvfb: mở tệp có bảng → sửa ô, Tab, gộp ô + hoàn tác/làm lại, chèn hàng, tô nền → lưu đè → python-pptx/LibreOffice đọc đúng, ô không sửa giữ nguyên XML; chèn bảng mới 2×3 → lưu → đọc lại).
- **Rà soát độc lập (sửa kèm test hồi quy `packages/pptx-engine/test/table-review.test.ts`, `table-ui.test.ts`, E2E):** bảng trong `mc:AlternateContent` từng hiện như sửa được nhưng sửa bị bỏ khi lưu → nay chỉ xem kèm cảnh báo, di chuyển/co giãn ghi mọi nhánh; mở rồi đóng ô tiêu đề đậm theo kiểu bảng từng ghi `b="1"` và đánh dấu thay đổi; lệnh không đổi gì (căn trái ô mặc định) từng tạo bước hoàn tác; kéo bảng màu tạo nhiều bước hoàn tác (nay gộp một bước); xóa hàng/cột chứa ô neo gộp làm mất định dạng ô neo (nay ô kế thừa dùng lại XML ô neo); chữ ẩn trong ô bị che mất khi tách/gộp; `hMerge/vMerge="true"` không được nhận; màu kiểu bảng không tính lại theo vị trí sau khi chèn/xóa hàng; rời ô sang điều khiển khác bị kéo tiêu điểm về slide; Tab ở ô cuối (chế độ chọn ô) bẫy bàn phím. Bộ kiểm cấu trúc `test/validate-table.py` (lxml + python-pptx) chạy trong test.
- **Giới hạn:** bảng trong `mc:AlternateContent` chỉ xem; chưa đổi kiểu bảng (Table Style) và chưa có đường chéo ô; chưa sao chép/dán vùng ô; màu kiểu bảng gốc hiển thị gần đúng (chỉ mô phỏng Medium Style 2); chiều cao hàng tự giãn theo chữ khi hiển thị nhưng giá trị `h` trong tệp chỉ đổi khi người dùng kéo; khung bảng (`p:xfrm`) có thể lệch tổng độ rộng cột ở tệp gốc. Chưa thử với tệp do PowerPoint thật tạo.

## XLS-10 · PivotTable (02/12/2026)

**Có, cần kiểm thử.** Tạo/sửa/xóa/làm mới PivotTable (Hàng, Cột, Giá trị Tổng/Đếm/Trung bình/Nhỏ nhất/Lớn nhất, Bộ lọc một hoặc nhiều mục, tổng phụ, tổng cộng, sắp theo nhãn/giá trị, nhóm ngày theo năm/quý/tháng, tự làm mới). Lưu thành phần OOXML thật (pivotCacheDefinition + pivotCacheRecords + pivotTable, `refreshOnLoad`) kèm giá trị trong ô; PivotTable có sẵn trong tệp được đọc thành định nghĩa sửa được hoặc giữ nguyên văn (chỉ xem) khi dùng tính năng chưa hỗ trợ. Trước đây PivotTable trong tệp **bị mất** khi lưu.

Bằng chứng: `packages/xlsx-gateway/test/pivot.test.ts` (12 test: tổng hợp có tiếng Việt/hoa thường/ô trống/chữ dạng số/ngày, XML hợp lệ + quan hệ + content type, **LibreOffice nhận PivotTable và tự tính lại ra cùng số ở 8 bố cục**, đọc lại tệp của chính mình và tệp do LibreOffice ghi, chèn/xóa hàng và đổi tên sheet, nguồn bị xóa); E2E `tests/e2e/pivot.mjs` (13 kiểm tra trên app thật: tạo qua Chèn → PivotTable, lưu, ExcelJS + LibreOffice đọc lại, chặn sửa ô, làm mới sau khi sửa nguồn, hoàn tác, mở lại và sửa).

Rà soát độc lập (13 lỗi + mục nghi ngờ) đã sửa kèm `test/pivot-review.test.ts` (14 test): chỉ số trường khi chèn/xóa cột nguồn; 100.000 dòng từ 69 s xuống ~0,5 s (tính) + ~0,2 s (XML); tệp ghi đúng lần vẽ gần nhất (không tính lại lúc lưu nên không đè ô người dùng); thoát xuống dòng/tab và loại ký tự điều khiển trong thuộc tính; tên trường giữ nguyên văn, tên trùng không đụng nhau; bộ lọc theo kiểu Excel (danh sách mục ẩn, mục chọn riêng không còn → Tất cả, chặn ẩn mọi mục), bộ lọc trên trường nhóm ngày; PivotTable từ tệp có `<filters>` → chỉ xem, dạng gọn/định dạng riêng → giữ nguyên văn khi Làm mới; worksheetSource khớp số bản ghi; sortType cho trường nhóm; Làm mới không đổi gì thì không tạo bước hoàn tác; `longText`; chặn đặt PivotTable lên vùng nguồn và chèn/xóa hàng cột cắt ngang PivotTable; Đếm nhóm toàn ô trống → trống; tổng gần 0 → 0; khóa mục chuẩn hóa NFC.

Giới hạn: chưa mở bằng Microsoft Excel thật (bố cục rowItems/colItems theo đặc tả, Excel làm mới khi mở); tệp hệ ngày 1904: nhóm ngày đúng (ExcelJS đổi ngày), nhưng Tổng/Trung bình trên cột ngày tính theo số sê-ri hệ 1900; chưa có trường tính toán, % tổng, lọc nhãn trên Hàng/Cột, nhóm số/ngày-giờ; trường Giá trị luôn ở Cột; nhân bản trang tính không chép PivotTable; PivotTable từ tệp bị chèn/xóa hàng ở sheet chứa được dời vùng nhưng không tự làm mới.

#### Rà soát độc lập ảnh → PDF và tự nhận hướng (02/12/2026)

Rà soát tái hiện được 9 lỗi; đã sửa kèm test hồi quy:
- **Cao:** PNG động (APNG) làm Main treo/ngốn hàng GB (pdf-lib giải mã mọi khung, không kiểm fcTL). Nay: nhận ra `acTL`, kiểm khung fcTL nằm trong IHDR, ảnh động → Chromium giải mã khung đầu; **mọi việc đọc/kiểm/đặt ảnh chạy trong worker_threads** (`image-worker.cjs`, heap 2 GB, quá 90 giây/ảnh thì dừng cứng) — E2E: APNG 3000×3000×26 khung mở trong ~1,2 giây, IPC của Main trễ tối đa 4 ms.
- Đặt ảnh hai lần và giữ mọi ảnh đã giải mã tới lúc lưu → đặt đúng một lần, đọc từng tệp một; ngân sách mỗi lần mở: 600 triệu điểm ảnh, 1 GB đọc.
- Tự nhận hướng xoay nhầm trang bảng số đứng thẳng → điểm tính cả chữ số; điểm 0° lấy từ lần nhận dạng đầy đủ; 0° gần như trống thì hướng khác phải ≥ 40 điểm (test tesseract thật với bảng số 6 × 44).
- Ảnh điện thoại 72/96 dpi thành trang hàng mét và ảnh OCR 94 triệu điểm ảnh → ảnh lớn ghi 72/96 dpi coi như không DPI (vừa A4); trang ≤ 14.400 pt; ảnh OCR ≤ ~40 triệu điểm ảnh.
- Phân loại JPEG có đoạn XMP/ICC lớn báo hỏng → đi qua từng đoạn tới SOF (giữ JFIF/EXIF).
- GIF có khung lớn hơn màn hình logic lọt giới hạn → lấy kích thước lớn nhất của mọi khung, kiểm trước khi giải mã.
- JPEG nhiều SOF (pdf-lib và trình đọc PDF lấy khác nhau) → từ chối; SOF số học/lossless/12-bit → Chromium giải mã.
- BMP đầu OS/2 12 byte đọc sai kích thước; thông báo số trang đã xoay lấy từ kết quả thật (`rotatedPages`).
- Nghi ngờ đã xử lý: một phiên giải mã dùng chung khóa chặt (chặn mạng, từ chối mọi quyền); PNG giải mã trả về theo khúc nhị phân (không dựng chuỗi base64 khổng lồ), báo “quá lớn” đúng; giữ DPI gốc khi ảnh được thu nhỏ lúc giải mã.
- Bằng chứng: `packages/pdf-ops/test/images-orient.test.ts` (13 test), `apps/shell/test/image-job.test.ts`, E2E `tests/e2e/ocr-image.mjs` (thêm APNG và GIF độc hại, đo độ trễ IPC của Main). Headless Linux.

## Bản 0.5.0 — đầu/chân trang theo section khi xuất PDF và In, OCR tự nhận hướng và mở ảnh, PivotTable, sửa ô bảng PowerPoint (02/12/2026)

Bốn nhánh làm song song, mỗi nhánh được một agent rà mã độc lập (tái hiện lỗi bằng test) rồi sửa: đầu/chân trang theo section 5 lỗi (nghiêm trọng: In thất bại với tài liệu > ~7 trang vì URL `data:` > 2 MB), OCR/ảnh 9 lỗi (APNG 37 KB làm treo tiến trình chính > 10 s — giải mã ảnh nay chạy trong worker), PivotTable 13 lỗi (chèn cột trong nguồn làm lệch trường; 100.000 dòng mất 69 s → ~0,5 s), bảng PowerPoint 5 lỗi (bảng trong `mc:AlternateContent` mất thay đổi khi lưu → nay chỉ xem). Lỗi chập chờn của `p2-sync` là do kịch bản kiểm thử (`waitForFunction(async…)`), không phải ứng dụng; có test tĩnh chặn mẫu này.

Đã chạy: typecheck, lint, `npm test` 1101/1101, `build:all`, smoke, 13 bộ E2E đều đạt (`run`, `editors`, `p1`, `p2-org`, `p2-templates`, `p2-sync`, `p2-collab`, `docx-hf`, `legacy-import`, `pdf-searchable`, `ocr-image`, `pivot`, `ppt-table`), headless trên Linux.

| ID | Nội dung | Trạng thái |
| --- | --- | --- |
| DOC-05 | PDF/In: mỗi section đúng khổ, hướng, lề, đầu/chân trang, đánh số; section liền mạch khác khổ sang trang mới; section rỗng giữ trang | Có, cần kiểm thử — chưa in ra máy in thật; ảnh/bảng trong đầu trang chưa in (có cảnh báo) |
| PDF-05 | Tự nhận hướng trang khi OCR; mở PNG/JPEG/WebP/GIF/BMP thành PDF | Có, cần kiểm thử — chưa chỉnh nghiêng nhẹ; TIFF chưa hỗ trợ |
| XLS-10 | PivotTable: Hàng/Cột/Giá trị/Bộ lọc, tổng phụ, nhóm ngày; lưu thành PivotTable thật; giữ pivot có sẵn | Có, cần kiểm thử — chưa mở bằng Excel thật; chưa có trường tính toán, % tổng |
| PPT-06 | Sửa ô bảng, chèn/xóa hàng cột, gộp/tách, nền, viền, căn chỉnh; ô không sửa giữ nguyên XML | Có, cần kiểm thử — chưa đổi kiểu bảng, chưa chép/dán vùng ô |

### Rà soát bảo mật tiến trình Main (sau 0.5.0)

Giả định renderer bị chiếm (gọi `window.taki.*` với tham số độc hại). Đã sửa, có unit test (`apps/shell/test/security.test.ts`) và E2E `tests/e2e/security.mjs` (chạy không có móc cấp quyền):
- **Quyền đường dẫn** (`apps/shell/src/main/grants.ts`): renderer không còn tự đưa đường dẫn tùy ý cho Main để đọc/ghi/mở. Chỉ dùng được đường dẫn từ hộp thoại hệ thống, hệ điều hành (dòng lệnh, open-file, second-instance), kéo thả (preload lấy bằng `webUtils.getPathForFile(File)`), hoặc dữ liệu Main tự giữ (Gần đây, phiên đã lọc, bản phục hồi đã kiểm, tài liệu đang mở, tệp vừa xuất). Áp cho `openPaths`, `classify`, `collab.check`, `recent.locate`, `showInFolder`, `session.save`, `recovery.write`. Đường dẫn UNC chưa cấp bị từ chối trước mọi truy cập hệ tệp. `openExternalFile` chỉ mở tệp do ứng dụng vừa xuất trong phiên, đuôi tài liệu (không bao giờ tệp chạy được).
- **Thư mục đồng bộ**: “Mở thư mục xung đột” chỉ hiện thư mục thật (không liên kết) bằng trình quản lý tệp; bộ đồng bộ từ chối ghi/đọc/xóa qua liên kết tượng trưng bên trong “TAKI Office Sync”.
- **Giao diện phục vụ từ `app://taki`** thay cho `file://` — CSP `'self'` không còn khớp mọi tệp trên đĩa. localStorage (từ điển riêng, tên tác giả) được chép một lần từ origin cũ. Kiểm quyền (permission check) mặc định từ chối.
- **Biến môi trường phát triển** `TAKI_DEV_URL`, `TAKI_USER_DATA`, `TAKI_MULTI_INSTANCE` không có tác dụng ở bản đóng gói.
- **Hạn mức** kv (8 MiB/namespace tính theo byte UTF-8, tối đa 64 namespace, tổng 64 MiB) và bản phục hồi (512 MiB/bản, 100 bản, tổng 2 GiB).

E2E dùng `TAKI_E2E_GRANT_ALL=1` (chỉ bản chưa đóng gói) vì chúng gửi đường dẫn trực tiếp thay hộp thoại.

## Bản 0.5.1 — rà soát lượt hai (02/12/2026)

Bốn agent rà soát lại chính các bản sửa của 0.4/0.5 (chưa từng được rà lại), mỗi lỗi tái hiện bằng test/script trước khi sửa: bảo mật IPC 5 lỗi, Word 9, Excel + PowerPoint 9, bộ đọc tệp không tin cậy 7 (fuzz 75.000 tệp cũ + 6.700 ảnh sau sửa: không lọt lỗi, không treo, không ra tệp hỏng).
- **Bảo mật:** giao diện bị chiếm quyền từng đọc/ghi đè/mở được mọi tệp có đuôi tài liệu — nay chỉ dùng đường dẫn do tiến trình chính cấp (hộp thoại, kéo thả tệp thật, Open With, gần đây/phiên); chặn đường dẫn UNC; "Mở tệp" sau xuất chỉ mở tệp vừa xuất, không mở tệp chạy được; giao diện phục vụ qua `app://taki` (CSP không còn khớp mọi `file://`); biến môi trường phát triển bị bỏ qua ở bản cài; thư mục xung đột đồng bộ từ chối liên kết; hạn mức kv/bản khôi phục theo byte thật. Bộ E2E `security.mjs` chạy lại các tấn công.
- **Word:** lưu lần hai làm mất toàn bộ định dạng (nghiêm trọng); bảng có ô gộp sai lưới sau khi đổi cấu trúc; thụt cấp danh sách đánh số lại; sửa trong content control làm mất ô; đổi lề A5/Legal thành A4; PDF thiếu chú thích, sai ký hiệu danh sách nhiều cấp; > 500 section không xuất được; dán tạo tham chiếu trùng.
- **Excel/PowerPoint:** sheet mới không lưu được sau khi chèn cột (nặng); PivotTable đọc nhầm trường sau khi mở lại; làm mới trên nhầm sheet; dán bảng mất kiểu; nhân bản slide/lưu khi đang gõ trong ô làm mất chữ.
- **Bộ đọc tệp:** APNG/IHDR kép/JPEG giấu SOF vượt giới hạn pixel (tới 4,4 GB) — nay kiểm toàn bộ chunk và so kích thước sau khi nhúng; PNG hỏng treo vô tận; zip 1 triệu mục treo giao diện 14 s; 40k–100k ô gộp quá hạn 120 s → ~2 s; CLI/MCP chuyển đổi trong tiến trình con (không bị `NODE_OPTIONS` ghi đè).
- **Tự phát hiện khi kiểm bản đóng gói:** mở tệp từ hệ điều hành (nhấp đúp, Open With, dòng lệnh lúc khởi động) không mở tab nào — có từ trước, kể cả 0.5.0 — do danh sách tệp được gửi trước khi giao diện đăng ký nhận. Nay giao diện tự lấy hàng đợi khi sẵn sàng; ảnh cũng nhận từ dòng lệnh. E2E mới `open-argv.mjs`.

Đã chạy: typecheck, lint, `npm test` 1178/1178, `build:all`, smoke, 15 bộ E2E đều đạt (thêm `security`, `open-argv`); bản đóng gói Linux: giao diện chạy từ `app://taki`, mở DOCX/XLS/PNG qua dòng lệnh được, giao diện gọi thẳng đường dẫn tùy ý bị từ chối `PATH_NOT_GRANTED`, CLI `convert` chạy.

Giới hạn còn lại: chú thích in ở cuối section (chưa ở chân trang); chiều cao đầu/chân trang trong PDF là ước lượng; dán bảng sang bản trình chiếu khác mất kiểu; chuyển đổi tệp cũ trong ứng dụng vẫn là worker trong tiến trình chính (giới hạn bằng ngân sách đầu vào).
