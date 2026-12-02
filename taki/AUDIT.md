# Kiểm kê năng lực — TAKI Office Việt 0.3.0 (P0–P2)

Trạng thái theo quy ước đặc tả: **Có và đã kiểm thử** · **Có, cần kiểm thử** · **Cần bổ sung** · **Không khả dụng trong build**.
“Đã kiểm thử” ở đây chỉ nghĩa là đã chạy trên **Linux x64 (Electron 33, Xvfb)** bằng unit test, smoke CLI/MCP và E2E giao diện tự động. **Chưa** kiểm thử cài đặt Windows/macOS, chưa đo hiệu năng NFR-02, chưa kiểm thử trợ năng bằng screen reader, chưa mở tệp đầu ra bằng Microsoft Office.

## Bằng chứng chạy

| Bộ kiểm thử | Lệnh | Kết quả (Linux x64) |
| --- | --- | --- |
| Unit test (67 tệp, bản 0.3.0) | `npm test` | 896/896 đạt |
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
| PDF-05 | OCR tiếng Việt/Anh offline (tesseract.js đóng gói), PDF sang Word | unit + E2E nhận dạng đúng “CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM” trong app |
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
