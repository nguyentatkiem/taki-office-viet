# TAKI OFFICE VIỆT — ĐẶC TẢ CHỨC NĂNG VÀ KỸ THUẬT

**Phiên bản yêu cầu 1.0** · Dành cho BA, đội phát triển, QA, Claude Code và Codex  
**Mã nguồn nền** TAKI Office Việt commit `19262c265a355d01d07eae9866fd376c8f964591`  
**Tài liệu giao diện** `TAKI_OFFICE_VIET_02_MASTER_PROMPT_UI.md`

## 1. Phạm vi và nguyên tắc

Desktop miễn phí, mặc định tiếng Việt, sử dụng các tệp thật trên Windows, macOS và Linux. Một cửa sổ có sáu trình biên tập. Hướng đến nhân sự văn phòng mở tệp nhận từ đồng nghiệp, kế toán xử lý bảng tính, sales làm báo giá, giáo viên soạn/trình chiếu và doanh nghiệp nhỏ chuẩn hóa tài liệu. Bản lõi chạy local, có thể dùng khi ngắt mạng và không cần đăng nhập. AI và tài khoản nhà cung cấp chỉ dùng khi người dùng chọn kết nối.

| Mức | Phạm vi | Điều kiện mở |
| --- | --- | --- |
| P0 · Bản công khai đầu tiên | Shell, mở/sửa/lưu 6 định dạng, lưu bản sao, khôi phục, xuất/in, tiếng Việt cơ bản, mẫu local, installer, CLI/MCP | Đạt kiểm thử trên ma trận hệ điều hành và bộ fixture |
| P1 · Bản nâng cao | Office chuyên sâu, hồ sơ/mẫu doanh nghiệp, cứu bảng mã, đối soát, báo cáo tự động và AI có duyệt | Từng chức năng chỉ mở khi engine, UI và trường hợp lỗi đều đã kiểm tra |
| P2 · Bản mở rộng | Đồng bộ, cộng tác, kho mẫu trực tuyến, quản trị tổ chức | Đặc tả API, quyền, đồng bộ, phiên bản và triển khai riêng |

Đây là **đích thiết kế**, không phải danh sách các tính năng đã chạy. Mã nguồn nền đã được kiểm tra một số luồng CLI/MCP và export Electron headless trên Linux x64. Smoke test đó chưa thay thế nghiệm thu giao diện tương tác, vòng lưu tệp Office hay kiểm thử installer Windows/macOS. Bắt đầu bằng xác minh năng lực kế thừa và đánh dấu **Có và đã kiểm thử / Có, cần kiểm thử / Cần bổ sung / Không khả dụng trong build**.

## 2. Ma trận tệp và đường lưu

| Đầu vào | Mở và sửa | Đường lưu/xuất | Quy tắc tương thích |
| --- | --- | --- | --- |
| DOCX | Tệp văn bản OOXML, trang, định dạng, bảng, ảnh | DOCX; PDF, HTML, MD theo route | Giữ section, style, header/footer và các part ngoài vùng tác động khi engine chứng minh được |
| XLSX | Workbook nhiều sheet, ô, công thức, filter, hình/chart theo engine | XLSX; CSV theo sheet; PDF theo thiết lập in | Phân biệt công thức, giá trị tính, cache và hiển thị. Giữ object ngoài vùng được hỗ trợ |
| PPTX | Slide, shape, văn bản, ảnh, theme/layout | PPTX; PDF hoặc ảnh theo khả năng | Kiểm tra master, notes, media, slide ẩn và thứ tự z |
| PDF | Xem, tìm, chú thích, thao tác trang; sửa đối tượng đủ điều kiện | PDF; chuyển DOCX/XLSX/PPTX theo năng lực pipeline | Scan thiếu OCR hiển thị chế độ ảnh. Biến đổi làm mất chữ ký hoặc biểu mẫu phải báo trước |
| HTML/HTM | Sửa mã, preview cô lập | HTML/HTM; PDF, DOCX theo route | Không chạy script của tệp trong ứng dụng. Asset nội bộ cần quyền theo thư mục |
| MD/Markdown | Sửa nguồn, xem trước GFM | MD; HTML, DOCX, PDF theo route | Bảo toàn nội dung Markdown và xử lý ảnh/link theo quyền |
| CSV/TSV | Import có delimiter, encoding, schema và preview | XLSX hoặc CSV/TSV theo lựa chọn | Mã đơn, điện thoại, SKU có thể giữ dạng chuỗi. Cảnh báo ô có thể được diễn giải như công thức |
| DOC/DOT/XLS/PPT, ODF | Import nếu parser hỗ trợ biến thể | Bản sao OOXML | Giữ tệp gốc. Báo phần không chuyển được hoặc thiếu font |
| Tệp chứa macro, được mã hóa hoặc bảo vệ | Nhận diện năng lực thực của phiên bản đang chạy; yêu cầu mật khẩu nếu hỗ trợ | Lưu phù hợp hoặc lưu bản sao sau khi người dùng chọn | Không thực thi VBA. Không quảng cáo bảo toàn macro nếu chưa có fixture vòng lưu |

Phân loại bằng extension kết hợp header và cấu trúc. Tệp ZIP đổi tên thành DOCX phải trả lỗi có hướng xử lý. Các trạng thái hiển thị gồm **Sửa được**, **Chỉ xem**, **Cần chuyển đổi**, **Không hỗ trợ**. Lệnh không khả dụng có lý do. Không quảng cáo tương thích 100% hoặc bật nút chức năng chỉ vì đã tìm thấy tên tương ứng trong repo.

## 3. Kiến trúc tích hợp vào repo

| Lớp thực tế | Vị trí | Trách nhiệm |
| --- | --- | --- |
| Shell | `apps/shell/src/main`, `src/preload`, `src/shared`, `src/renderer/src` trong workspace shell | Cửa sổ, tab, quyền tệp, routing, native dialogs, recent, settings, phiên phục hồi |
| Word | `apps/docs`, `packages/docx-engine` | Mô hình nội dung/trang, render, chỉnh sửa và ghép OOXML |
| Excel | `apps/sheets`, `packages/xlsx-gateway`, `apps/sheets/native/xlsx-engine` | Renderer Univer, engine/sidecar Rust, journal và I/O workbook |
| PowerPoint | `apps/slides`, `packages/pptx-engine`, `packages/pptx-ops`, `packages/pptx-render` | Model slide, thao tác đối tượng, trình chiếu và export |
| PDF | `apps/pdf`, `packages/pdf2docx` | PDFium/WASM, text layer, trang, annotation, form và OCR theo bản build |
| HTML/Markdown | `apps/html`, `apps/markdown`, `packages/html2docx` | Nguồn, render preview và các route export |
| Chia sẻ | `packages/ui`, `packages/i18n`, `packages/electron-utils`, `packages/zip-gate` | UI, bản địa hóa, desktop utilities và kiểm soát archive |
| Agent | `packages/cli`, `packages/agent-core`, `packages/ai-provider`, `taki/office.mjs` | CLI, MCP, provider AI, install và automation |
| Mẫu/phát hành | `taki/templates`, `taki/examples`, `apps/shell/electron-builder.cjs`, `.github/workflows/taki-desktop.yml` | Mẫu local, fixtures, đóng gói đa nền tảng |

```mermaid
flowchart TB
  A["Cửa sổ và trình biên tập"] --> B["Preload và hợp đồng IPC"]
  B --> C["Shell main và dịch vụ tệp"]
  C --> D["Engine theo định dạng"]
  D --> E["Lưu tệp đích"]
  C --> F["Phiên và khôi phục"]
  G["CLI và MCP"] --> H["Kiểm tra quyền truy cập"]
  H --> D
  I["AI tùy chọn"] --> J["Duyệt đề xuất"]
  J --> A
```

- Giữ lệnh, selection và undo stack của trình biên tập thật. UI chỉ gọi command registry hoặc bridge hiện có. Bổ sung IPC khi không có route phù hợp, có schema, xác thực caller và thực thi quyền trong Main. Electron renderer không truy cập filesystem trực tiếp.
- Document editor và CLI/MCP dùng cùng engine và các quy tắc lưu tương thích. MCP không ghi cạnh tranh với app đang mở tệp. Content từ file/clipboard và kết quả model là dữ liệu đầu vào, xử lý qua parser, sanitizer và quy tắc mutation.
- Parser archive, sidecar, in/ảnh/OCR chạy ngoài đường tương tác chính khi phù hợp. Job nặng có tiến độ hoặc chỉ báo không định lượng, giới hạn tài nguyên, cancel và khả năng xử lý lỗi tiến trình.
- Không đưa database cloud, web server hoặc framework UI mới vào đường P0 chỉ để dựng giao diện. Nếu chỉnh hợp đồng hiện hữu, bảo toàn callers bằng adapter hoặc migration.

## 4. Mô hình dữ liệu, trạng thái và hợp đồng

| Đối tượng | Trường và ý nghĩa | Bất biến |
| --- | --- | --- |
| DocumentRef | id, format, displayName, fileGrantId, quyền, fingerprint, openedAt | Main giữ mapping quyền đường dẫn, tệp không hợp lệ không thay tệp đang mở |
| OpenSession | tabId, docId, editorKind, selection, viewSnapshot, revision, savedRevision, state | Cuộn/zoom/chọn không làm dirty. Khi người dùng sửa lúc đang lưu, chỉ chốt revision đã ghi |
| FileFingerprint | identity rõ theo OS, size, mtime, hash khi cần | Kiểm tra lại trước commit. Xử lý case sensitivity và symlink theo filesystem |
| EditOperation | operationId, baseRevision, kind, scope, payload, origin | Manual, AI, CLI có policy quyền riêng. Batch làm một đơn vị undo nếu engine hỗ trợ |
| Job | jobId, loại, inputs, đích, progress, warnings, state, error | queued → running → succeeded/failed/canceled. Sau khi commit không trả canceled cho đầu ra đã tạo |
| RecoverySnapshot | docId, revision, time, checksum, localRef, fingerprint nguồn | Snapshot tách khỏi tệp gốc. Chỉ xóa revision khi đã lưu hoặc người dùng bỏ |
| TemplateRecord | id, version, format, locale, category, fieldSchema, assetRef | Mở mẫu làm bản sao, không thay asset gốc. Kiểm quyền tài nguyên đính kèm |
| CompanyProfile | id, version, tên, logo, địa chỉ, mã số thuế, liên hệ, người ký, màu | Mã định danh là chuỗi. Profile nằm local. Sửa hồ sơ không đổi tài liệu đã tạo |
| AIProposal | requestId, provider, sourceAnchor, baseRevision, operations, warning, state | Duyệt đúng phạm vi và revision. Apply một lần, Reject giữ nguyên |
| UserSettings | schemaVersion, locale, theme, restoreSession, outputFolder, aiConfig | Cập nhật atomic, migration giữ lựa chọn. Kho key tách settings thông thường |

**Trạng thái phiên** `opening → clean | readOnly | failed`. `clean → dirty → saving → clean` khi commit. Khi lưu lỗi quay về dirty. Xung đột nguồn ở trạng thái `conflict`, không tự chọn đè tệp. `readOnly` cho xem, xuất hoặc lưu bản sao theo quyền. Offline không ngăn mở, sửa, lưu local.

| Contract nghiệp vụ | Đầu vào → kết quả | Quy tắc |
| --- | --- | --- |
| openDocument | file grant/định danh nguồn → phiên, capabilities, warnings | Quyền từ dialog, drag/drop được tin cậy, OS association hoặc thư mục đã chọn |
| dispatchEdit | tab, baseRevision, operation loại xác định → revision/kết quả | Ràng buộc editor, range và undo; không chạy JS tùy ý |
| saveDocument | docId, revision, mode, outputGrant → fileRef/revision | Lock theo tệp đích, kiểm xung đột và dung lượng, lưu vào tệp tạm cùng filesystem rồi thay theo cơ chế của OS |
| exportDocument | docId, snapshot, format, options, outputGrant → jobId | Không sửa nguồn, không phá tệp đích cũ khi lỗi; chỉ báo thành công sau commit |
| listCapabilities | OS, định dạng, trạng thái phiên/engine → command, support, reason | Dùng chung cho thanh công cụ, phím tắt, menu, CLI/MCP |
| recoverDraft | snapshotId, action → khôi phục trong tab hoặc bản sao | So checksum/revision, không ghi đè nguồn khi chưa quyết định |
| agentRead/agentApply | file/path được cấp, vùng đọc hoặc mutation → structured reply | Path scope, read/write phân quyền, từ chối khi conflict |
| createFromTemplate | template version, field map, saveGrant → fileRef | Validate required field, format và đường dẫn, luôn làm trên bản sao |

Tên trong bảng là hợp đồng thiết kế. Trước khi tạo kênh mới, kiểm tra `apps/shell/src/shared/home-api.ts`, `tabs-api.ts`, `integrations-api.ts` và bridge của từng editor.

```mermaid
flowchart TD
  A["Lưu revision N"] --> B["Kiểm quyền và fingerprint"]
  B -->|Trùng| C["Tuần tự hóa vào tệp tạm"]
  B -->|Khác| D["Tải lại hoặc lưu bản sao"]
  C --> E["Kiểm đầu ra và commit"]
  E -->|Thành công| F["Cập nhật revision đã lưu"]
  E -->|Lỗi| G["Giữ bản nháp, báo lý do"]
```

Mã lỗi tối thiểu `INVALID_FILE`, `FORMAT_UNSUPPORTED`, `PASSWORD_REQUIRED`, `PASSWORD_INVALID`, `PATH_NOT_GRANTED`, `FILE_CHANGED`, `FILE_LOCKED`, `PERMISSION_DENIED`, `STORAGE_FULL`, `PROCESS_FAILED`, `OCR_UNAVAILABLE`, `FEATURE_UNAVAILABLE`, `REVIEW_CONFLICT`. Payload có mã, khóa thông báo dịch được, retryable, operationId và chi tiết theo quyền. Không đưa key, mật khẩu, nội dung văn bản hoặc đường dẫn đầy đủ vào log gửi ra ngoài.

## 5. Shell và thao tác chung

| ID | Tính năng | Hành vi và tiêu chí |
| --- | --- | --- |
| CORE-01 P0 | Mở, kéo thả, Open With, CLI | Mở nhiều tệp không chặn cả batch khi một tệp lỗi. File đang mở tập trung tab hiện có. Test tên tiếng Việt, dấu cách và USB |
| CORE-02 P0 | Tạo mới | Sáu lựa chọn đi đúng editor, có mẫu trắng theo năng lực. Tệp chưa đặt tên dẫn đến Save As |
| CORE-03 P0 | Recent, ghim, tìm | Lọc theo loại, tìm có dấu/không dấu, tên và vị trí. Bỏ khỏi danh sách không xóa tệp. Link hỏng cho tìm lại |
| CORE-04 P0 | Tab và phiên | Chuyển tab giữ selection/scroll, kéo sắp xếp, toggle native menu, đóng tab dirty phải hỏi lưu; hủy đóng giữ trạng thái. Một tệp lỗi không chặn khôi phục các tab khác |
| CORE-05 P0 | Lưu, Lưu thành, Lưu bản sao | Lưu chốt source sau commit, Lưu thành đổi reference, Lưu bản sao giữ reference cũ. Đích trùng hỏi xử lý hoặc chọn tên khác. Ổ đầy giữ source và draft |
| CORE-06 P0 | Tự phục hồi | Snapshot throttled, ưu tiên theo revision/idle. Mở bản khôi phục, mở bản gốc, so metadata hoặc bỏ snapshot. Kiểm bằng dừng app giữa lúc dirty |
| CORE-07 P0 | Sửa ngoài | Tab sạch có tải lại. Tab dirty xem bản ngoài, giữ nháp hoặc lưu bản sao. Không tự đè tệp mới hơn |
| CORE-08 P0 | Undo/Redo và clipboard | Undo theo tab/phạm vi, paste dữ liệu theo ngữ cảnh; paste batch có undo. Cmd trên Mac/Ctrl trên Win/Linux, không chặn IME composition |
| CORE-09 P0 | Tìm, thay, zoom, chuyển mục | Tìm theo editor, kết quả và số đếm thống nhất. Replace all nêu phạm vi, có undo. Zoom tài liệu không đổi dữ liệu in |
| CORE-10 P0 | In, xuất, hủy, chạy lại | Preview phạm vi; lưu thông qua dialog. Task hủy không đụng source. Kết quả có mở tệp/mở thư mục khi thành công, thử lại khi có thể |
| CORE-11 P0 | Cài đặt và trợ năng | Theme system/light/dark, mặc định tiếng Việt, folder xuất, restore app, phím tắt, thông tin phiên bản, license. Reset có xác nhận |
| CORE-12 P1 | Lịch sử và palette | Snapshot hữu hạn theo quota. Restore tạo revision mới hoặc bản sao. Palette tìm lệnh có/không dấu, phản ánh đúng context |

## 6. Chức năng theo định dạng

### Word · DOCX

| ID | Tính năng | Chi tiết nghiệm thu |
| --- | --- | --- |
| DOC-01 P0 | Trang và bố cục | A4 mặc định cho tệp mới. Lề, chiều giấy, ngắt trang, zoom. Tệp mở giữ bố cục gốc khi sửa ngoài thiết lập trang |
| DOC-02 P0 | Soạn rich text | Font/cỡ, đậm/nghiêng/gạch, màu/highlight, alignment, line/paragraph spacing, indent, tab stop cơ bản. Selection hỗn hợp hiện trạng thái hỗn hợp |
| DOC-03 P0 | Style và dàn ý | Normal, Title, Heading và style theo capability. Áp dụng style thực, heading đổi thì dàn ý cập nhật, bấm để cuộn tới |
| DOC-04 P0 | Danh sách, bảng và ảnh | Bullet, number/multilevel, thêm xóa hàng/cột, gộp/tách khi hỗ trợ, border/shading; ảnh local resize/crop, alt text, neo. Object chưa hiểu phải giữ khi có thể |
| DOC-05 P0 | Header, footer, số trang | Thực thi theo section, khác trang đầu/chẵn lẻ và liên kết header theo khả năng. Kiểm tài liệu có hai section và ngắt trang |
| DOC-06 P0 | Tìm, in, xuất | Tìm/thay giữ định dạng vùng khi engine hỗ trợ, đếm từ, xem trước in, PDF có trang và font đúng. Cảnh báo font thiếu trước xuất |
| DOC-07 P1 | Nhận xét, Track Changes, Compare | Comment thread, giải quyết, duyệt thay đổi từng mục hoặc tất cả có xác nhận. Compare sinh kết quả riêng, giữ hai nguồn |
| DOC-08 P1 | Mục lục, trộn thư, văn bản chuẩn hóa | TOC từ heading có cập nhật chủ động. Mail merge từ CSV/profile có preview theo bản ghi. Quyền khóa và font thay thế hiển thị rõ |

### Excel · XLSX

| ID | Tính năng | Chi tiết nghiệm thu |
| --- | --- | --- |
| XLS-01 P0 | Grid và thanh công thức | Chọn ô/vùng, gõ trực tiếp hoặc formula bar, copy/paste, fill, thêm bớt hàng cột, cuộn ảo. Undo sau thao tác dán 1.000 ô phục hồi toàn batch |
| XLS-02 P0 | Kiểu ô và định dạng | Số, chuỗi, công thức và kết quả tính là dữ liệu riêng. Giữ số 0 đầu ở mã/điện thoại. VND, %, ngày, alignment đổi hiển thị trừ thao tác chuyển kiểu |
| XLS-03 P0 | Công thức và lỗi | Catalog thật cho SUM, AVERAGE, IF, SUMIF/SUMIFS, COUNT/COUNTIF và lookup. Hiện lỗi #REF!, #VALUE!, #DIV/0! đúng. Hàm ngoài năng lực giữ công thức/cache và gắn cảnh báo chưa tính lại |
| XLS-04 P0 | Sheet và vùng | Thêm, đổi tên, sao chép, di chuyển, freeze, nhảy tới ô. Thanh dưới tổng/trung bình/đếm theo selection. Tôn trọng sheet ẩn và sheet bảo vệ |
| XLS-05 P0 | Lọc, sort, conditional formatting | Sort cả hàng trong vùng, nêu header, phạm vi và Undo. Lọc nhiều điều kiện và theo kiểu. Rule chưa hỗ trợ giữ part gốc nếu engine cho phép |
| XLS-06 P0 | Nhập/xuất CSV và in | Preview cuối cùng trước import, delimiter/quote/encoding, sheet đích; xuất UTF-8/BOM theo lựa chọn, có cảnh báo công thức. In vùng chọn, sheet hoặc workbook |
| XLS-07 P1 | Bảng, chart, pivot và validation | Thiết lập data binding, dấu hiệu sheet/range nguồn, cập nhật chart theo phạm vi, pivot/slicer khi hỗ trợ. Kiểm vòng lưu |
| XLS-08 P1 | Named range, external link, audit | Quản lý range, tìm nguồn lỗi và liên kết ngoài. Refresh link ngoài mặc định tắt; công thức chưa tính được hiển thị cache có đánh dấu |
| XLS-09 P1 | Công cụ dữ liệu | Text to Columns, chuẩn hóa trắng, loại trùng, ghép khóa, báo dòng lỗi. Preview và lưu sheet mới/bản sao khi thao tác làm mất dữ liệu |

### PowerPoint · PPTX

| ID | Tính năng | Chi tiết nghiệm thu |
| --- | --- | --- |
| PPT-01 P0 | Slide và thumbnail | Tạo, nhân bản, đổi thứ tự, xóa, ẩn, chọn nhiều. Kéo và lệnh bàn phím tương đương. Sửa một slide không đổi ID toàn deck |
| PPT-02 P0 | Canvas và đối tượng | Text, ảnh, shape, đường nối, bảng nếu hỗ trợ. Resize/rotate, snap, align/distribute, layer order, group. Multi-select không làm thay đổi asset ngoài vùng |
| PPT-03 P0 | Bố cục và chữ | 16:9 cho tệp mới, giữ size tệp cũ, placeholder/layout, font/cỡ/màu/paragraph. Đổi size báo tràn nếu xuất hiện; giữ nội dung khi người dùng hủy |
| PPT-04 P0 | Trình chiếu và xuất | Từ đầu/từ slide hiện tại, điều hướng bằng phím, Escape, nhảy slide. Xuất PDF/phạm vi, ảnh theo khả năng. Có lựa chọn giữ/bỏ slide ẩn nếu engine hỗ trợ |
| PPT-05 P1 | Theme, master và notes | Chỉnh layout, master hoặc theme; tác động xác định theo phạm vi. Notes và presenter mode nhiều màn hình theo capability |
| PPT-06 P1 | Media, transition, biểu đồ | Catalog chức năng thật, phân biệt edit với chỉ đọc. Kiểm tra fonts, media và slide layout bằng trình chiếu độc lập |

### PDF

| ID | Tính năng | Chi tiết nghiệm thu |
| --- | --- | --- |
| PDF-01 P0 | Đọc, tìm, điều hướng | Zoom, fit, thumbnail/outline, số trang, tìm text. Scan thiếu text layer báo rõ, vẫn xem và thao tác được với trang |
| PDF-02 P0 | Chú thích | Highlight/underline theo text layer, note, bút, hình, sửa/xóa và Undo. Kiểm chú thích mở lại trong trình đọc khác |
| PDF-03 P0 | Quản lý trang | Xoay, đổi thứ tự, xóa, trích trang, tách/gộp theo năng lực. Preview thứ tự và đích, cảnh báo nếu làm mất bookmark/form/signature |
| PDF-04 P0 | Chỉnh đối tượng | Sửa text/ảnh có thể chỉnh, font fallback hoặc export bản sao theo khả năng. Không dùng lớp phủ để giả đã sửa nội dung nguồn |
| PDF-05 P1 | OCR và chuyển đổi | Chọn trang, ngôn ngữ, đích và preview. Thiếu helper báo theo OS. Không xuất phần trăm tin cậy nếu engine không trả. Cấu trúc bảng sai phải cho kiểm tra trước xuất |
| PDF-06 P1 | Form, ký, che dữ liệu | Fill field, phân biệt ký ảnh và ký số. Mutate ảnh hưởng chữ ký phải cảnh báo. Redaction thật cần kiểm text, vector/ảnh và lịch sử ghi gia tăng; annotation màu chỉ là annotation |
| PDF-07 P1 | Mật khẩu và quyền | Prompt nhập mật khẩu, hủy thoát sạch, không cache key vào log/nháp. Tôn trọng quyền đọc, form và xuất của tệp |

### HTML và Markdown

| ID | Tính năng | Chi tiết nghiệm thu |
| --- | --- | --- |
| HTML-01 P0 | Mã nguồn và preview | Syntax, dấu dòng, find/replace, format có undo; chế độ Source/Chia đôi/Preview. Preview debounce, refresh và báo lỗi. Không chạy scripts của tệp trong shell |
| HTML-02 P0 | Asset và link | Tôn trọng scope được cấp; preview missing asset và remote bị chặn, giữ source nguyên khi lỗi. Tài nguyên đường dẫn tương đối có kiểm tra |
| HTML-03 P0 | In/xuất | HTML nguồn, PDF và DOCX theo capability. Nêu phần bố cục/CSS không chuyển được khi có dữ liệu. Kiểm quyền thư mục xuất |
| HTML-04 P1 | Responsive và bundle | Preset viewport, asset list, link checker, bundle chỉ tài nguyên được chọn. Có preview nội dung không khả dụng |
| MD-01 P0 | GFM và chia đôi | Heading, list/task, quote, bảng, fenced code, link, ảnh. Chỉnh source, xem preview; raw HTML theo policy chung |
| MD-02 P0 | Outline và lưu | Heading cập nhật outline, sync scroll có toggle, chèn bảng/code, đếm từ. Giữ UTF-8/line endings theo lựa chọn khi có năng lực |
| MD-03 P0 | Xuất HTML/DOCX/PDF | Chọn đích, preview trang và lỗi asset; giữ Markdown nguồn |
| MD-04 P1 | Math/Mermaid và theme xuất | Render theo capability, báo lỗi từng block, chế độ standalone không phụ thuộc CDN mặc định |

## 7. Tính năng dành cho người dùng Việt

| ID | Nghiệp vụ | Cách triển khai và kiểm tra |
| --- | --- | --- |
| VN-01 P0 | Gõ tiếng Việt và phông | Test Telex/VNI/IME trên OS thực. Không chạy shortcut lúc composition. Search chuẩn hóa NFC nhưng hiển thị chuỗi gốc. Cảnh báo thiếu font và xem trước fallback |
| VN-02 P0 | Ngày, tiền, số | Locale mặc định vi-VN; hiển thị dd/mm/yyyy, ₫; người dùng có thể đổi. Nhập 03/04/26 và 1.234 mơ hồ cho chọn chính sách theo cột. Giữ calendar/serial của workbook |
| VN-03 P0/P1 | Kho mẫu Việt | P0 Báo giá, Thu chi, Báo cáo tuần. P1 đề nghị thanh toán, biên bản, nghỉ phép, chấm công, mẫu theo phòng ban. Mẫu lưu version, data giả, license asset, nguồn căn cứ đối với mẫu hành chính |
| VN-04 P1 | Hồ sơ doanh nghiệp | Tên, logo, địa chỉ, MST, người ký, liên hệ, theme. Chọn profile, mapping field, xem trước lỗi bắt buộc. Tạo bản sao, tài liệu đã tạo không đổi khi sửa profile |
| VN-05 P1 | Chuyển TCVN3/VNI sang Unicode | Nhận diện theo font/mẫu ký tự, xem trước theo vùng và chuỗi trước/sau. Chọn bảng mã nguồn rõ. Giữ số, công thức, định dạng ngoài vùng. Chuyển trên bản sao |
| VN-06 P1 | Đối soát TikTok Shop/Shopee | Đọc file sàn do người dùng chọn. Mỗi adapter có schemaVersion và mapping riêng. Phân biệt đơn, phí, hoàn, điều chỉnh, chờ quyết toán, đã quyết toán, dòng lỗi và chênh lệch |
| VN-07 P1 | Tạo báo cáo Excel sang slide | Chọn vùng, KPI, kỳ, đơn vị, profile và theme. Tính số liệu xác định từ dữ liệu nguồn. Xuất XLSX và PPTX chỉnh sửa được theo khả năng engine. Biểu đồ có nguồn và kỳ |
| VN-08 P1 | Chính tả tiếng Việt | Gợi ý, bỏ qua và từ điển local tùy chỉnh. Tách tên riêng và viết tắt theo yêu cầu. Chấp nhận từng gợi ý, không tự thay hàng loạt |

**Quy tắc đối soát VN-06.** Nhận diện schema từ header, nếu mơ hồ mở màn mapping. Chỉ xử lý khi cột bắt buộc hợp lệ. Chuẩn hóa khóa dưới dạng chuỗi, tiền thành số nguyên theo đơn vị nhỏ nhất đã cấu hình, lưu raw row. Phân loại status và dấu của phí/hoàn theo adapter. Xác định trùng bằng định danh nguồn và fingerprint/dòng, đưa trường hợp chưa chắc vào diện kiểm tra. Chênh lệch chỉ tính số đã quyết toán trừ khoản kỳ vọng khi cùng kỳ, nguồn và đơn vị. Thiếu một vế hiển thị **Chưa đủ dữ liệu**, không đổi ô thiếu thành 0. Lợi nhuận chỉ hiện khi đã nhập đủ chi phí và quy tắc được xác nhận. Xuất **Tổng hợp**, **Chi tiết**, **Dòng cần kiểm tra**, **Mapping và nguồn**. Test hoàn một phần, giao dịch chuyển kỳ, đơn trùng, phí âm, ngày mơ hồ, nhiều shop và khác đơn vị tiền.

## 8. Installer, CLI, MCP và AI

| ID | Yêu cầu | Hành vi và tiêu chí |
| --- | --- | --- |
| AG-01 P0 | Cài source và app | Tái sử dụng `node taki/office.mjs setup`, `open`, `cli`. Nêu Node/Rust/SDK nếu thiếu. Cài app và đăng ký MCP làm độc lập. Không cần đăng nhập để dùng tài liệu |
| AG-02 P0 | CLI | Dùng catalog thật trong `packages/cli/README.md`. JSON stdout sạch, tiến độ stderr, exit code phân loại. Test path có dấu/có khoảng trắng, khi có đầu ra mutation ưu tiên Save As |
| AG-03 P0 | MCP stdio Claude Code/Codex | Đăng ký riêng, kiểm config và handshake, không ghi đè config của trợ lý khác. Tool inventory lấy từ bản build. Scope thư mục, read/write rõ ràng, kiểm toán thao tác commit |
| AG-04 P1 | Provider local hoặc API | Hỗ trợ theo năng lực adapter. Kiểm kết nối, model, timeout/cancel. Key lưu OS secure store hoặc cơ chế tương đương. Mất mạng không khóa editor |
| AG-05 P1 | AI theo selection | Word viết lại qua diff, Excel giải thích/đề xuất formula có ô nguồn, PPT dàn ý có slide đích, PDF có trang tham chiếu, HTML/MD có diff dòng. Hiển thị provider và phạm vi gửi trước tác vụ cloud |
| AG-06 P1 | Duyệt và Undo | Preview vùng tác động, Áp dụng/Bỏ qua, chống request stale khi tài liệu đổi. Undo theo engine. Thao tác vượt vùng chọn cần xác nhận riêng |
| AG-07 P1 | Luồng batch | Profile → mẫu → đầu ra → kiểm lại. Dry run, chọn đích, idempotency theo job key/đầu ra. Lỗi một tệp không xóa các tệp đã commit |

Không trao quyền ghi cho tác vụ đọc. Không cho nội dung tệp đổi policy hoặc tự mở mạng. Stop generation không sửa tài liệu. Tác vụ tự động có output path hoặc ID kết quả, người dùng biết đã lưu ở đâu và phạm vi nào đã thay đổi.

## 9. Danh mục 24 màn hình và panel

| Mã | Màn hình/panel | Điểm vào |
| --- | --- | --- |
| UI-01 | Trang chủ | Khởi động, sáu định dạng, tạo/mở, mẫu |
| UI-02 | Mở tệp và kết quả phân loại | Native picker, drag/drop, mở bằng OS |
| UI-03 | Tệp gần đây và tìm kiếm | Nav trái, ghim, bộ lọc loại, tìm |
| UI-04 | Không gian nhiều tab | Mở tài liệu, chuyển/đóng tab |
| UI-05 | Word editor | Tạo/mở DOCX |
| UI-06 | Word review | Comments, track changes, compare |
| UI-07 | Excel editor | Tạo/mở XLSX |
| UI-08 | Nhập CSV | Mở CSV/TSV, import từ sheet |
| UI-09 | Phân tích Excel | Lọc, định dạng điều kiện, chart, pivot, lỗi |
| UI-10 | PowerPoint editor | Tạo/mở PPTX |
| UI-11 | Trình chiếu | Từ đầu hoặc slide hiện tại |
| UI-12 | PDF editor | Đọc, chú thích, tìm, sửa đối tượng |
| UI-13 | Tổ chức trang PDF | Xoay, sắp xếp, tách/gộp |
| UI-14 | OCR và chuyển đổi PDF | Chọn trang, engine, đích và preview |
| UI-15 | HTML editor | Tạo/mở HTML |
| UI-16 | Markdown editor | Tạo/mở MD |
| UI-17 | Kho mẫu | Trang chủ hoặc mục Mẫu |
| UI-18 | Hồ sơ và điền mẫu | Tạo từ mẫu |
| UI-19 | Công cụ tiếng Việt | Kiểm font, chuyển bảng mã |
| UI-20 | Đối soát và báo cáo | Từ Excel hoặc công cụ trên Home |
| UI-21 | AI và duyệt thay đổi | Từ nội dung/vùng chọn |
| UI-22 | In, xuất và tác vụ | Từ editor và job center |
| UI-23 | Khôi phục, xung đột | Startup, save hoặc file watcher |
| UI-24 | Cài đặt, tích hợp và giới thiệu | Menu, nút Cài đặt và Help |

## 10. Phi chức năng

| ID | Yêu cầu | Cổng kiểm tra |
| --- | --- | --- |
| NFR-01 | Offline và quyền | Cài xong ngắt mạng vẫn mở/sửa/lưu fixture. Đọc và ghi được cấp theo tệp hoặc thư mục. Asset ngoài và link workbook không tự tải |
| NFR-02 | Hiệu năng | Mục tiêu đề xuất trên SSD 16 GB, CPU từ 4 lõi. Home cold p95 ≤4 s; Word 30 trang, Excel 10.000×20, PPT 50 slide, PDF 100 trang p95 ≤6 s với fixture công bố; thao tác gõ p95 ≤100 ms. Đo ít nhất 20 lần và báo cấu hình |
| NFR-03 | Tệp lớn | Không decode toàn bộ thumbnail PDF cùng lúc. Có progress/cancel nếu hỗ trợ. Dùng phép đo memory peak/time-to-first-row với Excel 100.000 dòng và PDF 500 trang |
| NFR-04 | Fidelity | Save As giữ checksum nguồn. Vòng lưu tệp kiểm part chưa sửa, đối tượng cần bảo toàn, formula/cache và layout bằng ứng dụng độc lập |
| NFR-05 | Trợ năng | Keyboard only, focus rõ, screen reader, DPI 100/125/150/200%, UI font scaling. Trạng thái hiển thị text và màu. Tương phản text thường tối thiểu 4.5:1 |
| NFR-06 | Dữ liệu và log | Không ghi key, mật khẩu, toàn văn và thông tin nhạy cảm vào telemetry. Nội dung tài liệu/ảnh/HTML/ZIP xử lý như đầu vào không tin cậy |
| NFR-07 | Bảo trì | Config migration theo version, updater/checksum theo kênh phát hành đã xác nhận. Cài đặt không tự giành quyền mở tệp mặc định |
| NFR-08 | Ma trận hệ điều hành | Windows x64, macOS Apple Silicon/Intel, Linux x64; thêm kiến trúc sau khi có build và test. Ký số/notarize khi phát hành phù hợp. Có version/checksum/NOTICE và đường dẫn lỗi rõ |

## 11. Kiểm thử và nghiệm thu

| Test | Kịch bản |
| --- | --- |
| QA-01 | Mở cả sáu fixture bằng Home, picker và kéo thả trên các OS được công bố. File đã mở không sinh duplicate |
| QA-02 | Word chỉnh chữ Việt, header, bảng; Save As; mở bằng Word/LibreOffice. Đối chiếu section, font/line break và checksum nguồn |
| QA-03 | Import CSV mã 0012, tiền 1.250.000, ngày mơ hồ và công thức. Giữ mã, xác nhận ngày, kiểm tổng và cảnh báo công thức nếu có |
| QA-04 | XLSX sửa vùng, Undo/Redo, lọc, lưu/mở lại. Kiểm named range, chart, formula và cache ngoài vùng. Dữ liệu vốn là text vẫn là text |
| QA-05 | PPTX nhiều master, sửa title/shape, đảo thứ tự, export PDF, mở lại. Kiểm notes, slide ẩn, ảnh và font thiếu |
| QA-06 | PDF text, scan, mã hóa, nhiều trang. Tìm/note/xoay/Save As. Thiếu OCR và sai mật khẩu có xử lý. P1 kiểm redaction bằng đọc text và ảnh từ bản xuất |
| QA-07 | HTML có script và ảnh ngoài, Markdown có bảng/heading/ảnh. Preview cô lập, sửa nguồn, lưu và xuất. Không tải tài nguyên chưa cấp quyền |
| QA-08 | Kill app khi dirty, mở recovery. Thử ổ đầy, source read-only và sửa ngoài giữa lúc lưu. Tệp nguồn còn đọc được và chỉ báo đã lưu sau commit |
| QA-09 | Cài installer trên máy sạch, mở từ OS, chạy offline, update/uninstall và kiểm tên tệp Unicode |
| QA-10 | Đăng ký từng Claude Code/Codex, initialize/list/read fixture, kiểm từ chối quyền ngoài phạm vi và xung đột lúc ghi |
| QA-11 | Hồ sơ điền vào DOCX/XLSX/PPTX, kiểm missing field và tên đích trùng. Mẫu gốc giữ nguyên |
| QA-12 | Điều khiển bàn phím, IME composition, dark/light, DPI, focus sau modal, screen reader và render khi cửa sổ thu nhỏ |
| QA-13 | Đối soát fixture giả có hoàn một phần và chuyển kỳ. Tổng khớp dòng chi tiết. Xuất chính xác bốn sheet và truy hồi nguồn trên slide |
| QA-14 | AI đúng vùng, có diff, Reject giữ nguồn, Apply/Undo đúng. Provider bị tắt hoặc đề xuất stale không làm mất nội dung |

**Bộ fixture tối thiểu.** Dữ liệu hư cấu. Word có tracked changes, ảnh, bảng và nhiều section. Excel có nhiều locale, sheet ẩn, ô công thức lỗi, chart và liên kết ngoài. PPT có master, notes, asset thiếu, đối tượng xếp lớp. PDF có text layer, scan, form, tệp mã hóa. HTML có đường dẫn tương đối và tệp bị chặn. Markdown có ảnh, bảng, code. Mỗi định dạng có bộ đọc lại độc lập và ít nhất một fixture hỏng.

## 12. Trình tự triển khai và bàn giao

1. **Kiểm kê nền.** Đọc `AGENTS.md`, `taki/AUDIT.md` và các shared API. Chạy baseline. Chốt command registry, năng lực playback, quyền file và lưu trước khi chỉnh chrome.
2. **Hoàn thiện đường hẹp đủ sáu định dạng.** Home → mở fixture → sửa bằng lệnh thật → lưu bản sao → mở lại. Sau đó khóa tính nhất quán của tab, dirty, recovery và lỗi tệp.
3. **Hoàn thiện editor P0.** Các lệnh thực, exporter, import CSV, locale, bàn phím, dữ liệu thật, round trip.
4. **Installer và tích hợp.** Test cài sạch theo OS, CLI/MCP thật, mẫu local, build artifacts và checksum.
5. **Tính năng nâng cao.** Mỗi lát dọc có đủ nhập, review, kết quả, lưu và test. Tắt/gắn lý do cho phần chưa chạy.
6. **Nghiệm thu.** Báo pass/fail theo QA và OS, tệp đầu vào/đầu ra, repro và trạng thái installer. Không suy rộng kết quả headless thành giao diện đã kiểm thử.

Lệnh tham chiếu `npm run typecheck`, `npm run lint`, `npm test`, `npm run build:all`, `node taki/smoke.mjs`, `npm run test:e2e`, `npm run dist:linux`, `npm run dist:mac`, `npm run dist:win`. Kiểm lệnh và phụ thuộc của phiên bản đang chạy trước khi báo kết quả. Mỗi PR có logic, trạng thái lỗi, kiểm tra trợ năng và minh chứng thực thi. Quyết định mặc định trong đặc tả gồm desktop local-first, tiếng Việt, A4 cho tệp Word mới, 16:9 cho slide mới và chia P0/P1/P2 theo các cổng trên.

## 13. Kịch bản triển khai dọc có đầu vào và đầu ra

### FLOW-01 · Mở báo giá từ Zalo và lưu bản chỉnh

- Đầu vào `Bao-gia-Phuong-Nam.docx`, tiếng Việt, 2 section, bảng 5 dòng, header có logo. Người dùng kéo từ thư mục tải vào Home.
- Shell phân loại DOCX, chuyển tới UI-05, vẽ bản xem trang và cho sửa đoạn tiêu đề. Sửa tên người nhận, thêm một dòng bảng. Dấu chưa lưu xuất hiện ngay sau mutation.
- Chọn Lưu bản sao sang `Bao-gia-Phuong-Nam-da-sua.docx`. File mới mở lại giữ 2 section và logo, nội dung cập nhật đúng; tab nguồn vẫn trỏ tệp cũ và vẫn dirty cho đến khi lưu hoặc bỏ thay đổi.
- Negative case đích đang khóa. UI giữ nháp, chọn đường dẫn mới được, checksum nguồn và file đích khóa không thay đổi. Không reset vị trí cuộn.

### FLOW-02 · Nhập bảng đơn hàng dùng tiếng Việt

- CSV phân cách `;`, UTF-8 BOM, cột `Mã đơn;Ngày;Số tiền;Trạng thái`. Có dòng `00027;04/05/2026;1.250.000;Đã thanh toán`.
- Người dùng chọn schema `Mã đơn=Text`, `Ngày=dd/mm/yyyy`, `Số tiền=Số nguyên VND`; xác nhận preview. XLSX phải giữ `00027`, lưu 4 tháng 5 đúng định dạng và giữ số nguyên `1250000`, không lưu ký hiệu ₫ vào raw number.
- Thử dòng ngày `31/02/2026` và tiền `1.2.3`. Hiện lỗi đúng cột, cho sửa mapping hoặc xuất dòng không hợp lệ riêng theo nghiệp vụ. Báo bao nhiêu dòng thực sự đã nhập.
- Mở tệp xuất bằng trình bảng tính độc lập. Kiểm công thức SUM cho các dòng hợp lệ, dấu thập phân khác locale, bộ lọc và thứ tự hàng sau khi sort.

### FLOW-03 · Từ hồ sơ công ty tới ba bản tài liệu

- Dùng profile giả lập `Công ty Minh An`, mã `0100123456` giữ dạng chuỗi, logo được chọn từ máy. Chọn Báo giá và sửa người nhận trước khi tạo file.
- Mapping field có định danh ổn định. Giá trị đi qua adapter của từng định dạng. Với XLSX, ô toàn bộ là placeholder số nhận kiểu số đúng; nội suy tên có ký tự đặc biệt vẫn là text. Không dùng replacement XML thô đè lên mọi part.
- Thử thiếu tên công ty, thiếu ảnh logo tùy chọn và đích trùng tên. Trường bắt buộc chặn tạo, trường tùy chọn cho bỏ qua với thông báo. Tệp chưa tạo không xuất hiện trong recent. Ghi đầu ra thành công mới thêm recent.
- Lặp lại cho XLSX thu chi và PPTX báo cáo tuần. Đổi profile sau khi tạo mà ba tệp đầu ra vẫn giữ giá trị tại thời điểm sinh.

### FLOW-04 · PDF scan, OCR và export

- Tệp đầu vào 4 trang, trang 1 text, trang 2 scan, trang 3–4 có bảng. Khi tìm, báo rõ trang không có text layer. Chọn OCR trang 2–4, thử trên OS có helper và không có helper.
- Với helper khả dụng, hiển thị kết quả từng trang, điểm cần hiệu chỉnh hoặc “Chưa nhận dạng được” và xem trước đích. Xuất sang DOCX hoặc mục đã hỗ trợ từ pipeline thực. Khi hủy trước commit không có file đích chưa hoàn chỉnh.
- Với helper không khả dụng, mở xem bình thường và cho trích trang PDF khả dụng. Không giả lập OCR hoặc điền text dự đoán. Nếu nguồn có chữ ký số, show tác động trước khi chọn biến đổi.

### FLOW-05 · Báo cáo doanh thu và chênh lệch

- Fixture giả có giao dịch cùng shop/kỳ và cùng loại tiền: dự kiến 1.100.000 ₫, đã quyết toán 1.050.000 ₫. Hiển thị chênh lệch −50.000 ₫ theo định nghĩa quyết toán thực tế trừ dự kiến. Một dòng thiếu số quyết toán nằm trong Chờ quyết toán hoặc Chưa đủ dữ liệu tùy trạng thái khai báo, không góp số chênh lệch bằng 0.
- Bảng chi tiết có khóa đơn, raw row, mapping cột và kỳ. Từ số trên báo cáo nhảy đến bảng nguồn. Xuất XLSX bốn sheet và PPTX theo template nếu chạy chức năng P1. PPTX chứa KPI kỳ được chọn và có số liệu dẫn chiếu.
- Khi người dùng sửa filter, KPI và hàng nguồn thay đổi nhất quán; export chốt một snapshot, không lấy nhầm bộ lọc thay đổi trong lúc job chạy.

### FLOW-06 · Duyệt đề xuất AI cho một vùng

- Người dùng chọn đoạn Word hoặc vùng Excel. Gửi đúng phạm vi, khóa revision đang yêu cầu. Hiển thị source scope và provider trước tác vụ cloud. Kết quả có diff và vị trí phần sửa.
- Reject giữ byte tệp và revision. Apply tạo một action Undo. Nếu người dùng đã sửa cùng mục khi chờ AI, báo xung đột và cho đề xuất lại hoặc xem diff mới. Kiểm với provider local ngắt giữa chừng và đang lưu tệp.

## 14. Điều kiện nghiệm thu installer và vòng cập nhật

| Môi trường | Cài mới | Ca cần chạy |
| --- | --- | --- |
| Windows x64 | Chạy installer từ tài khoản chuẩn theo policy máy | Mở Word bằng Open With, tên có dấu trong OneDrive/ổ thường nếu được cấp quyền, clipboard, sửa file đang mở ngoài, uninstall |
| macOS Apple Silicon và Intel | Cài DMG/ZIP phù hợp kiến trúc | First launch, quyền file, Cmd shortcuts, Retina, in native, mở từ Finder, đóng/mở phiên. Xác minh chữ ký và notarization nếu công bố |
| Linux x64 | AppImage; DEB/RPM khi phát hành | Launch từ desktop, kiểm môi trường FUSE/Gtk, file association, CLI dùng đường dẫn cài ổn định, import và xuất PDF |

Mỗi nền tảng có kiểm trở về phiên bản trước và khôi phục config từ bản sao phù hợp hoặc nêu hạn chế migration. Tắt tính năng cập nhật chưa có feed/cơ chế ký phù hợp. Kiểm gỡ app không xóa tài liệu người dùng. Commit được kiểm tra, OS/kiến trúc, phiên bản ứng dụng, loại package và hash phải ghi cùng kết quả.
