# Hướng dẫn sử dụng TAKI Office Việt

Phiên bản 0.8.0 (P0 + P1 + P2) · Ảnh chụp lấy trực tiếp từ ứng dụng thật bằng `tests/e2e/screenshots.mjs` và `tests/e2e/screenshots-p2.mjs`; mọi dữ liệu trong ảnh là dữ liệu hư cấu.

TAKI Office Việt là bộ văn phòng **miễn phí, chạy hoàn toàn trên máy bạn, mặc định tiếng Việt**. Một cửa sổ có sáu trình biên tập: **Văn bản (DOCX), Bảng tính (XLSX/CSV), Trình chiếu (PPTX), PDF, Trang web (HTML) và Markdown**. Ứng dụng không cần đăng nhập, không gửi tài liệu lên mạng và vẫn dùng được khi mất kết nối.

---

## Mục lục

1. [Cài đặt và mở ứng dụng](#1-cài-đặt-và-mở-ứng-dụng)
2. [Làm quen giao diện](#2-làm-quen-giao-diện)
3. [Mở, tạo và tìm tệp](#3-mở-tạo-và-tìm-tệp)
4. [Kho mẫu tiếng Việt](#4-kho-mẫu-tiếng-việt)
5. [Văn bản (Word · DOCX)](#5-văn-bản-word--docx)
6. [Bảng tính (Excel · XLSX) và nhập CSV](#6-bảng-tính-excel--xlsx-và-nhập-csv)
7. [Trình chiếu (PowerPoint · PPTX)](#7-trình-chiếu-powerpoint--pptx)
8. [PDF: đọc, chú thích, tổ chức trang](#8-pdf-đọc-chú-thích-tổ-chức-trang)
9. [Trang web HTML](#9-trang-web-html)
10. [Ghi chú Markdown](#10-ghi-chú-markdown)
11. [Lưu, Lưu thành, Lưu bản sao, Xuất và In](#11-lưu-lưu-thành-lưu-bản-sao-xuất-và-in)
12. [Tự phục hồi bản nháp và xung đột tệp](#12-tự-phục-hồi-bản-nháp-và-xung-đột-tệp)
13. [Cài đặt, chế độ tối và phím tắt](#13-cài-đặt-chế-độ-tối-và-phím-tắt)
14. [Dùng với Claude Code / Codex (MCP) và dòng lệnh (CLI)](#14-dùng-với-claude-code--codex-mcp-và-dòng-lệnh-cli)
15. [Tính năng nâng cao và giới hạn hiện tại](#15-tính-năng-nâng-cao-và-giới-hạn-hiện-tại)
16. [Dùng trong công ty: chính sách, kho mẫu, đồng bộ, cộng tác (P2)](#16-dùng-trong-công-ty-chính-sách-kho-mẫu-đồng-bộ-cộng-tác-p2)
17. [Hỏi đáp và xử lý sự cố](#17-hỏi-đáp-và-xử-lý-sự-cố)

---

## 1. Cài đặt và mở ứng dụng

### Cách 1 — Chạy từ mã nguồn (Windows, macOS, Linux)

Yêu cầu: **Node.js 20 trở lên** (tải tại [nodejs.org](https://nodejs.org)) và Git. Không cần Rust, Python hay SDK nào khác.

```bash
git clone https://github.com/nguyentatkiem/taki-office-viet
```

```bash
cd taki-office-viet
```

```bash
node taki/office.mjs setup
```

Lệnh `setup` kiểm tra phiên bản Node, cài thư viện và build ứng dụng (vài phút ở lần đầu). Sau đó mở ứng dụng:

```bash
node taki/office.mjs open
```

Mở kèm tệp ngay khi khởi động:

```bash
node taki/office.mjs open "Báo giá.docx" "Thu chi.xlsx"
```

### Cách 2 — Bộ cài đặt

Workflow `taki-desktop` trên GitHub Actions đóng gói **AppImage/DEB (Linux), DMG/ZIP (macOS), NSIS (Windows)** kèm tệp `SHA256SUMS.txt`. Vào tab **Actions** của repo → lần chạy mới nhất → mục **Artifacts** để tải. Các bản cài chưa được ký số: Windows SmartScreen và macOS Gatekeeper có thể hỏi xác nhận ở lần mở đầu tiên.

> Ứng dụng **không tự giành quyền mở tệp mặc định**. Muốn mở tệp bằng TAKI Office Việt, chuột phải tệp → *Open with / Mở bằng* → chọn TAKI Office Việt.

---

## 2. Làm quen giao diện

![Trang chủ](images/01-trang-chu.png)

| Vùng | Chức năng |
| --- | --- |
| **Thanh tab** (trên cùng) | Logo, tab *Trang chủ* và một tab cho mỗi tài liệu đang mở. Mỗi tab có nhãn định dạng màu (DOCX xanh dương, XLSX xanh lá, PPTX cam, PDF đỏ, HTML tím, MD xám), dấu `*` khi có thay đổi chưa lưu, nút `×` để đóng. Nút `+` tạo tài liệu mới. Kéo tab để đổi thứ tự (hoặc `Alt + ←/→`), bấm chuột giữa để đóng. |
| **Thanh lệnh chung** | *Tạo mới*, *Mở… (Ctrl+O)*, *Lưu (Ctrl+S)*, *Lưu thành*, *In… (Ctrl+P)*, *Xuất…*, *Hoàn tác*, *Làm lại*, *Tìm… (Ctrl+F)*, ô tìm tệp gần đây và *Cài đặt*. Các lệnh mờ khi không áp dụng được. |
| **Thanh bên trái** (Trang chủ) | *Trang chủ*, *Gần đây*, *Đã ghim*, *Kho mẫu*, *Công cụ*, nhóm *Tạo nhanh* sáu định dạng và *Cài đặt*. |
| **Thanh công cụ của từng trình biên tập** | Nằm ngay dưới thanh lệnh chung khi bạn mở tài liệu (xem các mục 5–10). |
| **Thanh trạng thái** (dưới cùng) | Thông tin của trình biên tập (số trang/từ, tổng vùng chọn, số slide…), trạng thái *Sửa được / Chỉ xem*, *Đã lưu / Chưa lưu*, đường dẫn tệp và nút thu phóng `− 100% +`. |

Trên Mac, mọi phím tắt dùng `Cmd` thay cho `Ctrl`.

---

## 3. Mở, tạo và tìm tệp

### Tạo tài liệu mới

- Bấm một trong sáu thẻ ở Trang chủ, hoặc mục trong *Tạo nhanh*, hoặc nút `+` / *Tạo mới ▾*.
- Văn bản mới dùng khổ **A4**, phông Times New Roman 13; trình chiếu mới dùng tỉ lệ **16:9**.
- Tài liệu mới chưa có tên tệp; lần *Lưu* đầu tiên sẽ mở hộp thoại để chọn nơi lưu.

### Mở tệp có sẵn

- **Mở… (Ctrl+O)**, hoặc **kéo thả** tệp từ thư mục vào cửa sổ, hoặc bấm tên tệp trong danh sách gần đây.
- Tệp đang mở rồi sẽ không mở thêm tab trùng — ứng dụng chuyển tới tab hiện có.
- Định dạng hỗ trợ: `.docx .xlsx .csv .tsv .pptx .pdf .html .htm .md .markdown`.

### Mở nhiều tệp cùng lúc

Khi chọn hoặc kéo thả nhiều tệp, ứng dụng **phân loại trước** rồi cho bạn mở những tệp sẵn sàng. Một tệp lỗi không chặn các tệp còn lại.

![Mở nhiều tệp](images/02-mo-nhieu-tep.png)

| Trạng thái | Ý nghĩa |
| --- | --- |
| ✅ **Sẵn sàng** | Mở và sửa được. |
| ⚠️ **Cần chuyển đổi** | Định dạng cũ (DOC/XLS/PPT), OpenDocument (ODT/ODS/ODP) hoặc tệp có macro (DOCM/XLSM/PPTM). Mở được — thành **bản sao** DOCX/XLSX/PPTX, xem phần *Mở tệp định dạng cũ* bên dưới. |
| 🔒 **Có bảo vệ** | Tệp đặt mật khẩu. DOC/XLS/PPT 97–2003 mật khẩu kiểu RC4 hiện **“Sẵn sàng · có mật khẩu”** và mở được khi bạn nhập mật khẩu (xem *Mở tệp định dạng cũ*); kiểu mật khẩu khác chưa hỗ trợ. |
| ❌ **Không mở được** | Tệp hỏng, sai cấu trúc, hoặc là tệp ZIP bị đổi đuôi. Thông báo nói rõ nguyên nhân và cách xử lý. |

Tệp có macro VBA vẫn mở được nhưng **macro không bao giờ được chạy**; ứng dụng cảnh báo rằng macro có thể không được giữ khi lưu.

### Mở tệp định dạng cũ (DOC, XLS, PPT, ODT, ODS, ODP)

Tệp Word/Excel/PowerPoint 97–2003, tệp OpenDocument (LibreOffice) và tệp Office có macro mở như tệp thường (Mở…, kéo thả, Open With). Ứng dụng **chuyển thành bản sao chưa đặt tên** dạng DOCX/XLSX/PPTX trong đúng trình biên tập; **tệp gốc không bao giờ bị ghi**. Dải thông báo phía trên cho biết tệp chuyển từ đâu, phần nào chuyển được và phần nào không. Bấm **Lưu** để chọn nơi lưu tệp mới.

| Tệp nguồn | Chuyển được (bộ chuyển có sẵn, không cần cài thêm) |
| --- | --- |
| ODT | Chữ, tiêu đề, đậm/nghiêng/gạch chân/màu/cỡ chữ/phông, căn lề, danh sách, bảng (kể cả ô gộp), ảnh, liên kết |
| ODS, XLS | Giá trị, công thức thông dụng (kể cả công thức dùng chung trong XLS), định dạng số và ngày, ô gộp, độ rộng cột, chữ đậm/nghiêng, nhiều sheet |
| ODP | Hộp chữ (vị trí, danh sách), ảnh, ghi chú người thuyết trình, cỡ slide |
| DOC | Chữ; đậm/nghiêng/gạch chân/cỡ chữ/phông/màu; căn lề, thụt lề, giãn dòng, sang trang trước đoạn; kiểu tiêu đề; danh sách; bảng (độ rộng cột, ô gộp ngang, **màu nền ô**); ảnh PNG/JPEG/BMP và **ảnh EMF/WMF** (giữ nguyên dạng ảnh vector); **các phần (section)** với khổ giấy, hướng dọc/ngang, lề; **đầu/chân trang** (mặc định, trang đầu khác, chẵn/lẻ, số trang); **chú thích cuối trang và cuối tài liệu** (kể cả ảnh bên trong chú thích); **ảnh nổi** (vị trí, kiểu bao chữ, nằm sau chữ), **hộp chữ** và **hình khối đơn giản** (chữ nhật, elip, đường thẳng, hình dựng sẵn — màu tô/viền, xoay, lật); **nhận xét** (tác giả, phạm vi chữ được nhận xét) — chưa giữ hình trong đầu/chân trang, hình tự do, hiệu ứng tô (chuyển màu, ảnh nền hình), ngày giờ của nhận xét |
| PPT | Vị trí và cỡ khung chữ; chữ có định dạng (đậm/nghiêng/gạch chân/cỡ/màu/phông, căn lề, gạch đầu dòng, **lề chữ trong khung**); ảnh PNG/JPEG/BMP/**EMF/WMF**; **xoay, lật**; hình dựng sẵn (thoi, mũi tên, sao, lưu đồ…), đường thẳng, **hình tự do**; **bảng** (ô gộp, màu ô); **biểu đồ** hiện bằng ảnh xem trước lưu trong tệp; **hình trang trí trên slide cái** (dải màu, logo, chữ cố định) và màu nền; ghi chú người thuyết trình — chưa giữ hiệu ứng, chuyển cảnh, biểu đồ dạng sửa được (chỉ là ảnh), **hình tùy biến dùng công thức** (hình dựng sẵn do LibreOffice lưu được nhận dạng lại đúng tên hình; hình khác tính công thức → đường viền thật, công thức hỏng hoặc không tin được thì vẽ gần đúng thành hình chữ nhật); **ngày, số trang, chân trang** của slide cái hiện trên từng slide (số trang là trường tự đánh số) |
| DOCM, XLSM, PPTM | Giữ nguyên toàn bộ, chỉ **gỡ macro** (ứng dụng không bao giờ chạy macro) |

- Nếu máy có **LibreOffice**, dải thông báo có nút **Chuyển lại bằng LibreOffice (chất lượng cao hơn)** — giữ được định dạng, ảnh, bố cục tốt hơn cho DOC/PPT. Tệp RTF, Word 6/95, Excel 5.0/95 chỉ mở được khi máy có LibreOffice. Không có LibreOffice thì bộ chuyển có sẵn vẫn chạy bình thường. Ứng dụng chạy LibreOffice với hồ sơ tạm chặn tải nội dung từ mạng và dừng hẳn nếu quá 2 phút.
- Công thức gọi web, DDE hay tệp ngoài (WEBSERVICE, HYPERLINK, DDE…) không được giữ — chỉ giữ giá trị; macro, ribbon tùy biến và liên kết mẫu bên ngoài trong tệp có macro bị gỡ.
- Công thức không dịch được (công thức mảng, tên vùng, liên kết tệp ngoài…) giữ **giá trị đã tính**; dải thông báo ghi số lượng.
- Tài liệu dùng phông cũ **.VnTime / VNI-Times** được báo để bạn dùng *Công cụ tiếng Việt* chuyển sang Unicode; phông chưa cài trên máy được liệt kê là *thiếu phông*.
- **Tệp có mật khẩu (DOC, XLS, PPT 97–2003):** ứng dụng hỏi *Mật khẩu mở tệp*; gõ sai thì báo và hỏi lại, bấm **Hủy** thì không mở gì. Bảng tính chỉ “bảo vệ chống sửa” (mật khẩu mặc định của Excel) mở thẳng không cần hỏi. Mật khẩu chỉ dùng cho lần mở đó, **không được lưu**. Bản sao lưu ra **không có mật khẩu** — dải thông báo nhắc điều này; hãy cẩn thận khi chia sẻ. Ảnh trong bản trình chiếu PPT có mật khẩu chưa giải mã được (bị bỏ, có ghi chú). Tệp DOCX/XLSX/PPTX hay ODF có mật khẩu chưa mở được.
- Tệp hỏng hoặc quá lớn báo lý do rõ ràng và không mở. Việc chuyển đổi và giải mã ảnh chạy trong một **tiến trình riêng** có giới hạn bộ nhớ và thời gian: tệp quá nặng chỉ làm dừng tiến trình đó (báo “quá lớn”/“quá thời gian”), cửa sổ ứng dụng và các tệp đang mở không bị ảnh hưởng.
- Dòng lệnh: `node taki/office.mjs cli convert bao-cao.xls bao-cao.xlsx` (luôn tạo tệp mới).

### Tệp gần đây, ghim và tìm kiếm

![Gần đây và tìm kiếm không dấu](images/03-gan-day-tim-khong-dau.png)

- **Tìm có dấu hoặc không dấu:** gõ `bao gia` vẫn tìm ra *Báo giá An Phát.docx*. Gõ có dấu thì chỉ khớp đúng dấu.
- **Lọc theo định dạng** bằng các nút DOCX/XLSX/PPTX/PDF/HTML/MD.
- **Ghim** (biểu tượng ghim) để tệp luôn ở nhóm *Đã ghim* trên đầu danh sách.
- Menu `···` của mỗi tệp: *Mở*, *Mở thư mục chứa*, *Ghim/Bỏ ghim*, *Bỏ khỏi danh sách* (chỉ bỏ khỏi danh sách, **không xóa tệp**).
- Tệp đã bị di chuyển hoặc xóa hiện chữ đỏ *Không tìm thấy tệp* kèm nút **Định vị lại** để chỉ cho ứng dụng vị trí mới.

---

## 4. Kho mẫu tiếng Việt

![Kho mẫu](images/04-kho-mau.png)

Bản P0 có ba mẫu: **Báo giá** (DOCX, có bảng tính tiền và thuế GTGT), **Thu chi** (XLSX, có công thức tổng và số dư lũy kế, định dạng VND và ngày dd/mm/yyyy), **Báo cáo tuần** (PPTX 16:9).

- Bấm **Sử dụng** để mở mẫu thành **bản sao chưa đặt tên** — mẫu gốc không bao giờ bị sửa.
- Dữ liệu trong mẫu là dữ liệu giả; hãy thay bằng thông tin của bạn rồi *Lưu*.

### Kho mẫu trực tuyến (P2 · TPL-01)

Kho mẫu có hai thẻ: **Có sẵn** (mẫu trong bản cài và mẫu bạn đã cài thêm) và **Trực tuyến** (mẫu từ danh mục do đơn vị của bạn hoặc nhà phát hành tin cậy công bố). TAKI không có máy chủ mẫu riêng — danh mục là tệp tĩnh đặt trên GitHub Pages, web nội bộ…

1. **Trực tuyến → Thêm danh mục**, dán địa chỉ `https://…/catalog.json`, bấm **Kiểm tra**.
2. Ứng dụng hiện tên danh mục và **dấu vân tay khóa ký** (8 nhóm 4 ký tự). Đối chiếu với nhà phát hành qua kênh khác (email nội bộ, điện thoại) rồi bấm **Tin khóa này và thêm**. Từ đó mọi bản cập nhật của danh mục phải ký bằng đúng khóa này. Nếu về sau khóa ký bị thay, ứng dụng báo đỏ **“Khóa ký đã thay đổi”** và bắt bạn xác nhận lại.

![Thêm danh mục mẫu: đối chiếu dấu vân tay khóa](images/102-kho-mau-them-danh-muc.png)

*Ảnh chụp với máy chủ thử chạy trên chính máy (`http://127.0.0.1`). Danh mục thật luôn dùng `https://`.*
3. Bấm **Cài** trên thẻ mẫu. Trước khi cài, ứng dụng kiểm: chữ ký danh mục → kích thước và mã SHA-256 của tệp → tệp đúng định dạng DOCX/XLSX/PPTX, không phải zip bất thường, **không chứa macro**. Sai một bước là không cài và báo lý do.
4. Mẫu đã cài hiện trong thẻ **Có sẵn** kèm tên danh mục; bấm **Sử dụng** như mẫu thường (mẫu có trường điền sẽ mở công cụ *Hồ sơ và điền mẫu*). Khi danh mục có phiên bản mới, thẻ mẫu hiện nút **Cập nhật**. **Gỡ** xóa mẫu khỏi máy — nút này có cả ở thẻ *Trực tuyến* lẫn thẻ *Có sẵn*, nên vẫn gỡ được khi danh mục đã bị bỏ, mất mạng hay tổ chức tắt kho trực tuyến.

![Thẻ Trực tuyến: lọc theo nhóm, ảnh xem trước, Cài / Sử dụng / Gỡ](images/103-kho-mau-truc-tuyen.png)

- Mất mạng (hoặc máy chủ lỗi tạm thời 5xx/429): thẻ Trực tuyến dùng bản danh mục đã xác thực lần trước và ghi rõ thời điểm. Nếu máy chủ trả về danh mục **chữ ký không khớp**, hoặc báo danh mục **không còn** (404/410), ứng dụng báo lỗi và **không** dùng bản cũ.
- Danh mục `https://` chỉ được trỏ tới tệp mẫu và ảnh `https://`, và không được trỏ vào máy trong mạng nội bộ (192.168.x.x, 10.x.x.x, `localhost`…).
- Danh sách danh mục được đồng bộ giữa các máy (mục 13 · Đồng bộ), nhưng **khóa đã tin thì không**: trên máy khác, danh mục hiện “chưa tin cậy” cho tới khi bạn bấm **Xác nhận dấu vân tay**.
- Tổ chức có thể tắt kho trực tuyến, chỉ định sẵn danh mục và khóa tin cậy (khi đó không cần bước 2), hoặc ẩn nút *Thêm danh mục* — xem `docs/QUAN_TRI_TO_CHUC.md`.

**Phát hành một danh mục (dành cho IT / người soạn mẫu)** — ví dụ dùng GitHub Pages:

```bash
node scripts/catalog.mjs keygen ~/khoa-mau/mau.key
```

Lệnh in khóa công khai (base64). Giữ tệp `mau.key` ngoài repo, có sao lưu; gửi khóa công khai cho IT để đưa vào `templates.trustedKeys` của chính sách, hoặc công bố dấu vân tay cho người dùng.

```bash
node scripts/catalog.mjs build ./kho-mau
```

Đặt các tệp `.docx/.xlsx/.pptx` trong `kho-mau/files/`; lệnh tạo (hoặc cập nhật) `kho-mau/catalog.json` với mã SHA-256 và kích thước. Sửa tên, nhóm, mô tả, `version` (tăng khi đổi mẫu), ảnh xem trước `preview` (PNG/JPEG ≤ 2 MB), và `fields` nếu mẫu có trường điền (cùng cấu trúc `taki/templates/manifest.json`). Sau mỗi lần sửa, chạy lại `build` rồi ký:

```bash
node scripts/catalog.mjs sign ./kho-mau/catalog.json ~/khoa-mau/mau.key
```

Đưa cả thư mục `kho-mau` (gồm `catalog.json`, `catalog.json.sig`, `files/`, ảnh xem trước) lên một repo GitHub, bật **Settings → Pages**; địa chỉ danh mục là `https://<tên>.github.io/<repo>/catalog.json`. Giới hạn: danh mục ≤ 1 MB, mỗi mẫu ≤ 20 MB, tối đa 500 mẫu; chỉ `https://`.

Trang **Công cụ** mở các công cụ *Công cụ tiếng Việt*, *Hồ sơ và điền mẫu*, *Đối soát và báo cáo* (xem mục 15) và liệt kê các tính năng nâng cao nằm trong từng trình biên tập.

![Trang Công cụ](images/05-cong-cu.png)

---

## 5. Văn bản (Word · DOCX)

![Soạn thảo văn bản](images/10-word-soan-thao.png)

**Thanh công cụ dạng ribbon** gồm bốn thẻ:

| Thẻ | Lệnh |
| --- | --- |
| **Trang đầu** | Dán/Cắt/Sao chép; phông chữ, cỡ chữ, tăng/giảm cỡ; **B** *I* <u>U</u> ~~S~~; màu chữ, tô sáng; căn trái/giữa/phải/đều; danh sách dấu chấm, đánh số; tăng/giảm lề; **Kiểu** (Văn bản thường, Tiêu đề, Đề mục 1–3…); Tìm, Thay. |
| **Chèn** | Bảng (thêm/xóa hàng cột, gộp/tách ô khi con trỏ trong bảng), ảnh (kèm chữ thay thế), ngắt trang, **Đầu trang/Chân trang**, **Số trang**, liên kết. |
| **Bố cục** | Khổ giấy (A4, Letter), hướng dọc/ngang, lề trang (có sẵn lề văn bản hành chính). |
| **Xem** | Bật/tắt *Dàn ý*, thu phóng, vừa chiều rộng, xuất PDF, in. |

- **Dàn ý** bên trái tự cập nhật theo các đề mục; bấm một mục để cuộn tới.
- Thanh trạng thái hiện **số trang, số từ, số ký tự**.
- Thu phóng không làm tài liệu bị đánh dấu là đã sửa.

### Mở tệp DOCX có sẵn và lưu đè

Khi bạn mở một tệp DOCX nhận từ đồng nghiệp rồi bấm **Lưu**, ứng dụng chỉ thay phần bạn đã sửa:

- **Đoạn, bảng, ảnh bạn không đụng tới** được giữ nguyên từng chi tiết như trong tệp gốc (phông, cỡ, màu, giãn dòng, thụt lề, đánh số, tô nền ô…).
- **Đoạn bạn sửa** vẫn giữ định dạng đoạn và định dạng chữ gốc: gõ thêm vào một đoạn Times New Roman 13 pt màu đỏ thì chữ mới cũng Times New Roman 13 pt màu đỏ. Nhấn Enter để tách đoạn thì đoạn mới thừa hưởng định dạng đoạn cũ.
- **Phần còn lại của tệp** giữ nguyên: kiểu (style), chủ đề phông, đầu trang/chân trang, nhiều section (trang dọc + trang ngang), chú thích cuối trang, nhận xét, thay đổi theo dõi ở đoạn chưa sửa.
- Trình soạn hiển thị cấu trúc và căn lề của tài liệu; phông/cỡ/màu gốc có thể hiển thị giản lược trên màn hình nhưng vẫn được giữ trong tệp khi lưu.

- Sửa đoạn có **bookmark** (đích của mục lục, tham chiếu chéo), **hộp văn bản, biểu đồ, SmartArt, đối tượng OLE**: các phần này được giữ lại đúng vị trí trong đoạn.
- **Chữ bên trong hộp văn bản** hiện thành khối xám ghi “Hộp văn bản · chỉ đọc”; nội dung hộp giữ nguyên khi lưu — muốn sửa chữ trong hộp, hãy dùng Word.
- Đổi danh sách chấm ↔ số, tăng/giảm cấp danh sách, bật/tắt trích dẫn được ghi lại đúng khi lưu. Bảng lồng trong bảng giữ định dạng.
- **Dán** (kể cả dán bản sao một đoạn của chính tài liệu) tạo nội dung mới; đoạn gốc vẫn giữ định dạng, ngắt section, bookmark của nó. Kéo-thả để di chuyển đoạn thì đoạn giữ định dạng gốc. Bản sao của đoạn có nhận xét hoặc chú thích cuối trang không lặp lại nhận xét/tham chiếu chú thích (Word không cho một nhận xét/chú thích có hai chỗ tham chiếu).
- **Lưu nhiều lần** (Lưu → sửa tiếp → Lưu, hoặc Lưu thành rồi sửa tiếp) đều giữ định dạng gốc như lần lưu đầu.
- **Tăng/giảm cấp** một mục của danh sách có sẵn giữ nguyên danh sách gốc: đánh số chạy tiếp (1. → a) → b)…) theo định dạng cấp của tệp, không tạo danh sách mới.
- **Bảng có ô gộp**: thêm/xóa hàng, cột, gộp/tách ô giữ lưới cột đúng, độ rộng bảng, nền/viền của các ô còn lại.
- **Điều khiển nội dung** (ô nhập của mẫu Word, có tên/thẻ): sửa chữ bên trong vẫn giữ ô điều khiển.
- **Khổ giấy riêng** (A5, Legal…): chỉ đổi lề thì khổ giấy giữ nguyên; đổi hướng giấy thì giữ kích thước, đổi chiều.

**Trường** (ngày, tham chiếu chéo, trộn thư MERGEFIELD, SEQ…) và **công thức** (Equation) trong đoạn hiện thành **ô nền xanh nhạt chỉ đọc**: sửa chữ quanh chúng thì khi lưu trường/công thức vẫn nguyên như tệp gốc; sao chép ô trong cùng tài liệu thì bản sao cũng là trường (như Word); ô dán từ tài liệu khác thành chữ thường. Trường HYPERLINK vẫn là liên kết bấm được, trường có hình (INCLUDEPICTURE) vẫn hiện hình — hai loại này, cùng trường có nhận xét hoặc chú thích bên trong, khi sửa đúng đoạn chứa nó sẽ thành liên kết/hình/chữ thường. Những gì **vẫn có thể mất khi bạn sửa đúng đoạn chứa nó**: trường trải nhiều đoạn (mục lục TOC) trở thành chữ thường. Thêm/bớt hàng, ô của một bảng thì hàng và ô mới dùng định dạng mặc định (thuộc tính bảng gốc vẫn giữ). Ứng dụng nhắc trước các trường hợp này khi mở tệp. Nếu tệp kết quả không hợp lệ vì một lỗi bất ngờ, ứng dụng **từ chối lưu** và báo lỗi — tệp gốc không bị ghi đè.

**Chèn trường và công thức mới.** Trên thẻ **Chèn**, nhóm *Trường & công thức*:

- **Trường ▾** → *Ngày hiện tại (DATE)*, *Giờ hiện tại (TIME)*, *Số trang (PAGE)*, *Tổng số trang (NUMPAGES)* chèn ngay tại con trỏ; *Trường trộn thư (MERGEFIELD)…* hỏi tên trường (ví dụ `HoTen` — chỉ chữ, số, gạch dưới, không dấu cách), *Đánh số tự động (SEQ)…* hỏi tên dãy (ví dụ `Bang`, `Hinh`). Ô trường hiện kết quả đã tính (ngày, giờ, số trang, «HoTen», số thứ tự); khi lưu thành trường thật của Word, Word tính lại khi mở tệp.
- **Công thức** mở hộp nhập LaTeX (trống) có xem trước; bấm *Áp dụng* để chèn. Công thức đứng riêng một đoạn được lưu thành công thức dạng khối (giữa dòng), còn nằm giữa chữ thì là công thức trong dòng.
- Bấm đúp ô trường/công thức vừa chèn để sửa; Ctrl+Z hoàn tác được.
- Trường trộn thư chèn bằng cách này cũng được *Trộn thư* nhận như trường trộn thông thường. Sao chép rồi dán ô trường/công thức tạo ô mới độc lập (sửa bản sao không ảnh hưởng bản gốc).

**Ảnh EMF/WMF** (ảnh vector của Office, thường là biểu đồ, sơ đồ) được vẽ lại ở nền sau khi mở tệp: lúc đầu ảnh hiện ô *Đang vẽ ảnh EMF/WMF…*, rồi tự thay bằng hình — trong lúc đó vẫn gõ, cuộn bình thường, và việc thay ảnh không làm tài liệu thành “chưa lưu”. Ảnh quá phức tạp (vẽ quá 1,5 giây) hiện ô *Ảnh EMF/WMF không hiển thị được*; tệp vẫn giữ ảnh gốc. Tài liệu có nhiều ảnh: ảnh chưa kịp vẽ trong lượt đầu (4 giây) được vẽ tiếp ở lượt sau, không bị coi là hỏng. Sao chép ảnh EMF/WMF sang ứng dụng khác thì ảnh đi kèm dạng hình vẽ (SVG); dán lại vào TAKI vẫn là ảnh EMF/WMF gốc. Sửa chữ trong đoạn có ảnh EMF/WMF rồi lưu thì ảnh gốc vẫn được giữ nguyên trong tệp (khi lưu, kích thước ảnh lấy theo khung ghi trong tệp ảnh).

### Đầu trang, chân trang và số trang

![Hộp thoại đầu trang và chân trang](images/108-word-dau-chan-trang.png)

- Bấm **Chèn → Đầu trang/Chân trang**, hoặc **bấm đúp** vào vùng đầu/chân trang trên khung trang. Nhấn **Esc** để đóng.
- Mỗi ô soạn là một **đoạn**, có căn **Trái/Giữa/Phải**, **Đậm**, *Nghiêng*, cỡ chữ riêng; xuống dòng trong ô là ngắt dòng trong đoạn. **Thêm đoạn** / **Xóa đoạn** để đổi số đoạn.
- **Chèn số trang** thêm `{Trang}`, **Chèn tổng số trang** thêm `{Tổng số trang}`. Ô **Mẫu nhanh** có sẵn “Trang 1”, “Trang 1/5”, “Trang 1 trên 5”…
- **Chèn → Số trang** mở thẳng phần chân trang.
- **Khác ở trang đầu**: trang bìa có đầu/chân trang riêng (hoặc để trống). **Khác trang chẵn và trang lẻ**: thêm ô cho trang chẵn.
- Tài liệu có nhiều section: chọn section ở đầu hộp thoại; section chưa đặt riêng dùng đầu/chân trang của section trước (như Word).
- Đầu/chân trang có **ảnh, bảng, hình, liên kết, tab vị trí**, trường khác số trang, hoặc **một đoạn có nhiều kiểu chữ khác nhau** được **giữ nguyên** và hiện chỉ đọc kèm lý do.
- Đầu/chân trang dùng chung giữa nhiều section: sửa ở một section sẽ tạo bản riêng cho section đó, các section khác giữ nguyên.
- Khung trang hiển thị đầu/chân trang với số trang thật (mờ ở chỗ chuyển trang). **Xuất PDF** và **In** (Ctrl+P) dựng từng section riêng: mỗi section giữ khổ và hướng giấy của nó (ví dụ phụ lục trang ngang), đầu/chân trang của chính section đó (kể cả trang đầu riêng, trang chẵn/lẻ), đánh số lại và kiểu số (1, i, I, a, A) nếu section đặt như vậy; section bắt đầu ở trang chẵn/lẻ được chèn trang trắng như Word. Bản **In** của tài liệu có đầu/chân trang hoặc nhiều section được gửi tới máy in dưới dạng ảnh từng trang (200 dpi; tài liệu dài hơn 40 trang 150 dpi, dài hơn 150 trang 110 dpi) để giống hệt bản PDF trên mọi hệ điều hành — cần chữ sắc nét tuyệt đối thì *Xuất PDF* rồi in tệp PDF. Trong lúc chuẩn bị bản in có thể bấm **Hủy**. Đầu/chân trang có **ảnh (logo) hoặc bảng** (ví dụ đầu trang 2 cột: logo bên trái, tên công ty bên phải) được hiện trong khung trang và in đầy đủ trong bản PDF/In; phần này chỉ đọc trong trình soạn và giữ nguyên trong tệp DOCX. Ảnh neo (logo đặt “trước chữ”, hình nền/hình mờ “sau chữ”) được đặt đúng vị trí theo trang; ảnh nằm sau chữ được vẽ **dưới** nội dung và không đẩy thân bài xuống; tab căn giữa/phải trong đầu trang (ví dụ “Tên công ty — giữa — Trang x”) và số trang của section (SECTIONPAGES) được hiện đúng. Chiều cao đầu/chân trang được đo thật khi dựng PDF (chữ xuống dòng, bảng cao) nên thân bài không bị đè. Ảnh EMF/WMF được vẽ lại (bản PDF/In chờ ảnh vẽ xong, tối đa vài giây); ảnh EMF/WMF không vẽ được và ảnh có kích thước điểm ảnh quá lớn (trên 40 triệu điểm) không in — ứng dụng nhắc khi xuất.
- Bản PDF/In của tệp mở từ Word: **danh sách số** in theo định dạng từng cấp của tệp (1. / a) / i. …, đếm liên tục như Word); **chú thích cuối trang** in ở **chân đúng trang có tham chiếu** (có đường kẻ phân cách; nội dung chú thích giữ đậm/nghiêng, xuống dòng, bảng, ảnh và danh sách số; chỉ trang có chú thích mới dành chỗ ở chân trang — các trang khác giữ nguyên lề; chú thích không đủ chỗ thì nối sang trang sau, hết tài liệu thì thêm trang nối tiếp có đủ đầu/chân trang; đánh số lại mỗi trang/mỗi section nếu tệp đặt như vậy, kể cả section liền mạch; dấu tùy chỉnh như “*” giữ nguyên; tham chiếu nằm trong liên kết không làm đứt liên kết; khi xuất bản cuối, tham chiếu trong đoạn đã xóa theo dõi không được in), **chú thích cuối tài liệu** in sau nội dung cuối (số i, ii… theo thiết lập của tệp). Đầu/chân trang cao hơn lề trên/dưới thì thân bài được đẩy xuống/lên như Word, không đè chữ. Xóa vắt qua ngắt section thì bản PDF tách section y như tệp DOCX lưu ra. Tài liệu trộn thư nhiều section giống nhau (hàng trăm thư) được gộp lại khi dựng PDF, giữ ngắt trang giữa các thư.

### Tìm và thay thế (có/không dấu)

![Tìm không dấu trong Word](images/11-word-tim-thay-khong-dau.png)

Nhấn `Ctrl+F` (tìm) hoặc `Ctrl+H` (thay). Gõ `dao tao` sẽ tìm thấy cả *đào tạo* và *ĐÀO TẠO*. **Thay tất cả** ghi rõ phạm vi (*toàn văn bản*) và chỉ tạo **một bước hoàn tác** — nhấn `Ctrl+Z` một lần là trả lại như cũ.

> **Lưu ý về độ trung thực:** khi mở một DOCX có sẵn, ứng dụng giữ cấu trúc (đề mục, danh sách, bảng, ảnh, đậm/nghiêng/gạch chân, liên kết) nhưng **phông, cỡ chữ, màu và khoảng cách gốc có thể không được giữ khi lưu đè**. Header/footer, nhận xét và theo dõi thay đổi chưa được hỗ trợ. Ứng dụng luôn hiện cảnh báo ở đầu tài liệu và hỏi lại trước khi lưu đè — khi cần giữ nguyên tệp gốc, hãy dùng **Lưu bản sao**.

---

## 6. Bảng tính (Excel · XLSX) và nhập CSV

![Bảng tính](images/20-excel-bang-tinh.png)

### Thao tác cơ bản

- **Hộp tên** (góc trái thanh công thức): gõ `B12` hoặc `C9:C14` rồi Enter để nhảy tới ô/vùng.
- **Thanh công thức** với nút ✕ (hủy), ✓ (xác nhận), *fx*. Gõ `=` để nhập công thức; khi đang gõ công thức, bấm vào ô khác để chèn tham chiếu.
- Gõ trực tiếp vào ô, `F2` hoặc nhấp đúp để sửa; `Enter`/`Tab` để đi tiếp; `Ctrl + mũi tên` để nhảy tới cuối vùng dữ liệu; `Ctrl+D` điền xuống.
- Kéo **ô vuông nhỏ ở góc vùng chọn** để điền tiếp chuỗi số.
- Dán nhiều ô từ Excel/Google Sheets: cả lần dán là **một bước hoàn tác**.
- Thanh trạng thái hiện **Trung bình · Số lượng · Tổng** của vùng chọn theo định dạng Việt Nam.

### Số, tiền, ngày theo kiểu Việt Nam

- Gõ `1.250.000` → số 1250000; `12,5%` → 0,125; `15/01/2026` → ngày 15 tháng 1.
- **Mã có số 0 ở đầu** (mã đơn, SKU, điện thoại như `00027`) **được giữ nguyên dạng chữ**.
- Chọn định dạng hiển thị ở ô *Số*: Chung, Số `1.234`, **VND ₫**, `%`, Ngày `dd/mm/yyyy`, Văn bản. Đổi định dạng chỉ đổi cách hiển thị, không đổi giá trị.

### Công thức

Hỗ trợ SUM, AVERAGE, IF, SUMIF/SUMIFS, COUNT/COUNTIF(S), VLOOKUP/HLOOKUP, INDEX/MATCH, XLOOKUP, ROUND, MAX/MIN, TEXTJOIN và nhiều hàm khác, tham chiếu sang sheet khác và tên định nghĩa (named range). Lỗi hiển thị đúng như Excel: `#DIV/0!`, `#REF!`, `#VALUE!`, `#NAME?`. Hàm chưa hỗ trợ **giữ nguyên công thức và giá trị đã lưu trong tệp**, ô được đánh dấu *Chưa tính lại*.

Chèn/xóa hàng cột, sắp xếp, đổi tên sheet đều tự cập nhật tham chiếu trong công thức.

### Sheet, cố định, lọc, sắp xếp

- Thanh sheet ở dưới: thêm (`+`), nhấp đúp để đổi tên, chuột phải để nhân bản/xóa/di chuyển. Sheet ẩn được giữ nguyên; sheet bị bảo vệ mở ở chế độ chỉ xem.
- **Cố định hàng/cột** (thẻ *Xem*), **Sắp xếp A→Z / Z→A** (hỏi lại phạm vi và dòng tiêu đề, hoàn tác được), **Lọc** theo giá trị hoặc theo chữ chứa trong ô.

### PivotTable (bảng tổng hợp)

1. Chọn một ô trong bảng dữ liệu (hàng đầu là tiêu đề, mọi cột có tên) → **Chèn → PivotTable**. Vùng nguồn tự mở rộng tới cả bảng; sửa được trong ô *Vùng nguồn*.
2. Tích trường trong danh sách: cột chữ vào **Hàng**, cột số vào **Giá trị** (Tổng). Kéo thả trường giữa **Bộ lọc / Cột / Hàng / Giá trị**, hoặc dùng ô chọn vùng cạnh mỗi trường (dùng được bằng bàn phím); ↑ ↓ đổi thứ tự.
3. Trường giá trị: chọn **Tổng, Đếm, Trung bình, Nhỏ nhất, Lớn nhất**. Cột ngày ở Hàng/Cột: **nhóm theo năm, quý hoặc tháng**. Bộ lọc: bấm “Tất cả ▾” để chọn mục.
4. Tùy chọn: tổng phụ, tổng cộng hàng/cột, sắp xếp theo nhãn hoặc theo giá trị, **Tự làm mới khi nguồn đổi**. Phần **Xem trước** cập nhật ngay.
5. Đặt ở **Trang tính mới** (mặc định, trang “Bảng tổng hợp”) hoặc **Tại ô** (ví dụ `'Báo cáo'!A3`). Nếu vùng đặt đè lên dữ liệu, ứng dụng hỏi trước.

![Tạo PivotTable](images/109-excel-pivottable.png)

- Như Excel: không chèn/xóa hàng, cột cắt ngang PivotTable (chèn/xóa trước hoặc sau nó thì được); xóa trọn các hàng/cột chứa PivotTable thì xóa luôn PivotTable. Chèn/xóa cột trong vùng nguồn tự cập nhật trường; trường nằm trong cột bị xóa được bỏ kèm thông báo.
- Bộ lọc nhiều mục ghi lại các mục **bị ẩn**, nên mục mới xuất hiện sau khi sửa nguồn vẫn được tính (như Excel); mục chọn riêng không còn thì bộ lọc trở về *(Tất cả)*.
- Ô trong PivotTable không sửa trực tiếp được. Chọn một ô của PivotTable rồi **Chèn → PivotTable** (hoặc chuột phải → *Sửa PivotTable…*) để đổi cấu hình; **Dữ liệu → Làm mới PivotTable** tính lại sau khi sửa nguồn. Thanh trạng thái hiện tên PivotTable khi ô đang chọn nằm trong nó. Mọi thao tác hoàn tác được.
- Như Excel: mục chữ không phân biệt hoa/thường (“Hà Nội” và “hà nội” là một), ô trống thành mục **(trống)**, ô chữ trông như số (“1.250.000”) **không được cộng** — ứng dụng cảnh báo số ô này; dùng **Dữ liệu → “→ Số”** để chuyển.
- Khi lưu, PivotTable được ghi thành **PivotTable Excel thật** (Excel và LibreOffice nhận ra, làm mới được), đồng thời các số đã tính được ghi vào ô để trình đọc không làm mới vẫn thấy kết quả.
- Mở tệp có PivotTable: PivotTable thuộc phạm vi hỗ trợ sửa được như trên; PivotTable dùng nguồn ngoài, bộ lọc nhãn/giá trị/top 10… được **giữ nguyên khi lưu** và chỉ xem.
- **Định dạng có điều kiện dạng hình:** *Trang đầu → Định dạng có điều kiện* → quy tắc *Thanh dữ liệu* (màu, tô đặc/chuyển màu, viền, màu số âm, trục, mốc nhỏ/lớn nhất) hoặc *Bộ biểu tượng* (20 bộ, mốc ≥/>, đảo thứ tự, chỉ hiện biểu tượng); nút *Sửa* nạp lại quy tắc có sẵn.
- **Trường tính toán:** trong hộp thoại PivotTable, mục *Trường tính toán* — đặt tên và công thức trên tên trường nguồn (vd. `='Doanh thu'/SL`; tên có dấu cách đặt trong nháy đơn). Công thức áp lên **tổng** của từng nhóm như Excel; lỗi công thức báo ngay. Lưu thành trường tính toán thật của Excel. Lưu ý LibreOffice: khi mở tệp, LibreOffice dựng lại PivotTable và **bỏ cột trường tính toán** (chưa hỗ trợ); các cột giá trị khác vẫn đúng. Cần số cố định cho người dùng LibreOffice thì chép vùng kết quả và dán giá trị sang trang khác.
- **Hiển thị giá trị dạng:** mỗi trường Giá trị chọn % tổng chung, % tổng hàng, % tổng cột, chênh lệch so với, % chênh lệch so với (chọn trường gốc và mục gốc / mục trước / mục sau), lũy kế theo trường. Excel và LibreOffice tính lại giống TAKI. PivotTable từ Excel ở dạng gọn hoặc có định dạng riêng được giữ nguyên văn khi Làm mới (Excel/LibreOffice tính lại khi mở); chỉ khi bạn Sửa PivotTable thì nó mới được dựng lại theo bố cục dạng bảng của TAKI.
- Khi lưu, tệp chứa đúng PivotTable như lần vẽ gần nhất trên trang tính; nếu đã sửa nguồn sau đó, hãy Làm mới trước khi lưu.

### Nhập CSV (ba bước)

Mở một tệp `.csv`/`.tsv`, hoặc chọn *Dữ liệu → Nhập CSV* trong một bảng tính đang mở.

**Bước 2 — Thiết lập dữ liệu:** chọn dấu phân cách, bảng mã (UTF-8, UTF-8 BOM, UTF-16, Windows-1258…), dòng đầu là tiêu đề, và **kiểu của từng cột** (Văn bản, Số, Số nguyên VND, Ngày dd/MM/yyyy, Ngày MM/dd/yyyy, Bỏ qua). Ứng dụng tự gợi ý; cột có số 0 ở đầu được gợi ý là Văn bản.

![Nhập CSV bước 2](images/21-nhap-csv-buoc-2.png)

**Bước 3 — Xem trước và nhập:** so sánh *Dữ liệu nguồn* với *Dữ liệu sau khi phân tích*. Khi có giá trị **mơ hồ** (ví dụ `01/04/26` có thể là 1/4 hoặc 4/1, `350.000` có thể là ba trăm năm mươi nghìn hoặc 350), ứng dụng nêu rõ và yêu cầu bạn tích xác nhận trước khi nhập.

![Nhập CSV bước 3](images/22-nhap-csv-buoc-3.png)

Sau khi nhập, ứng dụng báo số dòng đã nhập và các **dòng lỗi** (đúng số dòng trong tệp gốc, đúng cột, lý do) — có thể đưa dòng lỗi sang sheet riêng *Dòng lỗi*. Cột được tự giãn theo nội dung.

![Sau khi nhập CSV](images/23-csv-sau-khi-nhap.png)

Tệp CSV khi lưu sẽ được lưu thành **XLSX** (ứng dụng hỏi tên tệp mới, tệp CSV gốc giữ nguyên). Muốn ra CSV, dùng *Xuất… → CSV* (UTF-8 có BOM, cảnh báo nếu sheet có công thức hoặc ô có thể bị hiểu nhầm là công thức).

---

## 7. Trình chiếu (PowerPoint · PPTX)

![Chỉnh sửa slide](images/30-powerpoint-chinh-sua.png)

- **Cột hình thu nhỏ** bên trái: bấm để chọn, `Shift`/`Ctrl` để chọn nhiều, kéo để đổi thứ tự (hoặc `Alt + ↑/↓`). Các nút dưới cùng: nhân bản, ẩn/hiện, xóa, lên/xuống; **+ Thêm slide**.
- **Khung slide**: bấm chọn đối tượng — khung xanh có 8 tay nắm đổi kích thước và tay nắm tròn để xoay. Kéo để di chuyển (có đường gióng bắt dính), phím mũi tên để dịch từng chút, `Delete` để xóa.
- **Nhấp đúp** vào hộp chữ để sửa trực tiếp (an toàn khi gõ Telex/VNI); `Esc` để thoát.
- Thẻ **Trang đầu**: phông, cỡ, **B** *I* <u>U</u> ~~S~~, màu, căn lề, danh sách; **Hình dạng ▾**, **Hình ảnh**, **Văn bản** để chèn đối tượng mới (đối tượng mới tự đặt vào chỗ trống).
- **Bảng Định dạng** bên phải gồm ba thẻ: *Văn bản* (phông, căn ngang/dọc, giãn dòng, khoảng cách đoạn), *Hình dạng* (màu nền, viền), *Sắp xếp* (thứ tự lớp, căn/phân bố nhiều đối tượng, vị trí X/Y và kích thước theo cm).
- Nhóm và SmartArt có sẵn trong tệp hiển thị dạng khung giữ chỗ và **được giữ nguyên khi lưu**. Biểu đồ sửa được dữ liệu (mục 15); bảng sửa được như dưới đây.

### Bảng trong slide

- **Chèn bảng:** thẻ **Chèn → Bảng ▾**, rê chuột trên lưới để chọn số hàng × cột rồi bấm. Bảng mới có hàng tiêu đề tô màu nhấn của chủ đề, con trỏ đặt sẵn ở ô đầu tiên để gõ ngay.
- **Chọn ô:** bấm vào bảng để chọn cả bảng; bấm tiếp vào một ô để chọn ô đó. Giữ `Shift` khi bấm (hoặc `Shift + mũi tên`) để chọn nhiều ô. Khi đã chọn ô, phím mũi tên chuyển giữa các ô, `Delete` xóa chữ trong các ô đang chọn (bảng vẫn giữ), `Esc` bỏ chọn ô.
- **Gõ chữ trong ô:** **nhấp đúp** vào ô (hoặc chọn ô rồi nhấn `Enter`/`F2`). `Tab` / `Shift+Tab` sang ô kế/ô trước — `Tab` ở ô cuối cùng thêm một hàng mới; mũi tên ở đầu/cuối nội dung ô sang ô bên cạnh; `Esc` thoát. Gõ Telex/VNI an toàn: phím tắt không chạy khi bộ gõ đang soạn chữ. Mỗi lần rời một ô là một bước hoàn tác (`Ctrl+Z`).
- **Định dạng chữ trong ô:** dùng thẻ **Trang đầu** hoặc bảng **Định dạng** bên phải như với hộp chữ — đậm, nghiêng, cỡ, màu, phông, căn lề áp cho chữ đang chọn (khi đang gõ) hoặc cho mọi ô đang chọn.
- Khi chọn bảng, thẻ ngữ cảnh **Bảng** xuất hiện:
  - **Hàng và cột:** *Chèn hàng trên/dưới*, *Chèn cột trái/phải* (hàng/cột mới mang định dạng hàng/cột bên cạnh; chèn vào giữa vùng ô gộp thì vùng gộp tự nới ra), *Xóa hàng*, *Xóa cột*, *Xóa bảng*.
  - **Gộp ô / Tách ô:** gộp vùng ô đang chọn (nếu vùng cắt qua một ô đã gộp, ứng dụng tự mở rộng vùng như PowerPoint; chữ của các ô được nối vào ô đầu); tách ô đã gộp thành các ô riêng.
  - **Nền và viền ô:** màu nền, *Không tô*, màu viền với *Viền mảnh / Viền đậm / Bỏ viền*.
  - **Căn trong ô:** căn trái/giữa/phải và căn dọc *Trên/Giữa/Dưới*.
- **Đổi độ rộng cột / chiều cao hàng:** rê chuột lên đường chia giữa hai cột (hoặc dưới mỗi hàng) đến khi con trỏ đổi hình, rồi kéo. Kéo tay nắm của khung bảng thì mọi cột/hàng co giãn theo. Di chuyển bảng bằng nút **✥** ở góc trên bên trái khung chọn.
- **Lưu không mất dữ liệu:** khi lưu đè tệp có sẵn, chỉ những ô bạn sửa được ghi lại; ô, hàng, cột không đụng tới giữ nguyên từng chi tiết trong tệp gốc (kể cả thuộc tính lạ do phần mềm khác thêm vào), kiểu bảng gốc (*Table Style*) được giữ.
- **Kiểu bảng:** tab *Bảng* → nhóm *Kiểu bảng* (hàng nhanh hoặc *Tất cả kiểu ▾*: 70 kiểu dựng sẵn của Office và kiểu riêng trong tệp); *Tùy chọn kiểu bảng*: Hàng tiêu đề, Hàng tổng, Hàng xen kẽ, Cột đầu, Cột cuối, Cột xen kẽ. Áp kiểu bỏ nền/viền đặt tay trên ô (giữ định dạng chữ), như PowerPoint.
- **Dán bảng/đối tượng/slide sang bản trình chiếu khác** (Ctrl+C ở tệp này, Ctrl+V ở tab tệp kia — kể cả cửa sổ hoặc lần mở Taki khác; với slide thì chép/dán ở thanh slide bên trái): giữ nguyên diện mạo — nếu theme khác hoặc tệp đích không có kiểu bảng đó, màu kiểu được ghi thành nền/chữ/viền trực tiếp. Video/âm thanh và hiệu ứng “chỉ xem” không mang sang tệp khác. Dán từ PowerPoint hoặc trình duyệt: hình được chèn thành **ảnh**. Nút *Dán* trên ruy-băng đọc bảng tạm hệ thống như Ctrl+V (đối tượng Taki từ cửa sổ/lần mở khác, ảnh, chữ thành hộp chữ); khi đang sửa chữ trong khung, nút chỉ chèn chữ thuần. Nút không dán khi đang trình chiếu hoặc có hộp thoại mở; nội dung quá lớn thì có thông báo.
- **Hoạt ảnh:** chọn đối tượng → tab *Hoạt ảnh* → bấm hiệu ứng Vào/Nhấn mạnh/Thoát (Xuất hiện, Mờ dần, Bay vào, Quét, Thu phóng, Nhịp đập, Xoay tròn, Phóng to). Nút **Xem trước** chạy thử hoạt ảnh của slide ngay trên vùng soạn (bấm lại để dừng). Trong ngăn: *Bắt đầu → Khi bấm vào hình…* rồi chọn *Hình kích hoạt* — khi trình chiếu, bấm vào hình đó mới chạy hiệu ứng (ngăn hiện ⚡); ô *Theo đoạn văn* tách hiệu ứng của khung chữ thành mỗi đoạn một lần bấm. *Chạy chữ*: **Theo đoạn** (cả khung/đoạn cùng lúc), **Theo từ** hoặc **Theo chữ cái** — mỗi từ/chữ chạy hiệu ứng lần lượt, cách nhau *Trễ giữa các từ/chữ* (% thời lượng; tệp PowerPoint dùng giây, hoặc hiệu ứng Xuất hiện, thì sửa bằng giây — mặc định 0,05 giây). Khung có hơn 2000 từ/chữ thì chạy theo đoạn. Chữ cái tiếng Việt có dấu luôn đi liền với dấu. Chữ chỉ được tách lúc trình chiếu/xem trước, nội dung khung chữ không đổi. *Ngăn hoạt ảnh* liệt kê theo thứ tự với số lần bấm: đổi thứ tự (↑/↓), xóa, chọn Bắt đầu (Khi bấm / Cùng hiệu ứng trước / Sau hiệu ứng trước), hướng, thời lượng, độ trễ. Khi trình chiếu (và chế độ người thuyết trình), mỗi lần bấm/→ chạy bước kế; ← lùi một bước. Hiệu ứng khác từ PowerPoint giữ nguyên trong tệp, hiện “chỉ xem” nhưng vẫn **phát khi trình chiếu** nếu là đường chuyển động, xoay, phóng/thu, đổi màu, có lặp/tự đảo chiều hoặc âm thanh nhúng (âm thanh phát khi bạn bấm/nhấn phím chuyển bước). Xem trước cũng phát âm thanh nhúng và dừng âm thanh khi xem trước dừng (bấm lại, đổi slide, đổi tab).

### Trình chiếu

Thẻ **Trình chiếu** → *Từ đầu* (`F5`) hoặc *Từ slide hiện tại* (`Shift+F5`).

![Trình chiếu](images/31-trinh-chieu.png)

Điều hướng bằng `→`, `Space`, `Page Down`, bấm chuột (tiến) và `←`, `Page Up` (lùi); gõ số slide rồi `Enter` để nhảy; `Esc` để thoát. Slide ẩn được bỏ qua. Thanh điều khiển ở giữa đáy màn hình tự ẩn khi không di chuột.

---

## 8. PDF: đọc, chú thích, tổ chức trang

![Đọc PDF](images/40-pdf-doc-chu-thich.png)

- **Đọc:** thanh bên có *Hình thu nhỏ*, *Dấu trang (mục lục)* và *Chú thích*; ô số trang, thu phóng (vừa chiều rộng, vừa trang). Trang chỉ được dựng khi cuộn tới, nên PDF hàng trăm trang vẫn mở nhanh.
- **Tìm** có/không dấu trên toàn bộ tài liệu. Trang **không có lớp chữ** (bản scan) được báo rõ — dùng **OCR** (mục 15) để nhận dạng chữ.
- **Chú thích** (thanh công cụ): *Chọn*, *Di chuyển*, **Bút đánh dấu ▾** (tô sáng hoặc gạch chân đoạn chữ đã chọn, 5 màu), **Ghi chú** (bấm vào trang để đặt), **Hình** (khung chữ nhật), **Bút** (vẽ tay), **Xóa**. Chú thích được ghi thành **chú thích PDF thật**, mở bằng Adobe Reader, Foxit hay trình duyệt vẫn thấy.
- **Sửa nội dung** (thanh công cụ): sửa chữ và ảnh **có sẵn** trong trang — xem mục dưới.

### Sửa chữ và ảnh có sẵn trong PDF

Bấm **Sửa nội dung**: các đoạn chữ và ảnh của trang hiện tại hiện khung viền đứt.

- **Sửa chữ:** bấm một đoạn chữ → ô sửa hiện sẵn nội dung → gõ (bộ gõ Telex/VNI dùng bình thường) → `Enter` hoặc **Áp dụng**. Nếu phông gốc có đủ ký tự, chữ được viết lại bằng chính phông đó; nếu không (thường gặp: phông Helvetica/Times không dấu, phông nhúng một phần) đoạn đó được viết lại bằng **phông thay thế Liberation Sans** (có đủ tiếng Việt), **cùng vị trí và cỡ chữ** — ứng dụng báo rõ khi việc này xảy ra. Xóa hết chữ trong ô hoặc bấm **Xóa chữ** để xóa đoạn.
- **Ảnh:** bấm ảnh → **Thay ảnh…** (PNG/JPEG, đặt vừa khung cũ, giữ tỉ lệ), **Xóa ảnh**, kéo ảnh để **di chuyển**, kéo ô vuông ở góc dưới phải để **đổi kích thước**.
- Thay đổi được ghi **thật** vào nội dung trang (chữ cũ bị xóa khỏi tệp, không bị che bằng lớp phủ); phần còn lại của trang giữ nguyên. Mỗi lần sửa là một bước **Hoàn tác**. Nên dùng **Lưu bản sao** để giữ tệp gốc.
- **Thêm chữ mới:** bấm **Thêm chữ** trên dải thông báo → bấm vào chỗ cần đặt trên trang → gõ chữ (Enter xuống dòng), chọn phông (*Liberation Sans* hoặc *JetBrains Mono*), cỡ, màu, căn lề → **Thêm chữ** (hoặc `Ctrl+Enter`). Chữ tự xuống dòng trong bề rộng khung, được nhúng phông nên chép/tìm kiếm được. Bấm khung chữ đã thêm để sửa nội dung/định dạng, kéo để di chuyển, kéo góc dưới phải để đổi bề rộng, hoặc **Xóa khung chữ** — kể cả sau khi lưu và mở lại tệp.
- **Thêm ảnh mới:** bấm **Thêm ảnh** → bấm vào chỗ cần đặt → chọn tệp PNG/JPEG; ảnh giữ tỉ lệ, kéo để di chuyển/đổi kích thước, **Xóa ảnh** để bỏ.
- **Chữ/ảnh trong nhóm đối tượng (Form XObject):** sửa như bình thường; trang đang sửa nhận một bản sao riêng của nhóm nên các trang khác dùng chung nhóm không bị đổi.
- **Phông Type3** (chữ vẽ bằng lệnh): không sửa tại chỗ được; muốn sửa, tích ô đồng ý **viết lại bằng phông thay thế** — chữ mới cùng vị trí và cỡ nhưng hình dáng khác bản gốc.
- PDF có **chữ ký số** được cảnh báo trước (chữ ký sẽ mất hiệu lực); PDF **mã hóa** hoặc cấm sửa thì nút bị tắt kèm lý do.
- Giới hạn: nhóm đối tượng **lồng trong nhóm** chưa sửa được (ứng dụng báo số nhóm); một nhóm đặt nhiều lần trên **cùng trang** thì sửa sẽ đổi mọi vị trí trên trang đó; khi sửa tại chỗ, khoảng chỉnh chữ (kerning) trong đoạn bị bỏ và chữ phía sau trên **cùng dòng** có thể xê dịch nếu đoạn mới dài/ngắn hơn; ảnh nội tuyến chỉ xóa/di chuyển được; chữ thêm mới chỉ dùng 2 phông đóng gói và nằm ngang theo trang chưa xoay.

### Tổ chức trang

Bấm **Tổ chức trang** để chuyển sang lưới trang:

![Tổ chức trang PDF](images/41-pdf-to-chuc-trang.png)

- Chọn trang (`Ctrl` để chọn nhiều, `Shift` để chọn liên tiếp), rồi **Xoay trái/phải**, **Xóa trang**, kéo để **sắp xếp lại** (hoặc `Alt + ←/→`).
- **Trích trang**: lưu các trang đã chọn thành một PDF mới. **Tách**: chia tài liệu thành hai tệp. **Gộp**: ghép thêm một PDF khác vào cuối.
- Liên kết nội bộ và mục lục được giữ đúng khi sắp xếp; PDF có **chữ ký số hoặc biểu mẫu** sẽ được cảnh báo trước khi thay đổi (chữ ký sẽ mất hiệu lực).
- Mọi thay đổi chỉ ghi vào tệp khi bạn **Lưu** hoặc **Lưu bản sao**.

### Mở ảnh chụp, ảnh scan thành PDF

Mở trực tiếp tệp ảnh **PNG, JPG/JPEG, WebP, GIF, BMP, TIFF** (Mở…, kéo thả, hoặc “Mở bằng”). Ảnh được ghép thành **một PDF mới chưa đặt tên**, mỗi ảnh một trang, để OCR, chú thích, che dữ liệu như PDF thường. Tệp ảnh gốc chỉ được đọc, không bị sửa.

- **Chọn nhiều ảnh cùng lúc** → một PDF nhiều trang, theo thứ tự đã chọn (hộp *Mở nhiều tệp* ghi “Cần chuyển đổi” cho ảnh).
- **Đúng hướng và kích thước:** ảnh chụp điện thoại được xoay theo thông tin hướng (EXIF); khổ trang lấy theo độ phân giải (DPI) ghi trong ảnh — ảnh scan 300 dpi khổ A4 ra đúng trang A4. Ảnh không ghi DPI, hoặc ảnh lớn ghi 72/96 dpi mặc định (ảnh điện thoại, máy ảnh), được thu vừa khổ A4.
- PNG và JPEG thường được đặt nguyên vào PDF (không nén lại). WebP, GIF, BMP, **ảnh động** (chỉ lấy khung đầu) và JPEG kiểu hiếm được chuyển sang PNG trong một cửa sổ ẩn cô lập, không có mạng; ảnh rất lớn được thu còn khoảng 40 triệu điểm ảnh, giữ nguyên khổ trang.
- Việc đọc và ghép ảnh chạy ngoài luồng chính của ứng dụng — ảnh lớn hoặc hỏng không làm treo cửa sổ.
- **TIFF** (kể cả fax **nhiều trang**, nén CCITT G3/G4, LZW, PackBits, Deflate, **JPEG**; ảnh 1 bit, xám, màu, bảng màu, CMYK; lưu xen kẽ hoặc **từng kênh màu riêng (planar)**): mỗi trang TIFF thành một trang PDF; ảnh đen trắng được giữ 1 bit nên tệp nhỏ. Chưa hỗ trợ BigTIFF và TIFF nén JPEG kiểu cũ (nén 6) — ứng dụng báo rõ. Ảnh lớn hơn 100 triệu điểm ảnh (kể cả khung ảnh GIF lớn hơn khung khai báo) bị từ chối trước khi giải mã; một lần mở tối đa 200 ảnh, tổng 600 triệu điểm ảnh và 1 GB.
- Sau khi mở, bấm **OCR** → chọn *PDF tìm kiếm được (bản sao)* để có PDF tìm và sao chép chữ được.

---

## 9. Trang web HTML

![Mã HTML và xem trước](images/50-html-ma-va-xem-truoc.png)

- Ba chế độ: **Mã nguồn**, **Chia đôi**, **Xem trước**. Xem trước tự làm mới sau 0,3 giây; nút **Chạy xem** để làm mới ngay.
- Chọn khung xem: **Máy tính để bàn (1024 px)**, **Máy tính bảng (768 px)**, **Điện thoại (375 px)**.
- **Định dạng** tự căn lề mã (một bước hoàn tác).
- **An toàn:** script trong tệp **không bao giờ chạy**, tài nguyên ngoài (ảnh/CSS trên mạng) bị chặn và được liệt kê ở dải thông báo màu xanh. Mã nguồn của bạn không bị thay đổi.
- Lưu giữ nguyên bảng mã UTF-8, BOM và kiểu xuống dòng (LF/CRLF) của tệp. Xuất được sang **PDF** và **DOCX**.

---

## 10. Ghi chú Markdown

![Markdown chia đôi](images/51-markdown-chia-doi.png)

- Hỗ trợ GFM: đề mục, danh sách, **danh sách việc** `- [ ]`, trích dẫn, **bảng**, khối mã, liên kết, ảnh.
- **Dàn ý** bên trái (thu gọn được) — bấm để nhảy tới đề mục ở cả mã và bản xem trước; bật/tắt **cuộn đồng bộ**.
- Thanh công cụ chèn nhanh: đề mục, đậm, nghiêng, mã, liên kết, việc cần làm, ảnh, bảng, danh sách, trích dẫn — mỗi lần chèn là một bước hoàn tác.
- Thanh trạng thái: kích thước, số từ, dòng/cột, bảng mã, kiểu xuống dòng.
- Xuất **HTML độc lập** (không phụ thuộc CDN), **DOCX**, **PDF** (A4, lề 2 cm).

---

## 11. Lưu, Lưu thành, Lưu bản sao, Xuất và In

| Lệnh | Khi nào dùng | Tab sau đó trỏ tới |
| --- | --- | --- |
| **Lưu** (`Ctrl+S`) | Ghi đè tệp đang mở. Tài liệu chưa có tên hoặc khác định dạng (ví dụ CSV → XLSX) sẽ tự chuyển thành *Lưu thành*. | Tệp cũ |
| **Lưu thành…** (`Ctrl+Shift+S`) | Lưu sang tên/thư mục mới và **tiếp tục làm việc trên tệp mới**. | Tệp mới |
| **Lưu bản sao…** | Ghi một bản sao nhưng **vẫn làm việc trên tệp cũ** (tab vẫn còn dấu *chưa lưu* nếu chưa lưu tệp cũ). | Tệp cũ |

**Cách lưu an toàn:** ứng dụng ghi ra tệp tạm cùng thư mục, kiểm tra kích thước, rồi mới thay tệp đích. Nếu đĩa đầy, mất quyền ghi hay tệp đang bị chương trình khác khóa, **tệp gốc và bản nháp đều được giữ nguyên** và ứng dụng báo rõ lý do.

### Xuất tệp

Bấm **Xuất…** trên thanh lệnh chung:

![Xuất tệp](images/60-xuat-tep.png)

- Chọn định dạng ở cột trái (tùy trình biên tập: PDF, HTML, MD, DOCX, CSV…), đặt tên tệp, tùy chọn *Mở tệp sau khi xuất*. Với PDF có **xem trước trang in** ở cột phải.
- Bản xuất được chốt tại thời điểm bấm — sửa tiếp trong lúc xuất không làm lẫn nội dung; **tệp nguồn không bị thay đổi**.
- **Hàng đợi xuất** liệt kê các lần xuất trong phiên, trạng thái và nút mở thư mục.

![Hàng đợi xuất](images/61-hang-doi-xuat.png)

`Ctrl+Shift+E` xuất PDF ngay; `Ctrl+P` mở hộp thoại in của hệ điều hành.

### Đóng tài liệu chưa lưu

![Hỏi lưu khi đóng](images/62-dong-tab-chua-luu.png)

Chọn **Lưu**, **Không lưu** hoặc **Hủy** (giữ nguyên tab và trạng thái). Khi thoát ứng dụng mà còn tài liệu chưa lưu, bạn có thể *Quay lại để lưu*, *Thoát và giữ bản nháp phục hồi*, hoặc *Thoát và bỏ thay đổi*.

---

## 12. Tự phục hồi bản nháp và xung đột tệp

### Bản nháp phục hồi

Khi tài liệu có thay đổi chưa lưu, ứng dụng định kỳ (mặc định 15 giây, chỉ lúc bạn tạm ngừng gõ) ghi **bản nháp riêng** trong thư mục dữ liệu ứng dụng — **không bao giờ ghi vào tệp gốc**. Nếu máy tắt đột ngột hoặc ứng dụng bị đóng bất thường, lần mở sau sẽ hiện:

![Khôi phục bản nháp](images/80-khoi-phuc-ban-nhap.png)

- **Mở bản khôi phục**: mở nội dung bản nháp (đánh dấu chưa lưu) — hãy *Lưu* để giữ.
- **Mở bản gốc**: mở tệp trên đĩa, bản nháp vẫn được giữ cho tới khi bạn bỏ.
- **Bỏ bản nháp**: xóa bản nháp.

Nếu tệp gốc đã bị sửa sau thời điểm lưu nháp, ứng dụng cảnh báo và **hỏi trước khi ghi đè**. Bản nháp tự xóa khi bạn lưu thành công hoặc chọn bỏ.

### Tệp bị sửa bởi chương trình khác

Ứng dụng theo dõi các tệp đang mở. Nếu một chương trình khác sửa tệp:

- Tab **chưa có thay đổi**: hiện thông báo kèm nút **Tải lại**.
- Tab **đang có thay đổi**: ứng dụng **không tự ghi đè tệp mới hơn**. Bạn có thể *Lưu bản nháp thành bản sao*, *Giữ bản nháp*, hoặc *Tải bản ngoài (bỏ nháp)*. Nếu vẫn bấm *Lưu*, hộp thoại **Xung đột khi lưu** sẽ hỏi lại.

### Cộng tác trên thư mục dùng chung (P2 · COLLAB-01)

Khi nhiều người mở tài liệu trong cùng một thư mục dùng chung (OneDrive, Google Drive, Dropbox, ổ mạng/NAS), ứng dụng dùng **khóa sửa** để tránh hai người ghi đè lên nhau. Không cần máy chủ hay tài khoản.

- Khi bạn mở một tệp để sửa, ứng dụng ghi một tệp ẩn nhỏ `.~taki-lock.<tên tệp>.json` cạnh tài liệu, cập nhật mỗi phút và xóa khi bạn đóng tài liệu hoặc thoát. Nếu máy tắt đột ngột, khóa tự hết hiệu lực sau 5 phút (tổ chức có thể đổi).
- Nếu người khác đang sửa tệp — bằng TAKI Office, **Microsoft Office** (tệp `~$…`) hoặc **LibreOffice** (tệp `.~lock.…#`) — ứng dụng báo *“Đang được **Tên** sửa từ HH:MM (máy …)”* và cho chọn:

  ![Hộp thoại: tệp đang được người khác sửa](images/105-cong-tac-hop-thoai.png)

  - **Mở chỉ đọc**: xem, xuất, sao chép; bấm *Lưu* (Ctrl+S) sẽ mở *Lưu thành* để lưu sang tệp khác.
  - **Mở bản sao**: mở thành tài liệu chưa đặt tên, không đụng tới tệp gốc.
  - **Vẫn sửa**: cả hai cùng sửa. Khi người kia lưu trước, bạn sẽ được báo (kèm tên người vừa lưu) và lần *Lưu* tiếp theo của bạn đi qua hộp thoại **Xung đột khi lưu** — không ghi đè âm thầm. Lựa chọn này bị ẩn nếu tổ chức bắt buộc tôn trọng khóa.
- Khi đang mở, thanh trạng thái hiện **“Tên đang sửa”** nếu có người khác giữ khóa tệp. Với tài liệu mở chỉ đọc, dải thông báo phía trên giải thích lý do; khi người kia đóng tệp, dải này báo khóa đã được nhả để bạn mở lại và sửa.

  ![Tài liệu mở chỉ đọc: dải thông báo, chip Chỉ xem và “Nguyễn Văn A đang sửa”](images/106-cong-tac-chi-doc.png)

- *Lưu thành* hay *Lưu bản sao* vào **đúng tệp người khác đang giữ khóa** bị từ chối, để bạn không ghi đè lên bản họ đang sửa. *Mở bản sao* đề xuất tên mới dạng “Kế hoạch (bản sao).md”.
- **Tên hiển thị** đặt trong *Cài đặt → Lưu và khôi phục → Tên hiển thị khi cộng tác* (để trống: dùng tên đăng nhập máy tính). Ký tự điều khiển và ký tự đảo chiều chữ bị loại bỏ để không ai giả được tên người khác.

  ![Cài đặt tên hiển thị khi cộng tác](images/107-ten-hien-thi.png)
- Thư mục chỉ đọc hoặc không ghi được khóa không cản bạn mở tệp. Khóa là **khóa mềm**: chương trình khác không biết quy ước này vẫn có thể ghi tệp — khi đó luồng *Tệp bị sửa bởi chương trình khác* ở trên vẫn bảo vệ bản của bạn.
- Đồng hồ các máy lệch nhau không làm khóa kẹt mãi hay bị chiếm nhầm: ứng dụng xét giờ sửa của chính tệp khóa trên ổ chung.
- Giới hạn: chưa sửa cùng lúc theo thời gian thực; ứng dụng đám mây có thể đồng bộ tệp khóa chậm vài giây đến vài phút, nên hai người mở gần như cùng lúc có thể chưa thấy khóa của nhau. Tệp có tên quá dài (tên tệp khóa vượt 255 byte) mở được nhưng không có khóa.

---

## 13. Cài đặt, chế độ tối và phím tắt

Mở bằng nút **Cài đặt** (góc phải thanh lệnh) hoặc `Ctrl+,`.

![Cài đặt giao diện](images/70-cai-dat-giao-dien.png)

| Mục | Nội dung |
| --- | --- |
| **Giao diện và ngôn ngữ** | Chủ đề *Theo hệ thống / Sáng / Tối*; ngôn ngữ (Tiếng Việt mặc định, English một phần); ẩn/hiện thanh menu hệ thống. |
| **Lưu và khôi phục** | Mở lại các tab của phiên trước; chu kỳ lưu bản nháp (10–120 giây); thư mục xuất mặc định; tên hiển thị khi cộng tác; khôi phục cài đặt gốc (có xác nhận, không ảnh hưởng tài liệu). |
| **Phím tắt** | Bảng phím tắt đầy đủ. |
| **Claude Code / Codex** | Xem mục 14. |
| **Đồng bộ** | Đồng bộ hồ sơ doanh nghiệp, cấu hình và cài đặt giữa các máy qua thư mục đám mây/NAS — xem phần *Đồng bộ giữa các máy* bên dưới. |
| **Tổ chức** | Chính sách do bộ phận IT cài (nếu có): tên công ty, liên hệ hỗ trợ, các hạn chế đang áp dụng — xem mục 16. |
| **Năng lực bản build** | Trạng thái thật của từng chức năng theo đặc tả: *Đã kiểm thử*, *Có, cần kiểm thử*, *Không khả dụng trong build* kèm lý do. |
| **Giới thiệu** | Phiên bản, hệ điều hành, thư mục dữ liệu, giấy phép, quyền riêng tư. |

![Năng lực bản build](images/72-nang-luc-ban-build.png)

### Đồng bộ giữa các máy (P2 · SYNC-01)

Dùng khi bạn làm việc trên nhiều máy, ví dụ máy văn phòng và máy xách tay, và muốn hồ sơ doanh nghiệp, ánh xạ cột đối soát, danh mục mẫu và cài đặt giao diện giống nhau ở mọi máy. Chức năng này không cần tài khoản TAKI và không có máy chủ TAKI. Việc chuyển dữ liệu giữa các máy do OneDrive, Google Drive, Dropbox hoặc ổ mạng/NAS mà bạn đã cài đảm nhận.

1. Trên máy thứ nhất, mở **Cài đặt → Đồng bộ → Chọn thư mục…**. Chọn một thư mục nằm trong thư mục OneDrive, Google Drive hoặc Dropbox, hoặc trên ổ mạng, ví dụ `OneDrive\TAKI`. Ứng dụng tạo thư mục con `TAKI Office Sync` bên trong và đồng bộ ngay.
2. Trên máy thứ hai, chọn **đúng thư mục đó**. Dữ liệu đã có trong thư mục được nạp về máy này. Cài đặt còn để mặc định không ghi đè lên dữ liệu đã có.
3. Từ đó ứng dụng tự đồng bộ khi bạn sửa hồ sơ hay cài đặt (sau 3 giây), 5 phút một lần, và mỗi khi khởi động. Muốn đồng bộ ngay, bấm **Đồng bộ ngay**.

![Cài đặt → Đồng bộ: thư mục, lần đồng bộ cuối, các máy đã đồng bộ](images/104-dong-bo.png)

| Được đồng bộ | Không bao giờ đồng bộ |
| --- | --- |
| Hồ sơ doanh nghiệp (kể cả logo dưới 1 MB) | Khóa API và cấu hình Trợ lý AI |
| Ánh xạ cột đối soát đã xác nhận | Danh sách Gần đây, thư mục xuất (đường dẫn khác nhau giữa các máy) |
| Danh sách danh mục mẫu trực tuyến (khóa đã tin thì **không**) | Bản nháp phục hồi, lịch sử phiên bản |
| Chủ đề, ngôn ngữ, chu kỳ bản nháp, mở lại phiên | Nội dung tài liệu: hãy để tài liệu trong thư mục đám mây như bình thường |

**Khi hai máy cùng sửa một mục** trước khi kịp đồng bộ, ví dụ cùng sửa một hồ sơ:

- Ứng dụng giữ bản sửa sau. Bản còn lại được lưu vào `TAKI Office Sync/conflicts/`, và Cài đặt → Đồng bộ liệt kê các mục này kèm nút **Mở thư mục xung đột**.
- Nếu một máy xóa còn máy kia sửa, bản sửa được giữ lại để không mất dữ liệu.
- Một máy có đồng hồ sai giờ không làm mất bản sửa mới hơn, vì ứng dụng so thứ tự sửa chứ không chỉ so giờ.

**Ứng dụng đám mây tạo bản sao xung đột hoặc tệp đang tải dở:**

- Các tệp như `p1 (1).json`, “…conflicted copy…” hay tệp chưa tải xong bị bỏ qua và được báo trong Cài đặt → Đồng bộ. Dữ liệu trên máy không bị ảnh hưởng.
- Khi tệp tải xong, lượt đồng bộ sau sẽ nhận.

**Thư mục bị thay:** nếu thư mục đồng bộ bị thay bằng một thư mục khác ở cùng đường dẫn (ví dụ sau khi liên kết lại OneDrive), ứng dụng nhận ra và đồng bộ lại như lần đầu thay vì ghi đè dữ liệu.

**Mất kết nối:** nếu không truy cập được thư mục (rút ổ USB, mất mạng tới NAS), ứng dụng báo lỗi trong Cài đặt → Đồng bộ và tự thử lại. Mọi chức năng khác vẫn chạy bình thường.

**Tắt đồng bộ:** bấm **Tắt đồng bộ**. Dữ liệu trên máy và trong thư mục giữ nguyên.

Nếu tổ chức của bạn có chính sách, thư mục đồng bộ có thể do IT chỉ định, hiện biểu tượng khóa và dòng “Do tổ chức quản lý”, hoặc đồng bộ có thể bị tắt. Các cài đặt do tổ chức ép không được đồng bộ; khi tổ chức khóa hồ sơ doanh nghiệp, hồ sơ cũng không được đồng bộ.

### Chế độ tối

![Chế độ tối](images/73-che-do-toi.png)

Giao diện đổi màu theo chủ đề; nội dung tài liệu (trang giấy, slide) giữ màu gốc để bạn thấy đúng bản in.

![Bảng tính ở chế độ tối](images/74-che-do-toi-excel.png)

### Phím tắt chính

| Thao tác | Windows / Linux | macOS |
| --- | --- | --- |
| Mở tệp | `Ctrl+O` | `Cmd+O` |
| Văn bản mới | `Ctrl+N` | `Cmd+N` |
| Lưu / Lưu thành | `Ctrl+S` / `Ctrl+Shift+S` | `Cmd+S` / `Cmd+Shift+S` |
| Xuất PDF / In | `Ctrl+Shift+E` / `Ctrl+P` | `Cmd+Shift+E` / `Cmd+P` |
| Đóng tab | `Ctrl+W` | `Cmd+W` |
| Tab tiếp / trước | `Ctrl+Tab` / `Ctrl+Shift+Tab` | như Windows |
| Hoàn tác / Làm lại | `Ctrl+Z` / `Ctrl+Y` | `Cmd+Z` / `Cmd+Shift+Z` |
| Tìm / Thay | `Ctrl+F` / `Ctrl+H` | `Cmd+F` / `Cmd+H` |
| Thu phóng | `Ctrl+=` / `Ctrl+-` / `Ctrl+0` | `Cmd+=` / `Cmd+-` / `Cmd+0` |
| Trình chiếu từ đầu / từ slide hiện tại | `F5` / `Shift+F5` | như Windows |
| Cài đặt | `Ctrl+,` | `Cmd+,` |

Phím tắt **không chạy khi bạn đang gõ dấu** bằng Unikey/EVKey (Telex, VNI), nên không bị mất ký tự.

---

## 14. Dùng với Claude Code / Codex (MCP) và dòng lệnh (CLI)

TAKI Office Việt có **máy chủ MCP** để trợ lý lập trình AI đọc, chuyển đổi và tạo tài liệu trên máy bạn.

![Tích hợp Claude Code / Codex](images/71-cai-dat-claude-codex.png)

### Đăng ký trong ứng dụng

Vào *Cài đặt → Claude Code / Codex*. Ứng dụng tự phát hiện lệnh `claude` / `codex` trong PATH:

- **Đã đăng ký**: sẵn sàng sử dụng.
- **Chưa đăng ký**: bấm **Đăng ký** — ứng dụng chạy `claude mcp add` / `codex mcp add` chính thức của trợ lý (**không tự sửa tệp cấu hình của trợ lý**).
- **Chưa cài**: cài Claude Code hoặc Codex trước, hoặc dùng khối **Cấu hình cục bộ** (nút *Sao chép*) để tự thêm vào trợ lý khác hỗ trợ MCP.

Hoặc từ dòng lệnh:

```bash
node taki/office.mjs mcp-register claude
```

```bash
node taki/office.mjs mcp-config codex
```

### Công cụ MCP và quy tắc an toàn

| Công cụ | Việc làm |
| --- | --- |
| `taki_info` | Thông tin cấu trúc tệp (định dạng, trang, sheet, cảnh báo). |
| `taki_read` | Đọc nội dung dạng Markdown (DOCX/HTML/MD), CSV (một sheet XLSX) hoặc văn bản (PPTX). |
| `taki_convert` | Chuyển đổi docx→html/md, md→html/docx, html→docx/md, csv/tsv→xlsx, xlsx→csv. |
| `taki_pdf_pages` | Xoay, xóa, trích, gộp trang PDF. |
| `taki_templates_list`, `taki_template_create` | Liệt kê mẫu và tạo tài liệu từ mẫu. |
| `taki_capabilities` | Năng lực của bản build. |

- Trợ lý **chỉ đọc/ghi trong thư mục được cấp** (mặc định thư mục *Tài liệu*; giải cả symlink để không thoát ra ngoài).
- Mọi thao tác ghi **luôn tạo tệp mới** và **từ chối ghi đè** tệp có sẵn.
- Chế độ `--read-only` tắt hẳn các công cụ ghi.
- Mỗi thao tác ghi được ghi nhật ký tại `~/.taki-office/mcp-audit.log`.

### Dòng lệnh (CLI)

```bash
node taki/office.mjs cli info "Báo giá.docx"
```

```bash
node taki/office.mjs cli read "Thu chi.xlsx" --sheet "Thu chi tháng"
```

```bash
node taki/office.mjs cli convert "Ghi chú họp.md" "Ghi chú họp.docx"
```

```bash
node taki/office.mjs cli convert "đơn hàng.csv" "đơn hàng.xlsx"
```

```bash
node taki/office.mjs cli pdf extract "Hồ sơ.pdf" "Trang 1-2.pdf" --pages 1-2
```

```bash
node taki/office.mjs cli templates create bao-gia "Báo giá Minh An.docx"
```

Kết quả là JSON trên stdout, tiến độ trên stderr. Mã thoát: `0` thành công · `2` sai cú pháp · `3` tệp/định dạng không hợp lệ · `4` quyền/đường dẫn · `5` tệp đích đã tồn tại (thêm `--overwrite` nếu thật sự muốn ghi đè) · `6` tính năng chưa khả dụng. Xem đủ lệnh: `node taki/office.mjs cli --help`.

---

## 15. Tính năng nâng cao và giới hạn hiện tại

Các tính năng dưới đây thuộc nhóm nâng cao (P1). Trạng thái từng mục xem trong *Cài đặt → Năng lực bản build* và [`taki/AUDIT.md`](../taki/AUDIT.md).

### Công cụ (Trang chủ → Công cụ)

**Công cụ tiếng Việt** — dán văn bản hoặc chọn tệp `.txt/.docx/.xlsx/.csv/.md/.html` gõ bằng bảng mã cũ (TCVN3/ABC, VNI, VIQR, Unicode tổ hợp). Ứng dụng tự nhận diện bảng mã, hiện từng dòng *trước/sau*, đánh dấu dòng *cần kiểm tra lại*; bỏ chọn dòng nào thì dòng đó giữ nguyên. **Lưu bản sao** chuyển trên bản sao — số, công thức và định dạng không bị đụng tới, phông cũ (.VnTime, VNI-Times) được thay bằng Times New Roman/Arial. Thẻ *Kiểm tra phông* liệt kê phông trong tệp DOCX và phông thiếu.

![Công cụ tiếng Việt](images/90-cong-cu-tieng-viet.png)

**Hồ sơ và điền mẫu** — lưu hồ sơ doanh nghiệp (tên, mã số thuế, địa chỉ, người ký, logo) trên máy, rồi điền vào mẫu theo 3 bước *Chọn mẫu → Điền thông tin → Xem trước và tạo*. Ô bắt buộc còn thiếu hiện đỏ và chặn bước tiếp; MST giữ dạng chuỗi (không mất số 0). Nút **Sử dụng** trong Kho mẫu mở thẳng công cụ này. Sửa hồ sơ về sau không làm thay đổi tài liệu đã tạo.

![Hồ sơ và điền mẫu](images/91-ho-so-dien-mau.png)

**Đối soát và báo cáo** — thêm tệp đơn hàng và quyết toán của Shopee/TikTok Shop (CSV/XLSX), chọn kỳ, kênh, loại tiền, rồi đối soát. Quy tắc: tiền là số nguyên, mã đơn là chuỗi; chênh lệch chỉ tính khi *cùng kỳ, cùng sàn, cùng loại tiền*; thiếu một vế hiện **Chưa đủ dữ liệu** (không coi là 0); dòng trùng đưa vào *Dòng cần kiểm tra*. Bấm một dòng để xem dòng nguồn (tệp:dòng). **Xuất Excel** tạo đúng 4 sheet *Tổng hợp, Chi tiết, Dòng cần kiểm tra, Mapping và nguồn*; bước 5 tạo **slide báo cáo** 16:9 có ghi nguồn và kỳ trên từng slide.

![Đối soát](images/92-doi-soat.png)

> Bộ đọc tệp Shopee/TikTok Shop mới được kiểm với **tệp mẫu hư cấu**, chưa đối chiếu với tệp xuất chính thức hiện hành của sàn. Ứng dụng luôn cho bạn xem và sửa ánh xạ cột trước khi đối soát.

### Trong trình biên tập

**PDF — OCR và chuyển đổi.** Nút **OCR** nhận dạng chữ trang scan **ngay trên máy** (tiếng Việt, tiếng Anh, hoặc cả hai), có tiến độ và nút Hủy; văn bản nhận dạng sửa được, từ có độ tin cậy thấp được đánh dấu; lưu thành DOCX/MD/TXT, hoặc **PDF tìm kiếm được (bản sao)**. **PDF sang Word** dùng cho trang đã có lớp chữ.

**PDF tìm kiếm được sau OCR.** Ở *Định dạng đầu ra*, chọn **PDF tìm kiếm được (bản sao)** rồi chạy OCR, ví dụ với *Tất cả trang* của một bản scan nhiều trang. Có tiến độ và nút **Dừng**. Bấm **Lưu PDF tìm kiếm được…** để lưu một bản sao:

- Hình ảnh trang giữ nguyên. Ứng dụng thêm một **lớp chữ vô hình** đặt đúng vị trí từng từ, nên bạn tìm (Ctrl+F), bôi đen và sao chép được chữ tiếng Việt có dấu trong mọi trình đọc PDF.
- Trang xoay và trang có vùng cắt (CropBox) đều được đặt chữ đúng chỗ.
- **Tự nhận hướng trang** (bật sẵn): trang scan **nằm ngang hoặc lộn ngược** mà tệp không ghi thông tin xoay vẫn đọc được — khi kết quả ở hướng thường kém, ứng dụng thử nhận dạng ảnh thu nhỏ ở 90°/180°/270°, chọn hướng có nhiều chữ và số đọc tin cậy nhất rồi nhận dạng lại. Lớp chữ vẫn khớp trang đúng như đang hiển thị. Trang ít chữ, toàn hình hoặc bảng số đứng thẳng được giữ hướng cũ. Trang khổ rất lớn được nhận dạng ở độ phân giải thấp hơn (tối đa khoảng 40 triệu điểm ảnh).
- **Chỉnh nghiêng** (bật sẵn): trang scan bị **nghiêng nhẹ** (đến ±15°) được dò góc và xoay thẳng trước khi nhận dạng — đọc chính xác hơn. Lớp chữ vẫn đặt đúng chỗ trên trang như đang hiển thị (từng từ đặt ngang theo tâm của từ trên ảnh nghiêng). Trang ít chữ, toàn hình được giữ nguyên.
- **Làm thẳng trang trong bản sao** (khi lưu PDF tìm kiếm được): thay ảnh của trang scan nghiêng bằng ảnh đã làm thẳng trên bản sao. Chỉ áp cho trang chỉ gồm một ảnh scan; trang có chữ/hình khác được bỏ qua và báo lại. Ảnh thay được lưu dạng JPEG ở độ phân giải nhận dạng.
- **Tự xoay trang theo chữ** (khi lưu PDF tìm kiếm được): đặt lại hướng hiển thị của các trang vừa được nhận ra là nằm ngang/ngược trên **bản sao**, để mở ra là đọc được ngay.
- Nếu bạn đã sửa văn bản nhận dạng của một trang mà số từ không đổi, chữ đã sửa được dùng cho lớp chữ. Nếu số từ thay đổi, ứng dụng dùng chữ nhận dạng gốc và báo lại.
- Trang đã có sẵn lớp chữ được giữ nguyên, trừ khi bạn đánh dấu **OCR lại cả trang đã có lớp chữ**. Chạy lại trên một bản đã có lớp OCR của TAKI thì không bị thêm lần hai.
- Chú thích, liên kết và biểu mẫu được giữ. Tệp có **chữ ký số**: ứng dụng hỏi trước, vì chữ ký sẽ không còn hợp lệ trên bản sao. PDF có mật khẩu chưa hỗ trợ.
- Tệp gốc không bị thay đổi. Ngoài ra: **Biểu mẫu** (điền ô), **Chữ ký ảnh** (ghi rõ không phải chữ ký số), **Che dữ liệu** thật (trang bị che được chuyển thành ảnh, chữ bị xóa hẳn, luôn lưu bản sao), và mở **PDF có mật khẩu** (mật khẩu không được lưu).

![OCR PDF](images/93-pdf-ocr.png)

**Bảng tính — Biểu đồ và Phân tích.** *Chèn → Biểu đồ* (cột, thanh, đường, tròn, vùng, phân tán, kết hợp) — lưu thành biểu đồ Excel thật; bảng **Phân tích** có thẻ Biểu đồ / Tóm tắt / Thống kê. Thêm: định dạng có điều kiện, xác thực dữ liệu (danh sách thả xuống), đường viền, định dạng thành bảng, *Văn bản thành cột*, *Loại bỏ trùng*, chuẩn hóa, quản lý tên vùng, truy vết công thức.

![Excel phân tích](images/94-excel-phan-tich.png)

**Văn bản — Xem lại và Tham chiếu.** Thẻ *Xem lại*: nhận xét (trả lời, giải quyết), **Theo dõi thay đổi** (chấp nhận/từ chối từng mục hoặc tất cả), *So sánh* hai tài liệu, **Kiểm tra chính tả tiếng Việt** (gợi ý, bỏ qua, từ điển riêng — chấp nhận từng mục). Thẻ *Tham chiếu*: **Mục lục** và **Trộn thư** từ CSV/XLSX/hồ sơ doanh nghiệp.

![Theo dõi thay đổi](images/95-word-theo-doi-thay-doi.png)

**Markdown — công thức và sơ đồ.** Viết `$…$` hoặc `$$…$$` để có công thức (KaTeX), khối ```` ```mermaid ```` để có sơ đồ; lỗi hiện theo từng khối; xuất HTML/PDF không cần Internet. **HTML** có bảng *Tài nguyên* (kiểm tra liên kết neo, tài nguyên bị chặn) và *Đóng gói một tệp*.

![Công thức Markdown](images/96-markdown-cong-thuc.png)

**Trình chiếu — Thiết kế, Chuyển tiếp, Ghi chú.** 6 chủ đề có sẵn và tùy biến màu/phông; đổi cỡ 16:9 ↔ 4:3 (*Thu phóng* hoặc *Giữ nguyên*, có cảnh báo tràn); nền màu/ảnh; hiệu ứng chuyển trang; ô **ghi chú người thuyết trình**; nhấn **P** khi trình chiếu để mở chế độ người thuyết trình (slide hiện tại, slide kế, ghi chú, đồng hồ); chèn/sửa biểu đồ.

![Thiết kế trình chiếu](images/97-powerpoint-thiet-ke.png)

**Trợ lý AI (tùy chọn, mặc định tắt).** Bật trong *Cài đặt → Trợ lý AI*: chọn **Ollama** chạy trên máy, máy chủ tương thích OpenAI, hoặc **Anthropic** (cần khóa API, lưu mã hóa bằng kho bảo mật của hệ điều hành). Với nhà cung cấp đám mây, ứng dụng nêu rõ máy chủ nhận dữ liệu và yêu cầu bạn đồng ý trước. Trong Văn bản, Markdown, HTML: chọn đoạn → **Trợ lý AI** → xem *phạm vi sẽ gửi* → nhận đề xuất dạng so sánh xóa/thêm → **Áp dụng thay đổi** (một bước hoàn tác) hoặc **Bỏ qua**. Nếu bạn sửa đoạn đó trong lúc chờ, đề xuất bị chặn để tránh ghi đè.

**AI hàng loạt (AG-07).** Chạy một lệnh AI cho **nhiều mục** rồi duyệt từng mục:

- **Văn bản:** *Trang đầu → AI hàng loạt* — mỗi đoạn trong vùng chọn (không chọn gì: cả tài liệu) là một mục. Đoạn có chữ đang *xóa theo dõi* (Theo dõi thay đổi) không được gửi — Chấp nhận/Từ chối thay đổi trước. Sửa tài liệu trong lúc chờ AI không làm hỏng các đoạn khác; chỉ đoạn bị sửa mới bị bỏ qua khi áp dụng.
- **Markdown / HTML:** nút **AI hàng loạt** — mỗi khối ngăn bằng dòng trống là một mục. Markdown bỏ qua khối mã (```` ``` ```` hoặc `~~~`, kể cả rào dài hơn); HTML bỏ qua `<script>`, `<style>` và chú thích `<!-- -->`.
- **Bảng tính:** chọn vùng (ví dụ B2:B200) → *Dữ liệu → AI hàng loạt* — mỗi **dòng** là một mục; chọn **cột đích** để ghi kết quả, tích *Dòng đầu là tiêu đề* nếu cần; nhập yêu cầu như “Phân loại thành Thu/Chi”, “Chuẩn hóa địa chỉ”. Dòng đang ẩn do lọc không được gửi và không bị ghi (như “chỉ ô hiển thị” của Excel); chọn cả cột thì chỉ lấy tới dòng có dữ liệu cuối cùng.

Trước khi gửi, bảng hiện **số mục, số ký tự và máy chủ nhận**; mục trống hoặc dài quá 20.000 ký tự bị bỏ (không gửi). Mỗi lượt tối đa **300 mục / 300.000 ký tự**. Với nhà cung cấp đám mây, bạn phải tích ô **đồng ý gửi cho lượt này** (ngoài đồng ý chung trong Cài đặt) — mỗi lần bấm Bắt đầu hoặc Chạy tiếp, và mỗi khi phạm vi đổi, phải tích lại. Ứng dụng gửi tối đa 2 yêu cầu cùng lúc, tự chờ và thử lại khi nhà cung cấp báo giới hạn tốc độ (chờ đúng thời gian máy chủ yêu cầu, tối đa 2 phút); **Dừng** giữ nguyên kết quả đã có, **Chạy tiếp** chỉ gửi các mục còn lại với **đúng lệnh của lượt** (đổi lệnh thì bấm *Chạy lại từ đầu*), và không chọn lại các mục bạn đã bỏ chọn. Kết quả hiện so sánh từng mục — tích/bỏ từng mục, **Chọn tất cả**, rồi **Áp dụng N mục**: toàn bộ là **một bước hoàn tác** (Ctrl+Z khôi phục cả lượt). Mục đã bị sửa trong lúc chờ AI được bỏ qua và báo lại. Định dạng chữ của đoạn Word được giữ (chỉ sửa phần chữ khác).

**Lịch sử phiên bản và Bảng lệnh.** *Tệp → Lịch sử phiên bản…* mở lại các bản trước lần Lưu đè (thành bản sao). `Alt+Q` / `Ctrl+Shift+P` mở **Bảng lệnh**: gõ có hoặc không dấu để tìm lệnh.

### Giới hạn còn lại

- **Word:** lưu đè giữ định dạng gốc; trường tự động (ngày, tham chiếu, trộn thư, liên kết…) và công thức trong đoạn hiện thành ô tô nền nhạt chỉ đọc — sửa chữ quanh chúng vẫn giữ nguyên trường/công thức khi lưu; bấm đúp vào ô để sửa mã trường (DATE/TIME/PAGE/NUMPAGES/MERGEFIELD/REF/SEQ — tính lại kết quả khi được, Word cập nhật phần còn lại khi mở) — trường lồng trường khác (IF { MERGEFIELD … }) và trường nạp tệp/liên kết ngoài (INCLUDETEXT, INCLUDEPICTURE, LINK, DDE…) không sửa được trong TAKI, hãy sửa trong Word; **Chèn → Trường / Công thức** thêm trường DATE/TIME/PAGE/NUMPAGES/MERGEFIELD/SEQ và công thức mới; sửa công thức bằng LaTeX rút gọn (phân số, mũ/chỉ số, căn, tổng/tích phân, ma trận; xem trước KaTeX); chữ trong hộp văn bản chỉ đọc; section “liền mạch” cùng khổ giấy được gộp vào section trước khi xuất PDF/in; thêm hàng/ô bảng thì hàng/ô mới dùng định dạng mặc định; trình soạn hiển thị phông/cỡ/màu gốc giản lược; bản In có đầu/chân trang là ảnh từng trang (không phải chữ vector); đầu/chân trang chỉ sửa được chữ, số trang (ảnh/bảng giữ nguyên, chỉ đọc); khi đang theo dõi thay đổi, không nối được hai đoạn bằng Backspace/Delete (hãy tắt theo dõi hoặc dùng Chấp nhận); chính tả kiểm theo cấu trúc âm tiết, chưa có từ điển đầy đủ; chú thích cuối trang hiện ở chân đúng trang trên khung trang soạn (bấm chú thích ↔ tham chiếu; bấm đúp để sửa chú thích trong hộp có định dạng — đậm, nghiêng, gạch chân, chỉ số trên/dưới (Ctrl+. / Ctrl+,), liên kết http/https/mailto; định dạng từng chữ được giữ khi lưu (bỏ đậm/nghiêng cả đoạn cũng được giữ), liên kết sẵn có trong chú thích vẫn là liên kết khi sửa lại, kiểu đoạn và dấu tham chiếu của chú thích giữ nguyên; bảng/ảnh bên trong chú thích sẽ thành chữ nếu sửa; Ctrl+Z hoàn tác được; tệp đặt đánh số lại mỗi trang thì nhãn trên màn hình cũng đánh số lại theo trang); trên màn hình, đoạn vắt qua cuối trang hoặc chạm vùng chú thích được **tách theo dòng** như bản PDF (đoạn ngắn — chỉ vừa 1 dòng ở cuối trang, hoặc dưới 3 dòng khi chạm vùng chú thích — vẫn đẩy nguyên đoạn; giữ ít nhất 2 dòng mỗi bên khi được), mũi tên lên/xuống đi qua chỗ tách; **bảng dài được ngắt giữa các hàng** (không ngắt giữa các hàng có ô gộp dọc), hàng tiêu đề (hàng đầu đặt “lặp lại hàng tiêu đề” trong Word) hiện lại ở đầu trang sau (chỉ để xem; một hàng cao hơn cả trang không bị cắt); khối khác cao hơn trang (ảnh lớn…) không cắt — chú thích của các trang nó phủ được dời xuống sau khối; chú thích một đoạn dài hơn chỗ trống chưa tách sang trang sau (chú thích nhiều đoạn thì tách); ảnh EMF/WMF được vẽ lại gần đúng (hình, chữ, ảnh điểm), bản ghi EMF+ thuần bị bỏ qua; dấu danh sách chấm (•) và kiểu chữ của đánh số lấy theo trình duyệt; chiều cao đầu/chân trang khi in là ước tính (cỡ chữ × số dòng).
- **Excel:** PivotTable chưa có lọc nhãn trên Hàng/Cột hay nhóm theo ngày/giờ; trường tính toán bị LibreOffice bỏ khi mở (Excel tính đủ); “chênh lệch/lũy kế” với trường gốc là nhóm ngày chưa hỗ trợ; nhân bản trang tính không chép PivotTable (ô kết quả thành giá trị); dán/kéo điền chưa kiểm xác thực dữ liệu.
- **PowerPoint:** hoạt ảnh: sửa được 8 mẫu; hiệu ứng khác chỉ xem (đường chuyển động, xoay, phóng, đổi màu, lặp, âm thanh vẫn phát khi trình chiếu; đổi màu nền là gần đúng); xem trước trên vùng soạn không chạy chuỗi kích hoạt; chạy chữ theo từ/chữ cái kiểu “chạy ngược” chỉ xem; dán từ PowerPoint chỉ thành ảnh; bảng: chưa có đường chéo trong ô, chưa sao chép/dán nhiều ô, 74 kiểu bảng dựng sẵn dùng định nghĩa chuẩn (theo LibreOffice), chưa đối chiếu điểm ảnh với PowerPoint thật, bảng nằm trong khối tương thích nhiều phiên bản (`mc:AlternateContent`) chỉ xem và di chuyển được; chế độ người thuyết trình nằm trong cùng cửa sổ (chưa xuất màn hình thứ hai).
- **PDF:** sửa nội dung có giới hạn (mục 8: nhóm đối tượng lồng sâu, phông Type3 chỉ thay phông, kerning); tự nhận hướng trang dựa vào độ tin cậy nhận dạng (không có dữ liệu OSD) nên trang rất ít chữ có thể không được xoay; chỉnh nghiêng chỉ đến ±15° và bản làm thẳng chỉ cho trang ảnh scan thuần; BigTIFF/TIFF JPEG kiểu cũ (nén 6) chưa mở được; biểu mẫu chữ tiếng Việt chưa làm phẳng được; PDF có mật khẩu chỉ xem, chưa lưu lại kèm mật khẩu.
- **Định dạng cũ:** khi không có LibreOffice, DOC chưa giữ hình trong đầu/chân trang, hình tự do, ngày giờ của nhận xét; PPT chưa giữ hiệu ứng, chuyển cảnh, biểu đồ dạng sửa được (chỉ ảnh xem trước), giá trị điều chỉnh của hình dựng sẵn (hình hiện theo tỉ lệ mặc định); hình dựng sẵn do bản LibreOffice khác lưu có thể vẽ thành hình chữ nhật; biểu đồ, hình vẽ, định dạng có điều kiện trong XLS/ODS chưa chuyển; RTF, Excel 95 cần LibreOffice; mật khẩu kiểu “XOR” (Excel/Word rất cũ) và mật khẩu OOXML/ODF chưa mở được; ảnh trong PPT có mật khẩu bị bỏ.
- Bản cài Windows/macOS chưa ký số; tự cập nhật đang tắt.

---

## 16. Dùng trong công ty: chính sách, kho mẫu, đồng bộ, cộng tác (P2)

Bốn chức năng dành cho công ty và nhóm làm việc. Tất cả **không cần máy chủ TAKI hay tài khoản**: chúng dựa trên thư mục đám mây/ổ mạng, một trang web tĩnh và tệp chính sách mà công ty đã có.

| Chức năng | Dùng để | Xem |
| --- | --- | --- |
| **Chính sách tổ chức** | IT bật/tắt và giới hạn chức năng cho mọi máy trong công ty | Mục này, bên dưới |
| **Kho mẫu trực tuyến** | Phát mẫu chuẩn của công ty tới mọi người, có chữ ký số | [Mục 4](#kho-mẫu-trực-tuyến-p2--tpl-01) |
| **Đồng bộ giữa các máy** | Hồ sơ doanh nghiệp, ánh xạ đối soát, cài đặt giống nhau ở mọi máy | [Mục 13](#đồng-bộ-giữa-các-máy-p2--sync-01) |
| **Cộng tác trên thư mục chung** | Biết ai đang sửa tệp, tránh ghi đè lên nhau | [Mục 12](#cộng-tác-trên-thư-mục-dùng-chung-p2--collab-01) |

### Chính sách tổ chức (P2 · ORG-01)

Nếu bộ phận IT cài tệp chính sách lên máy, mục **Cài đặt → Tổ chức** hiện tên công ty, liên hệ hỗ trợ, các hạn chế đang áp dụng và vị trí tệp chính sách. Máy không có chính sách thì mục này chỉ giải thích IT cài chính sách ở đâu, và mọi thứ theo cài đặt của bạn.

![Cài đặt → Tổ chức](images/100-to-chuc.png)

Những gì chính sách có thể làm:

- **Tắt hoặc giới hạn Trợ lý AI:** chỉ cho một số nhà cung cấp hoặc máy chủ, hoặc chỉ cho AI chạy trên máy.
- **Ép một số cài đặt:** chu kỳ lưu bản nháp, thư mục xuất, ngôn ngữ.
- **Tắt từng chức năng**, ví dụ đối soát hay OCR. Nút vẫn hiện nhưng bị tắt, kèm lý do *“Tổ chức của bạn đã tắt chức năng này.”*
- **Cấp hồ sơ doanh nghiệp chung** (chỉ đọc, đánh dấu “của tổ chức”) và có thể khóa không cho tạo hồ sơ riêng.
- Chỉ định kho mẫu trực tuyến, thư mục đồng bộ, quy tắc khóa cộng tác; cấm đăng ký MCP với Claude Code/Codex.

Cài đặt nào do tổ chức quản lý thì hiện biểu tượng khóa và dòng **“Do tổ chức quản lý”**, bạn không đổi được:

![Trợ lý AI bị tổ chức tắt](images/101-to-chuc-khoa-ai.png)

Lưu ý:

- Chính sách được đọc **lúc khởi động**. Khi IT đổi chính sách, hãy đóng hẳn rồi mở lại ứng dụng.
- Nếu tệp chính sách bị hỏng hoặc gõ sai, ứng dụng **không bỏ qua** mà áp mức hạn chế nhất cho phần bị lỗi (ví dụ tắt AI), và hiện lỗi màu đỏ trong Cài đặt → Tổ chức. Hãy báo cho IT.
- Chính sách được kiểm ở tiến trình chính của ứng dụng, không chỉ ẩn nút trên giao diện.
- Tài liệu cho IT (vị trí tệp, từng khóa, cách triển khai bằng GPO/Intune/MDM, lệnh `taki-office policy check`): [`docs/QUAN_TRI_TO_CHUC.md`](QUAN_TRI_TO_CHUC.md). Đặc tả kỹ thuật: [`docs/P2_DAC_TA.md`](P2_DAC_TA.md).

### Giới hạn của P2

- Chưa thử với OneDrive, Google Drive, Dropbox thật, và chưa thử trên Windows/macOS.
- Chưa sửa cùng lúc theo thời gian thực. Khóa sửa là khóa mềm.
- Kho mẫu và Trợ lý AI đi qua proxy của công ty (cài đặt hệ thống/PAC hoặc `HTTPS_PROXY`/`ALL_PROXY`), gồm proxy HTTP và SOCKS4/4a/5. Proxy cần đăng nhập (Basic, SOCKS5) mở hộp thoại **Đăng nhập proxy**: nhập tên và mật khẩu do IT cấp; đánh dấu **Ghi nhớ trên máy này** để lần sau không hỏi (lưu mã hóa; nhập sai thì ứng dụng tự quên và hỏi lại). Ứng dụng tin chứng chỉ gốc trong kho của hệ điều hành; nếu báo “Chứng chỉ máy chủ không được tin cậy”, nhờ IT cài chứng chỉ gốc của công ty. Proxy NTLM/Kerberos chưa hỗ trợ — xem `docs/QUAN_TRI_TO_CHUC.md` mục 6.
- Từ điển chính tả riêng chưa được đồng bộ. Máy offline quá 90 ngày có thể làm một mục đã xóa xuất hiện lại.

---

## 17. Hỏi đáp và xử lý sự cố

**Tôi có cần Internet hay tài khoản không?** Không. Mọi thứ chạy trên máy; ứng dụng không gửi tài liệu hay thống kê sử dụng ra ngoài.

**Mở tệp báo “Tệp không đúng cấu trúc Office”.** Tệp có thể bị hỏng khi tải về, hoặc là tệp ZIP/định dạng khác bị đổi đuôi. Hãy tải lại từ nguồn. Nếu thông báo nói nội dung là định dạng khác (ví dụ XLSX nhưng đuôi DOCX), hãy đổi đuôi cho đúng.

**Lưu báo “Tệp đang bị chương trình khác khóa”.** Đóng tệp đó trong Word/Excel/Zalo… rồi lưu lại, hoặc dùng *Lưu thành* với tên khác. Bản nháp của bạn vẫn còn.

**Lưu báo “Ổ đĩa đã đầy” / “Không có quyền ghi”.** Giải phóng dung lượng hoặc chọn thư mục khác bằng *Lưu thành*. Tệp gốc không bị ảnh hưởng.

**Chữ tiếng Việt bị lỗi dấu trong tệp CSV.** Ở bước 2 của trình nhập CSV, đổi *Bảng mã* sang Windows-1258 (tệp xuất từ phần mềm cũ) hoặc UTF-16.

**Dữ liệu ứng dụng nằm ở đâu?** Xem *Cài đặt → Giới thiệu → Dữ liệu ứng dụng* (chứa cài đặt, danh sách gần đây, bản nháp phục hồi). Gỡ ứng dụng không xóa tài liệu của bạn.

**Cài đặt có biểu tượng khóa “Do tổ chức quản lý”.** Công ty bạn đã cài chính sách. Xem *Cài đặt → Tổ chức* để biết liên hệ hỗ trợ; chỉ IT đổi được.

**Kho mẫu báo “chưa tin cậy”.** Danh mục được đồng bộ từ máy khác, nhưng khóa ký chỉ được tin trên từng máy. Đối chiếu dấu vân tay với người phát hành rồi bấm **Xác nhận dấu vân tay**.

**Mở tệp trên ổ chung luôn báo có người đang sửa, dù họ đã tắt máy.** Khóa tự hết hiệu lực sau 5 phút không được cập nhật (tổ chức có thể đổi). Nếu tệp được mở bằng Word/LibreOffice, tệp khóa `~$…` hoặc `.~lock.…#` của các chương trình đó có thể còn sót. Hãy hỏi người kia hoặc chọn **Mở bản sao**.

**Báo lỗi hoặc góp ý?** Tạo *Issue* trên GitHub, kèm hệ điều hành, phiên bản (trong *Giới thiệu*), các bước tái hiện và — nếu được — tệp mẫu đã xóa dữ liệu nhạy cảm.

---

### Dành cho người đóng góp: chụp lại ảnh trong hướng dẫn

Ảnh trong tài liệu được tạo tự động từ ứng dụng thật nên luôn khớp phiên bản hiện tại:

```bash
npm run build:all
```

```bash
xvfb-run -a -s "-screen 0 1600x1000x24" npm run docs:screenshots
```

Trên Windows/macOS bỏ `xvfb-run -a -s "-screen 0 1600x1000x24"`. Ảnh được ghi vào `docs/images/` (1440×900). Cần LibreOffice để tạo PDF mẫu có tiếng Việt.

Ảnh phần P2 (`docs/images/100–107`) chụp bằng script riêng; script tự dựng danh mục mẫu ký bằng khóa sinh lúc chạy, hai “máy” đồng bộ và hai người cùng mở một tệp:

```bash
xvfb-run -a node tests/e2e/screenshots-p2.mjs
```

Trên Linux có quyền root, có thể chụp với tên máy và đường dẫn tự nhiên (script tạo rồi xóa `/etc/taki-office`, `/home/tranthib`, `/mnt/o-chung`):

```bash
sudo SHOT_NICE=1 unshare -u sh -c 'hostname MAY-KINHDOANH-02 && xvfb-run -a node tests/e2e/screenshots-p2.mjs'
```
