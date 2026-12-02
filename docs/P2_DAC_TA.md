# TAKI Office Việt — Đặc tả P2 (bản mở rộng, không cần máy chủ)

**Trạng thái:** đặc tả triển khai cho bản 0.3.0 · Bổ sung cho mục §1 của `TAKI_OFFICE_VIET_01_DAC_TA_CHUC_NANG.md`, nơi P2 yêu cầu “đặc tả API, quyền, đồng bộ, phiên bản và triển khai riêng”.

**Quyết định nền (đã chọn):** P2 **không có máy chủ của TAKI**. Mọi chức năng P2 chạy trên những gì tổ chức đã có:

- thư mục đồng bộ của OneDrive, Google Drive, Dropbox hoặc ổ mạng/NAS;
- một máy chủ web tĩnh bất kỳ (GitHub Pages, web nội bộ) để đặt danh mục mẫu;
- quyền quản trị hệ điều hành để cài tệp chính sách.

Ứng dụng vẫn local-first: tắt mạng hay thư mục đồng bộ không truy cập được thì mọi chức năng soạn thảo vẫn chạy bình thường.

| ID | Chức năng | Vận chuyển | Tin cậy dựa vào |
| --- | --- | --- | --- |
| ORG-01 | Chính sách tổ chức | Tệp JSON trong thư mục hệ thống | Quyền ghi của hệ điều hành (chỉ quản trị viên) |
| TPL-01 | Kho mẫu trực tuyến | HTTPS tới tệp tĩnh | Chữ ký Ed25519 trên danh mục + SHA-256 từng tệp |
| SYNC-01 | Đồng bộ cài đặt, hồ sơ, cấu hình | Thư mục do ứng dụng đám mây/NAS đồng bộ | Người dùng chọn thư mục; không đồng bộ bí mật |
| COLLAB-01 | Cộng tác trên thư mục dùng chung | Tệp khóa cạnh tài liệu | Quy ước khóa mềm + kiểm tra fingerprint khi lưu |

Ngoài phạm vi P2 này: sửa cùng lúc theo thời gian thực, tài khoản người dùng, phân quyền theo người, nhật ký kiểm toán tập trung. Các mục này cần máy chủ và một đặc tả khác.

## 1. ORG-01 · Chính sách tổ chức

**Vị trí tệp** (chỉ quản trị viên ghi được):

| Hệ điều hành | Đường dẫn |
| --- | --- |
| Windows | `C:\ProgramData\TAKI Office\policy.json` (cố định ở bản cài đặt; không đọc biến `%ProgramData%`) |
| macOS | `/Library/Application Support/TAKI Office/policy.json` |
| Linux | `/etc/taki-office/policy.json` |

Biến `TAKI_POLICY_FILE` chỉ có tác dụng ở bản chưa đóng gói (phát triển, kiểm thử). Ở bản phát hành, người dùng không thể trỏ sang một tệp nới quyền.

**Đọc tệp:** chính sách được đọc một lần lúc khởi động. Muốn đổi chính sách phải khởi động lại ứng dụng. Tệp lớn hơn 256 KB bị coi là hỏng.

**Lược đồ:** `packages/core/src/policy.ts`, ví dụ ở `taki/policy.example.json`. Các mục:

- `organization`: `name`, `supportContact`.
- `ai`: `enabled`, `allowedProviders`, `allowedOrigins` (origin khớp chính xác), `allowCloud`.
- `templates`: `allowOnline`, `catalogs[]`, `allowUserCatalogs`, `trustedKeys[]`.
- `sync`: `enabled`, `folder` (hỗ trợ `%USERNAME%`, `%HOME%`, `~`), `allowUserFolder`.
- `collab`: `enabled`, `staleLockMinutes` (2–120), `enforceLocks`.
- `profile`: `profiles[]` (hồ sơ doanh nghiệp do tổ chức cấp, chỉ đọc), `locked`.
- `settings`: giá trị ép buộc cho `autosaveRecoverySeconds`, `outputFolder`, `locale`.
- `features.disabled[]`: danh sách ID năng lực trong registry bị tắt.
- `integrations.allowMcpRegister`.

**Quy tắc xử lý tệp:**

- **Hỏng thì đóng.** JSON hỏng hoặc không đọc được thì mọi mục có thể nới quyền nhận giá trị hạn chế nhất: tắt AI, tắt kho mẫu trực tuyến, tắt đồng bộ, khóa sửa là bắt buộc, cấm đăng ký MCP, khóa hồ sơ. Một mục sai kiểu thì chỉ mục đó bị đóng.
- **Mục cấp ngoài lạ thì chỉ cảnh báo.** Bản cũ đọc được chính sách của bản mới.
- **Khóa lạ bên trong một mục thì mục đó hỏng → đóng**, vì gõ nhầm tên khóa hạn chế (`enable` thay vì `enabled`) không được phép âm thầm mất tác dụng. Phần tử sai trong `features.disabled` chỉ bỏ phần tử đó.
- Mọi lỗi và cảnh báo hiển thị trong Cài đặt → **Tổ chức**.

**Áp dụng:**

- Kiểm tra ở **tiến trình Main**, vì renderer không đáng tin. Giao diện chỉ phản ánh lại kết quả đó.
- Một cài đặt bị chính sách quản lý hiển thị biểu tượng khóa và dòng “Do tổ chức quản lý”, không sửa được.
- Một năng lực bị tắt vẫn hiện nút, nhưng nút bị tắt kèm lý do `capability.org`.

**CLI:** `taki-office policy check <tệp>` in báo cáo JSON gồm `ok`, `errors`, `warnings` và chính sách hiệu lực; cảnh báo cũng làm `ok: false` (mã thoát 3) trừ khi có `--allow-warnings`. `taki-office policy show` in chính sách đang có hiệu lực trên máy.

## 2. TPL-01 · Kho mẫu trực tuyến

**Định dạng danh mục.** Mỗi danh mục gồm tệp `catalog.json` và chữ ký tách rời `catalog.json.sig`. Chữ ký là Ed25519 trên đúng chuỗi byte của `catalog.json`, mã hóa base64.

```json
{
  "schemaVersion": 1,
  "name": "Mẫu văn phòng",
  "publisher": "Tên đơn vị phát hành",
  "updated": "2026-12-02",
  "templates": [
    { "id": "bao-gia-2", "version": "1.0.0", "name": "Báo giá", "category": "Kinh doanh", "kind": "docx",
      "description": "…", "file": "files/bao-gia-2.docx", "sha256": "<hex>", "size": 12345,
      "preview": "previews/bao-gia-2.png", "fields": [ … như manifest mẫu cục bộ … ] }
  ]
}
```

`file` và `preview` là URL tương đối so với `catalog.json`, hoặc URL tuyệt đối. Ứng dụng chỉ nhận `docx`, `xlsx`, `pptx`. Trường tùy chọn `publicKey` (khóa Ed25519 thô 32 byte, base64) chỉ dùng để hiện dấu vân tay khi người dùng thêm danh mục; sau đó ứng dụng xác thực bằng khóa đã ghim, không bằng khóa trong tệp.

**Tin cậy:**

- Danh mục do tổ chức chỉ định (`templates.catalogs`) được xác thực bằng khóa trong chính sách (`templates.trustedKeys`).
- Danh mục người dùng thêm (kể cả danh mục đến qua đồng bộ) chỉ được tin khi **máy này** đã ghim khóa cho đúng URL đó. Khóa nằm trong `trustedKeys` thì hộp thoại ghi “khóa do tổ chức cấp”, nhưng người dùng vẫn phải bấm xác nhận. Chưa tin thì ứng dụng không gửi yêu cầu nào tới URL đó.
- Khi khóa ký của một danh mục đã ghim thay đổi, ứng dụng ngừng dùng danh mục. Thêm lại thì hộp thoại báo đỏ “Khóa ký đã thay đổi”, hiện cả hai dấu vân tay và bắt tích xác nhận.
- Khi người dùng thêm một danh mục mới, ứng dụng hiện dấu vân tay khóa (SHA-256 rút gọn) để người dùng đối chiếu với nhà phát hành rồi mới tin.
- Không có khóa mặc định của TAKI: ứng dụng không xuất xưởng khóa riêng nào.
- Script `scripts/catalog.mjs` có các lệnh `keygen`, `build` và `sign`. Khóa bí mật không bao giờ nằm trong repo.

**Tải về** (ở tiến trình Main):

- Danh mục chỉ dùng `https:`; `http:` chỉ được phép tới loopback. URL không được chứa thông tin đăng nhập.
- Tối đa 5 lần chuyển hướng, và mọi lần chuyển hướng cũng phải là `https:`.
- Không gửi cookie hay thông tin xác thực. Thời gian chờ 30 giây.
- Giới hạn dung lượng: danh mục 1 MB, mỗi mẫu 20 MB, mỗi ảnh xem trước 2 MB.

**Kiểm tra trước khi cài**, theo đúng thứ tự:

1. Chữ ký danh mục hợp lệ.
2. Kích thước và SHA-256 của tệp mẫu đúng như danh mục.
3. `zip-gate` nhận đúng định dạng, không có zip bomb, không chứa macro.
4. Mẫu được ghi nguyên tử vào `userData/templates/installed/`.

Bất kỳ bước nào sai thì không cài, và báo lý do bằng tiếng Việt.

**Giao diện:**

- Kho mẫu có thêm thẻ **Trực tuyến**: danh mục, bộ lọc theo nhóm, ảnh xem trước, các nút Cài, Cập nhật (khi `version` mới hơn) và Gỡ.
- Mẫu đã cài hiện cạnh mẫu có sẵn, kèm nhãn nguồn.
- Khi mất mạng, ứng dụng dùng bản danh mục lưu đệm gần nhất và ghi rõ thời điểm của bản đó.
- Danh sách danh mục người dùng thêm (chỉ tên + URL) lưu trong kv `template-catalogs` và được đồng bộ (SYNC-01); ứng dụng coi nội dung này là đầu vào không tin cậy (kiểm từng mục, quy tắc https, tối đa 50).
- Khóa người dùng đã xác nhận lưu trong kv `template-trust`, **chỉ trên máy này, không đồng bộ** — ai ghi được vào thư mục đồng bộ cũng không cài được khóa tin cậy. Danh mục đến từ đồng bộ hiện “chưa tin cậy” cho tới khi người dùng xác nhận dấu vân tay. Renderer không ghi trực tiếp hai namespace này.

**Chính sách:** `allowOnline: false` tắt thẻ Trực tuyến; nút bị tắt kèm lý do. `catalogs` thay danh sách mặc định. `allowUserCatalogs: false` ẩn nút “Thêm danh mục”.

## 3. SYNC-01 · Đồng bộ qua thư mục

Người dùng chọn một thư mục do ứng dụng đám mây đồng bộ, hoặc dùng thư mục do chính sách chỉ định. Ứng dụng ghi vào `<thư mục>/TAKI Office Sync/`:

```
TAKI Office Sync/
  format.json                      {"format":"taki-sync","version":1,"folderId":"…"}
  devices/<deviceId>.json          tên máy, lần đồng bộ cuối
  items/<ns>/<itemId>.json         {"ns","id","rev":{"time","device","seq"},"deleted"?, "data"}
  conflicts/<ns>/<itemId>.<device>.<time>.json
```

**Dữ liệu được đồng bộ** (danh sách trắng):

- hồ sơ doanh nghiệp (kv `profiles`, mỗi hồ sơ là một mục);
- cấu hình ánh xạ đối soát;
- danh sách danh mục mẫu (`template-catalogs`, mỗi URL một mục, chỉ tên + URL; khóa đã tin `template-trust` KHÔNG đồng bộ);
- từ điển chính tả riêng (nếu có);
- các cài đặt `theme`, `locale`, `autosaveRecoverySeconds`, `restoreSession`.

**Không bao giờ đồng bộ:**

- khóa API và cấu hình AI;
- đường dẫn tệp (Gần đây, thư mục xuất);
- bản khôi phục và lịch sử phiên bản;
- nội dung tài liệu.

**Thuật toán:**

- Mỗi mục mang một revision `(time, device, seq)`, ghi theo **lúc sửa** trên máy đó (seq Lamport lúc sửa; `seq` > 2^40 bị coi là mục hỏng). Ứng dụng nhớ revision cơ sở của lần đồng bộ trước.
- Nếu chỉ một bên đổi, bên đó được ghi đè sang bên kia.
- Nếu cả hai bên cùng đổi so với cơ sở, bản có revision lớn hơn thắng. Bản thua được lưu vào `conflicts/` và người dùng nhận thông báo kèm số mục xung đột.
- Xóa được ghi dưới dạng tombstone. Tombstone được giữ 90 ngày **tính từ lúc máy dọn nó thấy lần đầu** (không tin đồng hồ máy đã xóa). Máy offline lâu hơn 90 ngày vẫn có thể đưa mục đã xóa trở lại — giới hạn đã biết.
- Người dùng sửa một mục trong lúc lượt đồng bộ đang chạy: bản sửa không bị đè; lượt sau xử lý như xung đột (bản thua vào `conflicts/`). Áp dữ liệu kéo về dùng cùng khóa đọc-ghi với kho cục bộ.
- Tệp mục có trong thư mục nhưng không đọc được (đang tải, hỏng, quá lớn, lỗi quyền) chặn mục đó cả lượt: không ghi đè, không "khôi phục". Chỉ tệp thật sự không tồn tại mới được ghi lại.
- `folderId` trong `format.json` khác với lần trước (thư mục cùng đường dẫn nhưng đã bị thay) → bỏ cơ sở, xử lý như nối lần đầu. `format.json` không đọc được vì lỗi khác "không tồn tại" → báo lỗi, không ghi đè.
- Dữ liệu kéo về là không tin cậy: hồ sơ thiếu tên hoặc danh mục sai dạng bị loại (báo trong danh sách tệp bỏ qua), trường sai kiểu bị bỏ.
- Định danh máy lưu riêng trong `sync-device.json`; trạng thái đồng bộ hỏng không biến máy thành "máy mới".

**An toàn:**

- Mọi lần ghi đều qua tệp tạm rồi đổi tên.
- Tệp JSON hỏng, chưa tải xong, hoặc là bản sao do ứng dụng đám mây tự tạo (`x (1).json`, `x-conflict-…`) đều bị bỏ qua và báo cáo, không làm hỏng dữ liệu cục bộ.
- Tệp lớn hơn 1 MB bị bỏ qua.

**Thời điểm đồng bộ:** lúc khởi động, khi dữ liệu thuộc diện đồng bộ thay đổi (sau 3 giây không có thay đổi mới), 5 phút một lần, và khi bấm **Đồng bộ ngay**. Cài đặt → **Đồng bộ** hiện thư mục, lần đồng bộ cuối, số mục, các máy đã đồng bộ, lỗi và xung đột.

**Chính sách:** `enabled: false` tắt đồng bộ. `folder` ép thư mục. `allowUserFolder: false` không cho chọn thư mục khác.

## 4. COLLAB-01 · Cộng tác trên thư mục dùng chung

**Khóa sửa.**

- Khi người dùng mở một tệp có đường dẫn để sửa, ứng dụng ghi `.~taki-lock.<tên tệp>.json` cạnh tệp. Nội dung tệp khóa gồm `user` (tên hiển thị), `device`, `deviceId`, `since` và `heartbeat`.
- `heartbeat` được cập nhật mỗi 60 giây. Tệp khóa bị xóa khi đóng tài liệu và khi thoát ứng dụng.
- Không ghi được tệp khóa (thư mục chỉ đọc, ổ USB…) thì không cản việc mở tệp.

**Trước khi mở**, ứng dụng nhận ra ba loại khóa:

- khóa TAKI còn hiệu lực của người hoặc máy khác (`heartbeat` mới hơn `staleLockMinutes`, mặc định 5 phút);
- tệp chủ sở hữu của Microsoft Office (`~$…`, tên người dùng đọc từ nội dung tệp);
- tệp khóa của LibreOffice (`.~lock.<tên>#`).

Khi gặp khóa, hộp thoại báo “Đang được **Tên** sửa từ HH:MM (máy …)” và cho ba lựa chọn:

- **Mở chỉ đọc:** tài liệu không có nút Lưu; Ctrl+S mở Lưu thành.
- **Mở bản sao.**
- **Vẫn sửa:** lựa chọn này bị ẩn khi chính sách đặt `enforceLocks: true`.

**Khi đang mở:**

- Thanh trạng thái hiện người đang giữ khóa nếu đó là người khác, ví dụ “Trần B đang sửa”.
- Khi tệp bị người khác lưu, luồng “Phát hiện sửa ngoài” (CORE-07) thông báo kèm tên người lưu, lấy từ tệp khóa của họ.
- Việc lưu vẫn qua `FileService.save`: nếu fingerprint đã đổi thì ứng dụng không ghi đè và hiện hộp thoại xung đột như P0.

**Tên hiển thị** là một cài đặt mới, mặc định là tên người dùng của hệ điều hành. Các tệp khóa không bao giờ hiện trong Gần đây, trong kết quả phân loại tệp hay trong hộp thoại mở tệp của ứng dụng.

**Chính sách:** `enabled: false` tắt cả việc ghi lẫn đọc khóa. `staleLockMinutes` đổi ngưỡng coi một khóa là bỏ rơi. `enforceLocks` bỏ lựa chọn “Vẫn sửa”.

## 5. Kiểm thử và cổng mở

Mỗi chức năng chỉ đổi trạng thái trong registry `capabilities.ts` và `taki/AUDIT.md` khi đủ ba điều kiện:

- có unit test cho các trường hợp lỗi nêu trên;
- có E2E trong `tests/e2e/p2.mjs`;
- tài liệu đã cập nhật: `docs/HUONG_DAN_SU_DUNG.md` và tài liệu cho IT `docs/QUAN_TRI_TO_CHUC.md`.

Trạng thái cao nhất đạt được trong container là **Có, cần kiểm thử**, vì chưa thử với OneDrive, Google Drive hay Dropbox thật và chưa thử trên Windows hoặc macOS.
