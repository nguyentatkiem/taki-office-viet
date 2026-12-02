# Quản trị tổ chức — hướng dẫn cho bộ phận IT

TAKI Office Việt không có máy chủ quản trị. Tổ chức quản lý ứng dụng bằng **một tệp chính sách JSON** (`policy.json`) đặt trong thư mục hệ thống mà chỉ quản trị viên ghi được. Người dùng thường không sửa hay vô hiệu hóa được tệp này. Đặc tả gốc: `docs/P2_DAC_TA.md` §1 (ORG-01).

Tệp ví dụ đầy đủ (tổ chức hư cấu): [`taki/policy.example.json`](../taki/policy.example.json).

## 1. Vị trí tệp

| Hệ điều hành | Đường dẫn | Ai ghi được |
| --- | --- | --- |
| Windows | `%ProgramData%\TAKI Office\policy.json` (thường là `C:\ProgramData\TAKI Office\policy.json`) | Administrators |
| macOS | `/Library/Application Support/TAKI Office/policy.json` | root/admin |
| Linux | `/etc/taki-office/policy.json` | root |

- Ứng dụng **đọc chính sách một lần lúc khởi động**. Sau khi đổi tệp, người dùng phải thoát hẳn ứng dụng và mở lại.
- Không có tệp: ứng dụng chạy như bình thường, mọi cài đặt do người dùng quyết định.
- Biến môi trường `TAKI_POLICY_FILE` chỉ có tác dụng ở bản phát triển (chưa đóng gói). Bản cài đặt luôn đọc đúng vị trí hệ thống ở trên.
- Hãy đặt quyền để người dùng **chỉ đọc** được tệp. Nếu người dùng ghi được tệp, họ tự nới được quyền.

## 2. Quy tắc đọc tệp — “hỏng thì đóng”

| Tình huống | Ứng dụng làm gì |
| --- | --- |
| JSON hỏng, không đọc được, không phải đối tượng, hoặc lớn hơn 256 KB | Mọi mục có thể nới quyền bị đặt ở **mức hạn chế nhất** (bảng dưới). Lỗi hiện trong Cài đặt → Tổ chức |
| Một mục sai kiểu (ví dụ `"ai": { "enabled": "không" }`) | Chỉ mục đó bị đặt ở mức hạn chế nhất; các mục khác vẫn áp dụng |
| Khóa không biết (ví dụ do tệp viết cho bản mới hơn) | Bỏ qua và báo cảnh báo |
| `schemaVersion` lớn hơn bản ứng dụng | Cảnh báo; vẫn áp dụng các mục đã biết |
| `features` sai kiểu | Không tắt được năng lực nào — báo lỗi để IT sửa |

Mức hạn chế nhất khi một mục hỏng:

| Mục | Giá trị khi hỏng |
| --- | --- |
| `ai` | `{ "enabled": false }` — tắt Trợ lý AI |
| `templates` | `{ "allowOnline": false, "allowUserCatalogs": false }` |
| `sync` | `{ "enabled": false }` |
| `collab` | `{ "enabled": true, "enforceLocks": true }` |
| `integrations` | `{ "allowMcpRegister": false }` |
| `profile` | `{ "locked": true }` |
| `organization`, `settings` | Bỏ qua mục hỏng (không nới quyền gì) |

## 3. Các khóa

Mọi khóa đều **tùy chọn**. Khóa không đặt nghĩa là không hạn chế: người dùng tự quyết định như khi không có chính sách.

### `schemaVersion`

Số nguyên, hiện là `1`.

### `organization`

| Khóa | Kiểu | Ý nghĩa |
| --- | --- | --- |
| `name` | chuỗi (bắt buộc nếu có mục này) | Tên hiển thị trong Cài đặt → Tổ chức |
| `supportContact` | chuỗi | Cách liên hệ IT, hiển thị cho người dùng |

### `ai` — Trợ lý AI

| Khóa | Kiểu | Mặc định | Ý nghĩa |
| --- | --- | --- | --- |
| `enabled` | true/false | không giới hạn | `false`: tắt hẳn Trợ lý AI. Không gửi được gì, không lưu khóa API mới (xóa khóa cũ vẫn được), nút AI trong trình biên tập tắt kèm lý do |
| `allowedProviders` | mảng `"ollama"`, `"openai-compatible"`, `"anthropic"` | mọi nhà cung cấp | Chỉ cho phép các nhà cung cấp này |
| `allowedOrigins` | mảng origin `scheme://host[:port]` | mọi máy chủ | Chỉ gửi tới đúng các origin này. Không ghi đường dẫn (`/v1`) và không ghi tên đăng nhập |
| `allowCloud` | true/false | `true` | `false`: chỉ cho phép máy chủ trên chính máy này (localhost, 127.0.0.1, ::1) |

Các khóa này được kiểm tra ở tiến trình chính của ứng dụng mỗi lần gửi, kiểm tra kết nối, tải danh sách mô hình, lưu khóa API và lưu cài đặt AI. Giao diện chỉ phản ánh lại kết quả. Tắt năng lực `AG-04` hoặc `AG-05` trong `features.disabled` có tác dụng như `enabled: false`.

### `templates` — kho mẫu trực tuyến (TPL-01)

| Khóa | Kiểu | Ý nghĩa |
| --- | --- | --- |
| `allowOnline` | true/false | `false`: tắt thẻ Trực tuyến của Kho mẫu |
| `catalogs` | mảng `{ "name", "url" }` | Danh mục do tổ chức chỉ định (thay danh sách mặc định) |
| `allowUserCatalogs` | true/false | `false`: người dùng không tự thêm được danh mục |
| `trustedKeys` | mảng khóa công khai Ed25519, base64 (32 byte) | Khóa được tin để ký danh mục. Tạo bằng `node scripts/catalog.mjs keygen` |

### `sync` — đồng bộ qua thư mục (SYNC-01)

| Khóa | Kiểu | Ý nghĩa |
| --- | --- | --- |
| `enabled` | true/false | `false`: tắt đồng bộ |
| `folder` | chuỗi | Thư mục đồng bộ bắt buộc. Có thể dùng `%USERNAME%`, `%HOME%` hoặc `~` ở đầu. Ví dụ `%HOME%/OneDrive - Ví Dụ/TAKI` |
| `allowUserFolder` | true/false | `false`: người dùng không chọn được thư mục khác |

### `collab` — cộng tác trên thư mục dùng chung (COLLAB-01)

| Khóa | Kiểu | Ý nghĩa |
| --- | --- | --- |
| `enabled` | true/false | `false`: không ghi và không đọc tệp khóa sửa |
| `staleLockMinutes` | số nguyên 2–120 (mặc định 5) | Khóa sửa không được cập nhật quá số phút này thì coi là bỏ rơi |
| `enforceLocks` | true/false | `true`: tệp đang có người khác sửa chỉ mở được ở chế độ chỉ đọc hoặc mở bản sao. Không còn lựa chọn “Vẫn sửa” |

### `profile` — hồ sơ doanh nghiệp (VN-04)

| Khóa | Kiểu | Ý nghĩa |
| --- | --- | --- |
| `profiles` | mảng đối tượng, mỗi trường là chuỗi (tối đa 20 hồ sơ) | Hồ sơ do tổ chức cấp. Hiện **chỉ đọc**, ghi chú “của tổ chức”, đứng đầu danh sách trong công cụ Hồ sơ và điền mẫu và trong nguồn trộn thư. Các trường: `id`, `name`, `taxCode`, `address`, `phone`, `email`, `signer`, `signerTitle`. Hồ sơ của tổ chức không hỗ trợ logo |
| `locked` | true/false | `true`: người dùng không tạo, sửa hay xóa được hồ sơ riêng. Ứng dụng từ chối ghi dữ liệu hồ sơ ở tiến trình chính. Hồ sơ riêng đã có vẫn chọn được để điền |

### `settings` — cài đặt bị ép

Các khóa dưới đây được ép giá trị. Người dùng thấy biểu tượng khóa kèm dòng “Do tổ chức quản lý” và không đổi được. Giá trị ép không ghi đè cài đặt riêng của người dùng: gỡ chính sách thì cài đặt cũ quay lại.

| Khóa | Kiểu | Ý nghĩa |
| --- | --- | --- |
| `autosaveRecoverySeconds` | số nguyên 5–600 | Chu kỳ lưu bản nháp phục hồi (giây) |
| `outputFolder` | chuỗi (có thể dùng `%USERNAME%`, `%HOME%`, `~`) | Thư mục xuất mặc định |
| `locale` | `"vi"` hoặc `"en"` | Ngôn ngữ giao diện |

### `features.disabled` — tắt năng lực

Mảng ID năng lực, ví dụ `["VN-06", "PDF-05"]`. Danh sách ID và tên xem bằng lệnh `taki-office capabilities` hoặc trong Cài đặt → Năng lực bản build. Năng lực bị tắt vẫn hiện nút, nhưng nút bị tắt kèm lý do “Tổ chức của bạn đã tắt chức năng này.”. Hiện ứng dụng áp dụng việc tắt cho:

- công cụ: `VN-04` (Hồ sơ và điền mẫu), `VN-05` (Công cụ tiếng Việt), `VN-06` (Đối soát);
- Trợ lý AI: `AG-04`, `AG-05`;
- Word: `DOC-07` (So sánh), `DOC-08` (Mục lục, trộn thư), `VN-08` (Chính tả);
- Excel: `XLS-07` (Biểu đồ);
- PDF: `PDF-05` (OCR, chuyển sang Word), `PDF-06` (Che dữ liệu, chữ ký ảnh).

### `integrations`

| Khóa | Kiểu | Ý nghĩa |
| --- | --- | --- |
| `allowMcpRegister` | true/false | `false`: ứng dụng không đăng ký máy chủ MCP với Claude Code hoặc Codex (nút Đăng ký bị tắt, tiến trình chính từ chối) |

## 4. Triển khai

Luôn kiểm tra tệp trước khi phát hành (xem mục 5).

### Windows — Group Policy (GPO)

1. Đặt `policy.json` trên một thư mục chia sẻ chỉ đọc, ví dụ `\\fileserver\deploy\taki\policy.json`.
2. Group Policy Management → tạo GPO gắn với OU chứa máy tính → **Computer Configuration → Preferences → Windows Settings → Files**.
3. Tạo mục mới:
   - **Action:** Replace.
   - **Source:** `\\fileserver\deploy\taki\policy.json`.
   - **Destination:** `%ProgramDataDir%\TAKI Office\policy.json`.
4. GPO áp theo máy, tệp do SYSTEM ghi. Kiểm tra quyền NTFS của `C:\ProgramData\TAKI Office`: Users chỉ có quyền Read.

### Windows — Microsoft Intune

Dùng một script PowerShell (Devices → Scripts, chạy với quyền SYSTEM) hoặc gói Win32 để chép tệp:

```powershell
$dir = Join-Path $env:ProgramData "TAKI Office"
New-Item -ItemType Directory -Force -Path $dir | Out-Null
Copy-Item -Force ".\policy.json" (Join-Path $dir "policy.json")
icacls $dir /inheritance:r /grant:r "SYSTEM:(OI)(CI)F" "Administrators:(OI)(CI)F" "Users:(OI)(CI)RX" | Out-Null
```

### macOS — MDM hoặc gói .pkg

- Tạo gói `.pkg` cài tệp vào `/Library/Application Support/TAKI Office/policy.json`, chủ sở hữu `root:wheel`, quyền `644`. Phát hành gói qua MDM (Jamf, Intune, Kandji…).
- Hoặc dùng script MDM chạy bằng root:

```bash
mkdir -p "/Library/Application Support/TAKI Office"
cp policy.json "/Library/Application Support/TAKI Office/policy.json"
chown root:wheel "/Library/Application Support/TAKI Office/policy.json"
chmod 644 "/Library/Application Support/TAKI Office/policy.json"
```

### Linux

```bash
sudo install -D -o root -g root -m 644 policy.json /etc/taki-office/policy.json
```

Có thể phân phối bằng Ansible, Puppet, Salt, hoặc đóng gói thành `.deb`/`.rpm` riêng của tổ chức.

## 5. Kiểm tra

**Trước khi triển khai**, chạy trên máy IT:

```bash
taki-office policy check policy.json
```

Lệnh in JSON gồm:

- `ok`: true nếu không có lỗi;
- `errors` và `warnings`;
- `effective`: chính sách mà ứng dụng sẽ thực sự áp dụng, đã tính phần đóng cho mục hỏng.

Mã thoát là `0` khi hợp lệ và `3` khi có lỗi, nên script triển khai có thể dừng lại khi tệp sai.

**Trên máy người dùng sau khi triển khai:**

```bash
taki-office policy show
```

Lệnh đọc tệp ở vị trí hệ thống. Thêm `--file <đường dẫn>` để xem một tệp khác. Trong ứng dụng, Cài đặt → **Tổ chức** cho thấy:

- tên tổ chức và cách liên hệ IT;
- đường dẫn tệp chính sách đang dùng;
- danh sách hạn chế đang áp dụng;
- lỗi (khung đỏ) và cảnh báo.

Ở bản cài đặt, lệnh CLI nằm trong thư mục cài đặt: `resources/cli/taki-office.mjs`. Chạy lệnh bằng chính ứng dụng ở chế độ Node:

```bash
ELECTRON_RUN_AS_NODE=1 "<đường dẫn ứng dụng>" "<thư mục cài đặt>/resources/cli/taki-office.mjs" policy show
```

## 6. Giới hạn hiện tại

- Chính sách chỉ đọc lúc khởi động. Không có cơ chế đẩy thay đổi khi ứng dụng đang chạy.
- CLI và máy chủ MCP **chưa** áp `features.disabled` cho các lệnh của chúng. Lệnh `capabilities` vẫn liệt kê trạng thái của bản build.
- Chưa có nhật ký kiểm toán tập trung, và chưa phân quyền theo từng người dùng. Các chức năng này cần máy chủ, nằm ngoài phạm vi P2 hiện tại.
- Chưa kiểm thử trên máy Windows hoặc macOS được quản lý thật. Đường dẫn và quyền ở trên lấy theo tài liệu của từng hệ điều hành.
