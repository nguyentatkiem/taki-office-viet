# Quản trị tổ chức — hướng dẫn cho bộ phận IT

TAKI Office Việt không có máy chủ quản trị. Tổ chức quản lý ứng dụng bằng **một tệp chính sách JSON** (`policy.json`) đặt trong thư mục hệ thống mà chỉ quản trị viên ghi được. Người dùng thường không sửa hay vô hiệu hóa được tệp này. Đặc tả gốc: `docs/P2_DAC_TA.md` §1 (ORG-01).

Tệp ví dụ đầy đủ (tổ chức hư cấu): [`taki/policy.example.json`](../taki/policy.example.json).

## 1. Vị trí tệp

| Hệ điều hành | Đường dẫn | Ai ghi được |
| --- | --- | --- |
| Windows | `C:\ProgramData\TAKI Office\policy.json` (cố định — xem lưu ý dưới) | Administrators |
| macOS | `/Library/Application Support/TAKI Office/policy.json` | root/admin |
| Linux | `/etc/taki-office/policy.json` | root |

- Ứng dụng **đọc chính sách một lần lúc khởi động**. Sau khi đổi tệp, người dùng phải thoát hẳn ứng dụng và mở lại.
- Không có tệp: ứng dụng chạy như bình thường, mọi cài đặt do người dùng quyết định.
- Biến môi trường `TAKI_POLICY_FILE` chỉ có tác dụng ở bản phát triển (chưa đóng gói). Bản cài đặt luôn đọc đúng vị trí hệ thống ở trên.
- Hãy đặt quyền để người dùng **chỉ đọc** được tệp. Nếu người dùng ghi được tệp, họ tự nới được quyền.
- **Windows:** bản cài đặt luôn đọc `C:\ProgramData\TAKI Office\policy.json` và **không** dùng biến `%ProgramData%`, vì người dùng tự đặt được biến này (`set ProgramData=%TEMP%`) để gỡ chính sách. Máy cài Windows trên ổ khác `C:` vẫn phải đặt tệp ở đúng đường dẫn này.
- **Windows — tạo thư mục trước và đặt quyền:** mặc định, Users được tạo thư mục con trong `C:\ProgramData` và trở thành chủ sở hữu (CREATOR OWNER) của thư mục đó. Người dùng tạo sẵn `TAKI Office\` trước khi IT triển khai sẽ thay hoặc xóa được `policy.json` về sau. Vì vậy script triển khai phải **tạo thư mục, gỡ kế thừa và đặt lại chủ sở hữu/quyền** (xem mục 4), kể cả khi thư mục đã có sẵn.
- Tệp có thể lưu UTF-8 (có hoặc không BOM) hoặc UTF-16 có BOM (mặc định của `Out-File`/`>` trong Windows PowerShell 5.1).

## 2. Quy tắc đọc tệp — “hỏng thì đóng”

| Tình huống | Ứng dụng làm gì |
| --- | --- |
| JSON hỏng, không đọc được, không phải đối tượng, hoặc lớn hơn 256 KB | Mọi mục có thể nới quyền bị đặt ở **mức hạn chế nhất** (bảng dưới). Lỗi hiện trong Cài đặt → Tổ chức |
| Một mục sai kiểu (ví dụ `"ai": { "enabled": "không" }`) | Chỉ mục đó bị đặt ở mức hạn chế nhất; các mục khác vẫn áp dụng |
| Mục cấp ngoài không biết (ví dụ `"AI"` thay vì `"ai"`, hoặc mục của bản mới hơn) | Bỏ qua và báo **cảnh báo**; `policy check` coi là thất bại (mục 5) |
| Khóa không biết **bên trong** một mục (ví dụ `"ai": { "enable": false }` gõ nhầm `enabled`) | Mục đó bị coi là hỏng → đặt ở **mức hạn chế nhất**, lỗi nêu tên khóa. Gõ nhầm tên khóa hạn chế mà chỉ bỏ qua thì chính sách âm thầm mất tác dụng |
| `schemaVersion` lớn hơn bản ứng dụng | Cảnh báo; vẫn áp dụng các mục đã biết |
| Phần tử sai trong `features.disabled` (ví dụ `5`, `"khong-hop-le"`) | Chỉ bỏ phần tử đó (báo lỗi); các ID hợp lệ khác vẫn bị tắt. ID viết thường (`"vn-06"`) được chuẩn hóa thành chữ hoa. ID không có trong bản này chỉ báo cảnh báo |
| `features` sai cấu trúc hoàn toàn (không phải đối tượng, `disabled` không phải mảng) | Không tắt được năng lực nào — báo lỗi để IT sửa |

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
| `allowedOrigins` | mảng origin `scheme://host[:port]` | mọi máy chủ | Chỉ gửi tới đúng các origin này (khớp chính xác: `http://localhost:11434` khác `http://127.0.0.1:11434`). Không ghi đường dẫn (`/v1`) và không ghi tên đăng nhập. Mảng rỗng `[]` **chặn mọi** máy chủ |
| `allowCloud` | true/false | `true` | `false`: chỉ cho phép máy chủ trên chính máy này (localhost, 127.0.0.1, ::1) |

Ứng dụng **không theo chuyển hướng HTTP** khi gọi AI: máy chủ trả 3xx thì yêu cầu bị dừng (lỗi “chuyển hướng”), để nội dung và khóa API không tới origin khác origin đã được cho phép. Các khóa này được kiểm tra ở tiến trình chính của ứng dụng mỗi lần gửi, kiểm tra kết nối, tải danh sách mô hình, lưu khóa API và lưu cài đặt AI. Giao diện chỉ phản ánh lại kết quả. Tắt năng lực `AG-04` hoặc `AG-05` trong `features.disabled` có tác dụng như `enabled: false`.

### `templates` — kho mẫu trực tuyến (TPL-01)

| Khóa | Kiểu | Ý nghĩa |
| --- | --- | --- |
| `allowOnline` | true/false | `false`: tắt thẻ Trực tuyến của Kho mẫu |
| `catalogs` | mảng `{ "name", "url" }` | Danh mục do tổ chức chỉ định (thay danh sách mặc định) |
| `allowUserCatalogs` | true/false | `false`: người dùng không tự thêm được danh mục |
| `trustedKeys` | mảng khóa công khai Ed25519, base64 (32 byte) | Khóa ký các danh mục trong `catalogs`. Danh mục người dùng tự thêm vẫn phải xác nhận trên từng máy. Tạo bằng `node scripts/catalog.mjs keygen` |

### `sync` — đồng bộ qua thư mục (SYNC-01)

| Khóa | Kiểu | Ý nghĩa |
| --- | --- | --- |
| `enabled` | true/false | `false`: tắt đồng bộ |
| `folder` | chuỗi | Thư mục đồng bộ bắt buộc. Có thể dùng `%USERNAME%`, `%HOME%` hoặc `~` ở đầu. Ví dụ `%HOME%/OneDrive - Ví Dụ/TAKI` (xem “Biến trong đường dẫn” dưới) |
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

**Biến trong đường dẫn** (`sync.folder`, `settings.outputFolder`): `%USERNAME%` và `%HOME%`/`~` lấy từ tài khoản hệ điều hành đang đăng nhập, **không** từ biến môi trường `USERNAME`/`HOME`/`USERPROFILE` (người dùng tự đặt được). Tên người dùng chứa `\`, `/`, `:` hoặc `..`, hay đường dẫn kết quả chứa đoạn `..`, bị từ chối: thư mục đồng bộ khi đó bị tắt, thư mục xuất về mặc định — không rơi về thư mục người dùng tự chọn.

Khi hồ sơ bị khóa (`profile.locked`) hoặc `VN-04` bị tắt, đồng bộ (SYNC-01) **bỏ hẳn** hồ sơ doanh nghiệp: không nhận hồ sơ từ thư mục đồng bộ, không xóa hồ sơ theo máy khác.

### `features.disabled` — tắt năng lực

Mảng ID năng lực, ví dụ `["VN-06", "PDF-05"]`. Danh sách ID và tên xem bằng lệnh `taki-office capabilities` hoặc trong Cài đặt → Năng lực bản build. Năng lực bị tắt vẫn hiện nút, nhưng nút bị tắt kèm lý do “Tổ chức của bạn đã tắt chức năng này.”. Hiện ứng dụng áp dụng việc tắt cho:

- công cụ: `VN-04` (Hồ sơ và điền mẫu), `VN-05` (Công cụ tiếng Việt), `VN-06` (Đối soát);
- Trợ lý AI: `AG-04`, `AG-05`, `AG-07` (AI hàng loạt);
- Word: `DOC-07` (So sánh), `DOC-08` (Mục lục, trộn thư), `VN-08` (Chính tả);
- Excel: `XLS-07` (Biểu đồ);
- PDF: `PDF-05` (OCR, chuyển sang Word), `PDF-06` (Che dữ liệu, chữ ký ảnh).

Các ID sau được chặn cả ở **tiến trình chính** (gọi thẳng IPC từ giao diện cũng bị từ chối), không chỉ tắt nút:

| ID | Chặn ở tiến trình chính |
| --- | --- |
| `AG-04`, `AG-05` | Gửi AI, thử kết nối, tải mô hình, lưu khóa, bật AI trong cài đặt |
| `AG-07` | Mở lượt và mọi yêu cầu thuộc một lượt AI hàng loạt (`aiBatchOrgDisabled`); yêu cầu không gắn nhãn lượt nhưng dồn dập quá 12 yêu cầu/phút cũng bị coi là hàng loạt và bị chặn. AI từng đoạn vẫn theo `ai`/`AG-04/05` |
| `AG-03` | Đăng ký MCP với Claude Code/Codex |
| `TPL-01` | Tải, xem trước, cài danh mục mẫu trực tuyến |
| `SYNC-01` | Mọi thao tác đồng bộ |
| `COLLAB-01` | Không đọc, không ghi tệp khóa cộng tác (như `collab.enabled: false`) |
| `VN-04`, `VN-06` | Ghi dữ liệu của công cụ (hồ sơ doanh nghiệp, ánh xạ đối soát) |

Các ID còn lại (chức năng trong từng trình biên tập) chỉ tắt ở giao diện.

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
4. GPO áp theo máy, tệp do SYSTEM ghi. Đặt quyền NTFS cho `C:\ProgramData\TAKI Office` bằng GPO (**Computer Configuration → Policies → Windows Settings → Security Settings → File System**): chủ sở hữu Administrators, Users chỉ Read & Execute, thay quyền trên mọi đối tượng con — để thư mục người dùng tạo sẵn cũng bị đặt lại (xem mục 1).

### Windows — Microsoft Intune

Dùng một script PowerShell (Devices → Scripts, chạy với quyền SYSTEM) hoặc gói Win32 để chép tệp:

```powershell
$dir = "C:\ProgramData\TAKI Office"   # đường dẫn cố định, không dùng $env:ProgramData
New-Item -ItemType Directory -Force -Path $dir | Out-Null
# Thư mục có thể do người dùng tạo sẵn: lấy lại chủ sở hữu và đặt lại quyền trước khi chép tệp.
icacls $dir /setowner "*S-1-5-32-544" /T /C | Out-Null
icacls $dir /inheritance:r /grant:r "*S-1-5-18:(OI)(CI)F" "*S-1-5-32-544:(OI)(CI)F" "*S-1-5-32-545:(OI)(CI)RX" /T /C | Out-Null
Copy-Item -Force ".\policy.json" (Join-Path $dir "policy.json")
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

- `ok`: true nếu không có lỗi **và** không có cảnh báo (mục lạ, ID năng lực không có trong bản này). Thêm `--allow-warnings` nếu cố ý triển khai chính sách viết cho bản mới hơn;
- `errors` và `warnings`;
- `effective`: chính sách mà ứng dụng sẽ thực sự áp dụng, đã tính phần đóng cho mục hỏng.

Mã thoát là `0` khi hợp lệ và `3` khi có lỗi hoặc cảnh báo, nên script triển khai có thể dừng lại khi tệp sai.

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

## 6. Mạng: proxy công ty và chống DNS rebinding

Kho mẫu trực tuyến (TPL-01) và Trợ lý AI (AG-04) tải dữ liệu từ **tiến trình chính** qua một lớp tải riêng:

- **Proxy:** ứng dụng hỏi cấu hình proxy của hệ điều hành (kể cả tệp PAC) qua Electron; nếu không có, dùng biến môi trường `HTTPS_PROXY` / `HTTP_PROXY` / `ALL_PROXY` và `NO_PROXY` (hỗ trợ `*`, tên miền — khớp cả tên miền con, `.tên-miền`, `máy:cổng`, `[IPv6]:cổng`, dải CIDR như `10.0.0.0/8`). Loại proxy được hỗ trợ:
  - **HTTP** (`PROXY` trong PAC, `http://` trong biến môi trường): đường hầm `CONNECT`, proxy phân giải tên.
  - **SOCKS** (từ 0.6.x): PAC `SOCKS`/`SOCKS4` → SOCKS4, ứng dụng tự phân giải và gửi IPv4 đã kiểm; PAC `SOCKS5` → SOCKS5, proxy phân giải tên (như Chrome). Biến môi trường theo quy ước của curl: `socks4://` và `socks5://` = phân giải **tại máy** rồi gửi IP đã kiểm (chống DNS rebinding đầy đủ); `socks4a://` và `socks5h://` = proxy phân giải. Ví dụ `ALL_PROXY=socks5h://proxy.congty.vn:1080`.
  - **Không hỗ trợ:** proxy `https://` (TLS tới chính proxy), `QUIC`. Mục không hỗ trợ trong PAC bị bỏ qua để thử mục kế tiếp; nếu **chỉ** có mục không hỗ trợ thì ứng dụng **báo lỗi** (`netProxyUnsupported`) chứ không tự đi thẳng ra ngoài.

  Khi PAC liệt kê nhiều proxy, ứng dụng chỉ chuyển sang mục kế tiếp nếu lỗi xảy ra **trước khi gửi** byte nào của yêu cầu (không gửi lặp nội dung tài liệu); chỉ **lỗi vận chuyển** (không kết nối được proxy, hết giờ, đứt kết nối) mới chuyển mục; proxy **trả lời từ chối** (CONNECT 403…, SOCKS báo “không cho phép”), lỗi chứng chỉ TLS, lỗi đăng nhập proxy và người dùng bấm Hủy không bao giờ chuyển mục (không lặng lẽ đi thẳng khi proxy cấm). Máy trong mạng nội bộ và loopback không bao giờ đi qua proxy.
- **Proxy cần đăng nhập** (từ 0.6.x): hỗ trợ HTTP `407` kiểu **Basic** và SOCKS5 tên/mật khẩu (RFC 1929; SOCKS4 chỉ gửi tên người dùng). Thứ tự lấy thông tin: (1) trong biến môi trường (`HTTPS_PROXY=http://ten:matkhau@proxy:3128`, ký tự đặc biệt mã hóa `%xx`) — nếu sai thì báo lỗi, không hỏi; (2) thông tin đã ghi nhớ; (3) hộp thoại “Đăng nhập proxy” do tiến trình chính mở (cửa sổ riêng, tắt JavaScript, chặn mọi mạng — không đi qua giao diện soạn thảo). Bị từ chối → xóa mục đã ghi nhớ (chỉ khi đó đúng là thông tin bị từ chối — không xóa thông tin mới nhập ở yêu cầu khác) và hỏi lại (tối đa 2 lần mỗi yêu cầu); nhiều yêu cầu cùng lúc chỉ mở một hộp thoại; người dùng dừng yêu cầu thì hộp thoại tự đóng và yêu cầu không được gửi; hộp thoại tự đóng sau 5 phút. Tên/mật khẩu tối đa 255 byte UTF-8 (chuẩn SOCKS5). Phím Enter = Đăng nhập. Dòng “vùng” (realm) proxy gửi được hiển thị như thông điệp **do proxy cung cấp, chưa xác minh**. “Ghi nhớ trên máy này” chỉ hiện khi hệ điều hành có kho bảo mật (Windows DPAPI, macOS Keychain, Linux Secret Service/KWallet; **không** khi Electron chỉ có `basic_text`), lưu mã hóa tại `<userData>/proxy-auth.bin` theo `kiểu:máy:cổng`; nếu không, chỉ giữ trong bộ nhớ đến khi thoát. Mật khẩu không ghi vào cài đặt, nhật ký hay mã lỗi. **NTLM / Negotiate (Kerberos) chưa hỗ trợ** — proxy chỉ chấp nhận các kiểu này cho lỗi `netProxyAuthUnsupported`; hãy bật Basic cho ứng dụng, cho đi thẳng tới máy chủ AI/kho mẫu, hoặc dùng proxy trung gian cục bộ (ví dụ cntlm/px) rồi trỏ `HTTPS_PROXY` tới đó. Lý do: cách tải hiện tại (Node `https`) giữ được ghim DNS; tầng mạng Chromium (tự làm NTLM/Kerberos) thì không.
- **TLS:** kết nối TLS đi thẳng từ ứng dụng tới máy chủ đích (proxy chỉ thấy `máy:cổng`). Ứng dụng tin: bộ chứng chỉ gốc đi kèm Node **+ kho chứng chỉ gốc của hệ điều hành** (từ 0.6.x; Windows: `LocalMachine\Root`, `CurrentUser\Root`, `LocalMachine\AuthRoot` qua `%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe` (đường dẫn tuyệt đối, không tìm theo PATH); macOS: chỉ SystemRoots và `/Library/Keychains/System.keychain` qua `/usr/bin/security` — không đọc keychain đăng nhập của người dùng; Linux: `SSL_CERT_FILE` và gói CA của bản phân phối như `/etc/ssl/certs/ca-certificates.crt`) **+ `NODE_EXTRA_CA_CERTS`**. Kho được đọc một lần mỗi phiên (khởi động lại ứng dụng sau khi IT cài CA mới); nếu đọc lỗi hoặc rỗng, ứng dụng thử lại sau 60 giây. Proxy giải mã TLS (TLS inspection): chỉ cần cài CA gốc của công ty vào kho “Trusted Root” của hệ điều hành (GPO/MDM). Lỗi chứng chỉ báo rõ bằng tiếng Việt: CA không tin cậy (`netTlsUntrusted`), hết hạn (`netTlsExpired`), sai tên miền (`netTlsName`). Giới hạn: chỉ đọc chứng chỉ có trong kho, **không** áp dụng thiết lập tin cậy chi tiết (macOS “Never Trust”, kho `Disallowed` của Windows) và không kiểm tra thu hồi (CRL/OCSP). Đọc kho Windows/macOS mới kiểm thử bằng lệnh giả lập, chưa chạy trên máy thật.
- **Chống DNS rebinding cho kho mẫu:** tên máy được phân giải **một lần**; nếu danh mục ở máy công cộng mà tên phân giải ra địa chỉ nội bộ (loopback, 10/8, 172.16/12, 192.168/16, 169.254/16, 100.64/10, IPv6 ULA/link-local/site-local/multicast, IPv4 ánh xạ hoặc nhúng trong NAT64 `64:ff9b::/96`, 6to4 `2002::/16`, ISATAP, Teredo `2001::/32`, `::/96`), ứng dụng từ chối (`catalogPrivateAddress` / `catalogRedirectPrivate`) và kết nối tới đúng địa chỉ đã kiểm. Danh mục đặt trên máy nội bộ (địa chỉ nội bộ ngay trong URL) vẫn dùng được. Qua proxy, tên do proxy phân giải: ứng dụng vẫn phân giải thử tại chỗ và từ chối nếu ra địa chỉ nội bộ; với DNS chia tách (không phân giải được tại chỗ) thì để proxy quyết định.
- Trợ lý AI cho phép máy chủ nội bộ (Ollama, LLM nội bộ) — giới hạn đích dùng `ai.allowedOrigins`. Tên máy có nhiều địa chỉ: mọi địa chỉ đều được kiểm, kết nối thử lần lượt (IPv4/IPv6). Phản hồi AI quá 4 MB bị từ chối.
- **Giới hạn tốc độ AI ở tiến trình chính** (không phụ thuộc giao diện): tối đa 120 yêu cầu và 1.000.000 ký tự mỗi phút cho mọi yêu cầu AI; vượt thì yêu cầu bị hoãn (`aiLocalRateLimited`, kèm thời gian chờ). Mỗi lượt AI hàng loạt phải được **mở** ở tiến trình chính với số mục, số ký tự và máy chủ người dùng đã đồng ý; mọi yêu cầu của lượt mang mã lượt, phải tới đúng máy chủ đó, mỗi mục gửi tối đa 5 lần và tổng ký tự (tính cả thử lại) không quá 600.000.

## 7. Giới hạn hiện tại

- Chính sách chỉ đọc lúc khởi động. Không có cơ chế đẩy thay đổi khi ứng dụng đang chạy.
- **Dữ liệu người dùng không phải ranh giới bảo mật.** Các tệp trong thư mục dữ liệu ứng dụng của người dùng (ví dụ `kv/profiles.json`) do chính người dùng sở hữu; họ sửa trực tiếp được bằng trình soạn thảo khác. Chính sách chặn các đường sửa **trong ứng dụng** (giao diện, IPC, đồng bộ), không chặn được người dùng sửa tệp của chính họ. Chính sách là công cụ quản trị cấu hình, không thay cho phân quyền của hệ điều hành.
- **Electron fuses** của bản cài đặt: tắt `NODE_OPTIONS` và tham số `--inspect`, chỉ nạp ứng dụng từ `app.asar` — để không chèn được mã vào tiến trình đang áp chính sách. `RunAsNode` **vẫn bật** vì CLI/MCP đi kèm chạy bằng `ELECTRON_RUN_AS_NODE=1`; chế độ này chạy một tiến trình Node riêng với quyền của người dùng, không chạm được vào ứng dụng đang chạy. Chưa bật kiểm tra toàn vẹn `app.asar`.
- Proxy cần đăng nhập NTLM/Kerberos, proxy `https://` chưa hỗ trợ; kho chứng chỉ hệ điều hành chưa áp dụng thiết lập “không tin”/thu hồi (xem mục 6).
- CLI và máy chủ MCP **chưa** áp `features.disabled` cho các lệnh của chúng. Lệnh `capabilities` vẫn liệt kê trạng thái của bản build.
- Chưa có nhật ký kiểm toán tập trung, và chưa phân quyền theo từng người dùng. Các chức năng này cần máy chủ, nằm ngoài phạm vi P2 hiện tại.
- Chưa kiểm thử trên máy Windows hoặc macOS được quản lý thật. Đường dẫn và quyền ở trên lấy theo tài liệu của từng hệ điều hành.
