# Tệp mẫu đối soát (hư cấu)

Dữ liệu và tên cột trong thư mục này là **hư cấu**, dùng để kiểm thử công cụ *Đối soát và báo cáo* (VN-06/VN-07).
Tên cột mô phỏng cách đặt tên thường gặp nhưng **không phải định dạng xuất chính thức** của Shopee hay TikTok Shop —
khi dùng tệp thật, hãy kiểm tra màn hình *Mapping* trước khi đối soát.

| Tệp | Nội dung | Ca kiểm thử |
| --- | --- | --- |
| `shopee-don-hang-2026-01.csv` | Đơn hàng Shopee, 2 shop | khớp, FLOW-05 (−50.000), hoàn một phần, chuyển kỳ, trùng dòng, chờ quyết toán, thiếu quyết toán, đơn hủy, mã có số 0 đầu |
| `shopee-doanh-thu-da-quyet-toan-2026-01.csv` | Quyết toán Shopee | phí ghi số dương và số âm |
| `tiktok-orders-2026-01.csv` | Đơn TikTok (tiếng Anh, ngày ISO) | dòng USD |
| `tiktok-settlement-2026-01.xlsx` | Quyết toán TikTok (XLSX) | lệch −20.000, quyết toán không có đơn |
| `shopee-ngay-mo-ho.csv` | Ngày `03/04/26` | ngày mơ hồ dmy/mdy |

Sinh lại: `node taki/examples/recon/make-fixtures.mjs`.
