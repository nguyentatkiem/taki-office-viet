// Sinh tệp mẫu HƯ CẤU cho đối soát (VN-06). Tên cột mô phỏng tệp xuất của sàn nhưng KHÔNG phải định dạng chính thức.
// Chạy: node taki/examples/recon/make-fixtures.mjs
import ExcelJS from "exceljs";
import { writeFileSync } from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const dir = path.dirname(fileURLToPath(import.meta.url));
const csv = (rows, d = ";") => "﻿" + rows.map((r) => r.map((v) => (/[";\n,]/.test(String(v)) ? `"${String(v).replace(/"/g, '""')}"` : v)).join(d)).join("\r\n") + "\r\n";

// Shopee · đơn hàng (CSV ; UTF-8 BOM, tiền kiểu Việt Nam, ngày dd/mm/yyyy)
writeFileSync(
  path.join(dir, "shopee-don-hang-2026-01.csv"),
  csv([
    ["Mã đơn hàng", "Tên shop", "Ngày đặt hàng", "Trạng thái đơn hàng", "Tổng giá trị đơn hàng", "Số tiền hoàn"],
    ["2601010001SP", "Minh An Store", "01/01/2026 09:12", "Hoàn thành", "1.250.000", "0"],
    ["2601050002SP", "Minh An Store", "05/01/2026 14:30", "Hoàn thành", "1.100.000", "0"], // FLOW-05: quyết toán 1.050.000 → −50.000
    ["2601080003SP", "Minh An Store", "08/01/2026 10:00", "Hoàn thành", "500.000", "200.000"], // hoàn một phần
    ["2601280004SP", "Minh An Store", "28/01/2026 20:45", "Hoàn thành", "640.000", "0"], // quyết toán tháng sau
    ["2601120005SP", "Minh An Store", "12/01/2026 08:00", "Hoàn thành", "800.000", "0"],
    ["2601120005SP", "Minh An Store", "12/01/2026 08:00", "Hoàn thành", "800.000", "0"], // dòng trùng hoàn toàn
    ["2601150006SP", "Minh An Store", "15/01/2026 11:11", "Hoàn thành", "450.000", "0"], // phí ghi số âm
    ["2601200007SP", "Minh An Store", "20/01/2026 16:00", "Đang giao", "990.000", "0"], // chờ quyết toán
    ["2601220008SP", "Minh An Store", "22/01/2026 09:30", "Hoàn thành", "375.000", "0"], // thiếu quyết toán → Chưa đủ dữ liệu
    ["2601230009SP", "Minh An Store", "23/01/2026 13:00", "Đã hủy", "620.000", "0"],
    ["2601100010SP", "Minh An Outlet", "10/01/2026 10:10", "Hoàn thành", "300.000", "0"], // shop thứ hai
    ["0002601110SP", "Minh An Outlet", "11/01/2026 10:10", "Hoàn thành", "210.000", "0"], // mã có số 0 đầu
  ]),
);

// Shopee · doanh thu đã quyết toán (CSV ;)
writeFileSync(
  path.join(dir, "shopee-doanh-thu-da-quyet-toan-2026-01.csv"),
  csv([
    ["Mã đơn hàng", "Ngày quyết toán", "Số tiền đã thanh toán", "Phí cố định", "Phí thanh toán", "Phí dịch vụ", "Số tiền thực nhận"],
    ["2601010001SP", "04/01/2026", "1.250.000", "25.000", "12.500", "0", "1.212.500"],
    ["2601050002SP", "09/01/2026", "1.050.000", "22.000", "10.500", "0", "1.017.500"],
    ["2601080003SP", "12/01/2026", "300.000", "6.000", "3.000", "0", "291.000"],
    ["2601280004SP", "03/02/2026", "640.000", "12.800", "6.400", "0", "620.800"],
    ["2601120005SP", "15/01/2026", "800.000", "16.000", "8.000", "0", "776.000"],
    ["2601150006SP", "18/01/2026", "450.000", "-9.000", "-4.500", "-1.500", "435.000"],
    ["2601100010SP", "13/01/2026", "300.000", "6.000", "3.000", "0", "291.000"],
    ["0002601110SP", "14/01/2026", "210.000", "4.200", "2.100", "0", "203.700"],
  ]),
);

// TikTok Shop · đơn hàng (CSV , tiếng Anh, ngày ISO kèm giờ)
writeFileSync(
  path.join(dir, "tiktok-orders-2026-01.csv"),
  csv(
    [
      ["Order ID", "Order Status", "Order create time", "Currency", "Order Amount", "Refund Amount"],
      ["579201110001", "Completed", "2026-01-10 14:22:01", "VND", "2000000", "0"],
      ["579201110002", "Completed", "2026-01-11 09:05:00", "USD", "12.50", "0"], // khác loại tiền
      ["579201110003", "Completed", "2026-01-18 19:40:10", "VND", "1500000", "0"],
    ],
    ",",
  ),
);

// TikTok Shop · quyết toán (XLSX)
const wb = new ExcelJS.Workbook();
const ws = wb.addWorksheet("Settlement");
ws.addRow(["Order ID", "Settlement time", "Settlement Amount", "Transaction fee", "Commission fee", "Total settlement amount", "Currency"]);
ws.addRow(["579201110001", new Date(Date.UTC(2026, 0, 14)), 2000000, -40000, -20000, 1940000, "VND"]);
ws.addRow(["579201110002", new Date(Date.UTC(2026, 0, 15)), 12.5, -0.25, -0.13, 12.12, "USD"]);
ws.addRow(["579201110003", new Date(Date.UTC(2026, 0, 22)), 1480000, -30000, -15000, 1435000, "VND"]); // lệch −20.000
ws.addRow(["579201119999", new Date(Date.UTC(2026, 0, 25)), 350000, -7000, -3500, 339500, "VND"]); // không có đơn
ws.getColumn(1).numFmt = "@";
writeFileSync(path.join(dir, "tiktok-settlement-2026-01.xlsx"), Buffer.from(await wb.xlsx.writeBuffer()));

// Ngày mơ hồ: 03/04/26 có thể là 3/4 hoặc 4/3
writeFileSync(
  path.join(dir, "shopee-ngay-mo-ho.csv"),
  csv([
    ["Mã đơn hàng", "Ngày đặt hàng", "Trạng thái đơn hàng", "Tổng giá trị đơn hàng"],
    ["2604030001SP", "03/04/26", "Hoàn thành", "100.000"],
  ]),
);
console.log("Đã sinh tệp mẫu đối soát vào", dir);
