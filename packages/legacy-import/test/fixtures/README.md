# Tệp mẫu định dạng cũ/ODF (dữ liệu hư cấu)

Tạo bằng LibreOffice từ các mẫu hư cấu trong `taki/templates/` (bao-gia.docx, thu-chi.xlsx, bao-cao-tuan.pptx)
và một bản trình chiếu nhỏ dựng bằng pptxgenjs (ke-hoach):

```bash
soffice --headless --convert-to doc  taki/templates/bao-gia.docx
soffice --headless --convert-to odt  taki/templates/bao-gia.docx
soffice --headless --convert-to xls  taki/templates/thu-chi.xlsx
soffice --headless --convert-to ods  taki/templates/thu-chi.xlsx
soffice --headless --convert-to odp  taki/templates/bao-cao-tuan.pptx
soffice --headless --convert-to ppt  ke-hoach.pptx && gzip -9 ke-hoach.ppt   # ảnh thu nhỏ trong .ppt rất lớn → nén
```

`dinh-dang.ppt.gz` (chữ có định dạng, hình tô màu, ảnh PNG, màu nền) dựng bằng `src/dinh-dang-pptx.cjs` (pptxgenjs) rồi:

```bash
node src/dinh-dang-pptx.cjs dinh-dang.pptx && soffice --headless --convert-to ppt dinh-dang.pptx && gzip -9 dinh-dang.ppt
```

`nhom1.doc` (2 phần dọc/ngang, đầu/chân trang có trang đầu riêng và số trang, chú thích cuối trang/cuối tài liệu, nền ô bảng,
ảnh EMF/WMF) và `nhom1.ppt.gz` (slide cái có hình trang trí, xoay/lật, lề chữ, bảng có ô gộp, biểu đồ):

```bash
soffice --headless --convert-to emf src/nhom1-hinh.svg && soffice --headless --convert-to wmf src/nhom1-hinh.svg  # ảnh đã nhúng sẵn trong .fodt
soffice --headless --convert-to doc src/nhom1-doc.fodt && mv nhom1-doc.doc nhom1.doc
node src/nhom1-pptx.cjs nhom1.pptx && soffice --headless --convert-to ppt nhom1.pptx && gzip -9 nhom1.ppt
```

`nhom1-rasoat.doc` (chú thích có ảnh, hai danh sách đánh số riêng với mức a)/i., danh sách chấm, đầu/chân trang chẵn–lẻ có ảnh,
hai phần) — sinh từ `src/nhom1-rasoat.fodt`:

```bash
soffice --headless --convert-to doc src/nhom1-rasoat.fodt
```

`nhom1-chu-thich-hong.doc.gz`: tài liệu một chú thích cuối trang + một chú thích cuối tài liệu, mỗi chú thích là 10.100 chữ "Q"
(LibreOffice → .doc); sau đó 10.050 ký tự đầu của dãy "Q" thứ nhất trong luồng WordDocument được thay bằng 0x13 (mở trường)
để chú thích đó không đọc được — kiểm tra không còn dấu tham chiếu treo và chú thích còn lại vẫn giữ.

`encrypted/`: tệp có mật khẩu do LibreOffice (UNO) tạo — xem `encrypted.test.ts`.

Không có dữ liệu thật hay dữ liệu cá nhân.
