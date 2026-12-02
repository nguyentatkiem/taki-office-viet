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

`encrypted/`: tệp có mật khẩu do LibreOffice (UNO) tạo — xem `encrypted.test.ts`.

Không có dữ liệu thật hay dữ liệu cá nhân.
