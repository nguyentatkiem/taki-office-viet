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

Không có dữ liệu thật hay dữ liệu cá nhân.
