# Thông báo bên thứ ba

TAKI Office Việt (MIT) đóng gói các thư viện mã nguồn mở sau. Giấy phép đầy đủ nằm trong từng gói tại `node_modules/<gói>/LICENSE` và được giữ trong bản phát hành.

| Gói | Phiên bản | Giấy phép |
| --- | --- | --- |
| @codemirror/lang-html | 6.4.9 | MIT |
| @codemirror/lang-markdown | 6.3.1 | MIT |
| @codemirror/search | 6.5.8 | MIT |
| @modelcontextprotocol/sdk | 1.0.4 | MIT |
| @tiptap/extension-color | 2.10.3 | MIT |
| @tiptap/extension-font-family | 2.10.3 | MIT |
| @tiptap/extension-highlight | 2.10.3 | MIT |
| @tiptap/extension-image | 2.10.3 | MIT |
| @tiptap/extension-table | 2.10.3 | MIT |
| @tiptap/extension-table-cell | 2.10.3 | MIT |
| @tiptap/extension-table-header | 2.10.3 | MIT |
| @tiptap/extension-table-row | 2.10.3 | MIT |
| @tiptap/extension-text-align | 2.10.3 | MIT |
| @tiptap/extension-text-style | 2.10.3 | MIT |
| @tiptap/extension-underline | 2.10.3 | MIT |
| @tiptap/pm | 2.10.3 | MIT |
| @tiptap/react | 2.10.3 | MIT |
| @tiptap/starter-kit | 2.10.3 | MIT |
| codemirror | 6.0.1 | MIT |
| docx | 9.0.3 | MIT |
| exceljs | 4.4.0 | MIT |
| fast-formula-parser | 1.0.19 | MIT |
| fast-xml-parser | 4.5.1 | MIT |
| jszip | 3.10.1 | (MIT OR GPL-3.0-or-later) |
| mammoth | 1.8.0 | BSD-2-Clause |
| markdown-it | 14.1.0 | MIT |
| markdown-it-task-lists | 2.1.1 | ISC |
| node-html-parser | 6.1.13 | MIT |
| pdf-lib | 1.17.1 | MIT |
| pdfjs-dist | 4.10.38 | Apache-2.0 |
| pptxgenjs | 3.12.0 | MIT |
| react | 18.3.1 | MIT |
| react-dom | 18.3.1 | MIT |
| zod | 3.23.8 | MIT |

| @fontsource/jetbrains-mono (JetBrains Mono) | 5.1.1 | OFL-1.1 |
| JetBrains Mono Regular TTF (`packages/pdf-ops/assets`, phông lớp chữ PDF sau OCR) | 2.304 | OFL-1.1 |
| @pdf-lib/fontkit | 1.1.1 | MIT |
| Liberation Sans Regular TTF (`packages/pdf-ops/assets`, phông thay thế khi sửa chữ PDF) | 2.1.5 | OFL-1.1 |
| utif2 (giải mã TIFF: CCITT G3/G4, predictor, đổi màu; LZW/PackBits/Deflate do mã riêng có giới hạn) | 4.1.0 | MIT |
| pako (giải nén Deflate theo khúc có trần đầu ra: TIFF, luồng nội dung PDF khi sửa) | 1.0.11 | MIT AND Zlib |

| tesseract.js / tesseract.js-core | 5.1.1 | Apache-2.0 |
| @tesseract.js-data/vie, @tesseract.js-data/eng (dữ liệu Tesseract) | 1.0.0 | Apache-2.0 |
| katex | 0.16.11 | MIT |
| mermaid | 11.4.1 | MIT |
| diff | 7.0.0 | BSD-3-Clause |

## Định nghĩa dữ liệu chuyển thể

- Định nghĩa 74 kiểu bảng dựng sẵn của PowerPoint trong `packages/pptx-engine/src/tablestyles.ts` được chuyển thể từ `oox/source/drawingml/table/predefined-table-styles.cxx` của LibreOffice (Mozilla Public License 2.0, https://www.libreoffice.org/), tham khảo bản chuyển sang JavaScript trong gói npm `@aiden0z/pptx-renderer` 1.4.0 (Apache-2.0). Không mã nào của hai dự án được đóng gói; chỉ bảng tham số (vùng, màu theme, tint/shade/alpha, viền) được viết lại.

Electron và Chromium: MIT/BSD — xem `LICENSES.chromium.html` trong gói cài đặt.
