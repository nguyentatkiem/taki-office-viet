// Sinh bộ mẫu Việt P0 (VN-03): Báo giá (DOCX), Thu chi (XLSX), Báo cáo tuần (PPTX).
// Dữ liệu là dữ liệu giả. Chạy lại an toàn (idempotent).
import { AlignmentType, BorderStyle, Document, Packer, Paragraph, Table, TableCell, TableRow, TextRun, WidthType, ShadingType } from "docx";
import ExcelJS from "exceljs";
import pptxgen from "pptxgenjs";
import { mkdirSync, writeFileSync } from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const out = path.join(root, "taki/templates");
mkdirSync(out, { recursive: true });
const VERSION = "1.0.0";
const FONT = "Times New Roman";
const fmt = (n) => new Intl.NumberFormat("vi-VN").format(n);

// ---------- Báo giá (DOCX) ----------
const items = [
  ["Máy tính xách tay văn phòng", "Chiếc", 2, 18500000],
  ["Chuột không dây", "Chiếc", 2, 450000],
  ["Bàn phím", "Chiếc", 2, 750000],
];
const sub = items.reduce((s, r) => s + r[2] * r[3], 0);
const vat = Math.round(sub * 0.1);
const r = (text, o = {}) => new TextRun({ text, font: FONT, size: o.size ?? 26, bold: o.bold, italics: o.italics, color: o.color });
const p = (children, o = {}) => new Paragraph({ children: Array.isArray(children) ? children : [children], alignment: o.align, spacing: { after: o.after ?? 80 } });
const border = { style: BorderStyle.SINGLE, size: 4, color: "7F8A99" };
const cell = (text, o = {}) =>
  new TableCell({
    children: [p(r(String(text), { bold: o.bold, size: 24 }), { align: o.align, after: 0 })],
    shading: o.fill ? { type: ShadingType.CLEAR, fill: o.fill, color: "auto" } : undefined,
    columnSpan: o.span,
    borders: { top: border, bottom: border, left: border, right: border },
  });
const head = ["STT", "Hạng mục", "ĐVT", "Số lượng", "Đơn giá (VND)", "Thành tiền (VND)"];
const table = new Table({
  width: { size: 100, type: WidthType.PERCENTAGE },
  rows: [
    new TableRow({ tableHeader: true, children: head.map((h) => cell(h, { bold: true, fill: "DCE8FA", align: AlignmentType.CENTER })) }),
    ...items.map((it, i) =>
      new TableRow({
        children: [
          cell(i + 1, { align: AlignmentType.CENTER }),
          cell(it[0]),
          cell(it[1], { align: AlignmentType.CENTER }),
          cell(it[2], { align: AlignmentType.CENTER }),
          cell(fmt(it[3]), { align: AlignmentType.RIGHT }),
          cell(fmt(it[2] * it[3]), { align: AlignmentType.RIGHT }),
        ],
      }),
    ),
    new TableRow({ children: [cell("Cộng tiền hàng", { span: 5, align: AlignmentType.RIGHT }), cell(fmt(sub), { align: AlignmentType.RIGHT })] }),
    new TableRow({ children: [cell("Thuế GTGT (10%)", { span: 5, align: AlignmentType.RIGHT }), cell(fmt(vat), { align: AlignmentType.RIGHT })] }),
    new TableRow({ children: [cell("Tổng thanh toán", { span: 5, bold: true, fill: "DCE8FA", align: AlignmentType.RIGHT }), cell(fmt(sub + vat), { bold: true, fill: "DCE8FA", align: AlignmentType.RIGHT })] }),
  ],
});
const doc = new Document({
  creator: "TAKI Office Việt",
  title: "Báo giá",
  styles: { default: { document: { run: { font: FONT, size: 26 } } } },
  sections: [
    {
      properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1134, bottom: 1134, left: 1701, right: 1134 } } },
      children: [
        p(r("CÔNG TY TNHH AN PHÁT (DỮ LIỆU MẪU)", { bold: true, color: "1F5FD1" })),
        p(r("Địa chỉ: Số 123 Lê Lợi, Q. Hải Châu, TP. Đà Nẵng", { size: 22 }), { after: 0 }),
        p(r("Điện thoại: 0236 386 8888 · Email: lienhe@anphat.example", { size: 22 }), { after: 0 }),
        p(r("Mã số thuế: 0400000000", { size: 22 })),
        p(r("Số: BG-00125 · Ngày: 15/01/2026", { size: 22, italics: true }), { align: AlignmentType.RIGHT }),
        p(r("BÁO GIÁ", { bold: true, size: 36 }), { align: AlignmentType.CENTER, after: 200 }),
        p([r("Kính gửi: ", { bold: true }), r("Công ty Cổ phần Minh Hòa")]),
        p(r("Chúng tôi xin gửi báo giá các hạng mục sau:")),
        table,
        p(r(""), { after: 120 }),
        p(r("Báo giá có hiệu lực đến: 31/01/2026.")),
        p(r("Điều kiện thanh toán: chuyển khoản trong 07 ngày kể từ ngày giao hàng.")),
        p(r("Trân trọng!"), { after: 240 }),
        p(r("ĐẠI DIỆN CÔNG TY", { bold: true }), { align: AlignmentType.RIGHT, after: 0 }),
        p(r("(Ký, ghi rõ họ tên)", { italics: true, size: 22 }), { align: AlignmentType.RIGHT }),
      ],
    },
  ],
});
writeFileSync(path.join(out, "bao-gia.docx"), await Packer.toBuffer(doc));

// ---------- Thu chi (XLSX) ----------
const wb = new ExcelJS.Workbook();
wb.creator = "TAKI Office Việt";
const ws = wb.addWorksheet("Thu chi tháng 01", { views: [{ state: "frozen", ySplit: 8 }] });
ws.columns = [{ width: 14 }, { width: 30 }, { width: 18 }, { width: 18 }, { width: 18 }, { width: 26 }];
ws.mergeCells("A1:F1");
ws.getCell("A1").value = "THU CHI";
ws.getCell("A1").font = { bold: true, size: 18, color: { argb: "FF1B5E20" } };
ws.getCell("A1").alignment = { horizontal: "center" };
ws.getCell("A1").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFDCEFD9" } };
ws.getCell("A2").value = "Tháng:";
ws.getCell("B2").value = "01/2026";
ws.getCell("A3").value = "Đơn vị: VND (dữ liệu mẫu)";
ws.getCell("A3").font = { italic: true };
const money = '#,##0;-#,##0;"–"';
const rows = [
  ["02/01/2026", "Doanh thu bán hàng", 50000000, 0, "Khách lẻ"],
  ["04/01/2026", "Chi mua vật tư", 0, 12000000, ""],
  ["10/01/2026", "Thanh toán dịch vụ", 0, 3500000, "Internet, điện"],
  ["15/01/2026", "Doanh thu dự án", 35000000, 0, "Dự án A"],
  ["20/01/2026", "Chi văn phòng", 0, 4800000, ""],
  ["25/01/2026", "Chi tiếp khách", 0, 2000000, ""],
];
const first = 9;
const last = first + rows.length - 1;
ws.getCell("A5").value = "Tổng thu";
ws.getCell("B5").value = { formula: `SUM(C${first}:C${last})`, result: 85000000 };
ws.getCell("A6").value = "Tổng chi";
ws.getCell("B6").value = { formula: `SUM(D${first}:D${last})`, result: 22300000 };
ws.getCell("A7").value = "Chênh lệch";
ws.getCell("B7").value = { formula: "B5-B6", result: 62700000 };
for (const a of ["A5", "A6", "A7"]) ws.getCell(a).font = { bold: true };
for (const b of ["B5", "B6", "B7"]) ws.getCell(b).numFmt = money;
ws.getCell("A7").fill = ws.getCell("B7").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFDCEFD9" } };
const hdr = ws.getRow(8);
hdr.values = ["Ngày", "Nội dung", "Thu (VND)", "Chi (VND)", "Số dư (VND)", "Ghi chú"];
hdr.font = { bold: true };
hdr.eachCell((c) => {
  c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFDCEFD9" } };
  c.alignment = { horizontal: "center" };
  c.border = { bottom: { style: "thin" } };
});
let bal = 0;
rows.forEach((row, i) => {
  const n = first + i;
  const [d, m, y] = row[0].split("/").map(Number);
  bal += row[2] - row[3];
  ws.getCell(`A${n}`).value = new Date(Date.UTC(y, m - 1, d));
  ws.getCell(`A${n}`).numFmt = "dd/mm/yyyy";
  ws.getCell(`B${n}`).value = row[1];
  ws.getCell(`C${n}`).value = row[2];
  ws.getCell(`D${n}`).value = row[3];
  ws.getCell(`E${n}`).value = { formula: i === 0 ? `C${n}-D${n}` : `E${n - 1}+C${n}-D${n}`, result: bal };
  ws.getCell(`F${n}`).value = row[4];
  for (const c of ["C", "D", "E"]) ws.getCell(`${c}${n}`).numFmt = money;
});
const tot = last + 1;
ws.getCell(`B${tot}`).value = "Tổng cộng";
ws.getCell(`C${tot}`).value = { formula: `SUM(C${first}:C${last})`, result: 85000000 };
ws.getCell(`D${tot}`).value = { formula: `SUM(D${first}:D${last})`, result: 22300000 };
ws.getCell(`E${tot}`).value = { formula: `C${tot}-D${tot}`, result: 62700000 };
ws.getRow(tot).font = { bold: true };
for (const c of ["C", "D", "E"]) ws.getCell(`${c}${tot}`).numFmt = money;
writeFileSync(path.join(out, "thu-chi.xlsx"), Buffer.from(await wb.xlsx.writeBuffer()));

// ---------- Báo cáo tuần (PPTX) ----------
const deck = new pptxgen();
deck.layout = "LAYOUT_WIDE";
deck.title = "Báo cáo tuần";
const blue = "1F5FD1";
const s1 = deck.addSlide();
s1.background = { color: "FFFFFF" };
s1.addText("BÁO CÁO TUẦN", { x: 0.8, y: 2.3, w: 11.7, h: 1.2, fontFace: "Arial", fontSize: 44, bold: true, color: blue, align: "center" });
s1.addText("Tuần 03/2026 (12/01 – 18/01/2026)", { x: 0.8, y: 3.5, w: 11.7, h: 0.6, fontFace: "Arial", fontSize: 20, color: "444444", align: "center" });
s1.addText("Phòng Kinh doanh · Dữ liệu mẫu", { x: 0.8, y: 4.2, w: 11.7, h: 0.5, fontFace: "Arial", fontSize: 14, color: "777777", align: "center" });
const bullets = (slide, title, list) => {
  slide.addShape(deck.ShapeType.rect, { x: 0.6, y: 0.5, w: 12.1, h: 0.9, fill: { color: "E3ECFB" }, line: { color: "E3ECFB" } });
  slide.addText(title, { x: 0.8, y: 0.5, w: 11.7, h: 0.9, fontFace: "Arial", fontSize: 28, bold: true, color: blue });
  slide.addText(list.map((t) => ({ text: t, options: { bullet: true } })), { x: 0.9, y: 1.7, w: 11.5, h: 4.8, fontFace: "Arial", fontSize: 22, color: "222222", valign: "top", paraSpaceAfter: 10 });
};
bullets(deck.addSlide(), "1. Kết quả công việc", ["Hoàn thành 100% các đầu việc theo kế hoạch.", "Bàn giao bản thử nghiệm cho khách hàng.", "Không có vấn đề phát sinh đáng kể."]);
bullets(deck.addSlide(), "2. Công việc tuần tới", ["Triển khai phiên bản chính thức.", "Hoàn thiện tài liệu hướng dẫn.", "Chuẩn bị họp tổng kết tháng."]);
bullets(deck.addSlide(), "3. Khó khăn và đề xuất", ["Cần bổ sung 01 nhân sự kiểm thử.", "Đề xuất lịch họp với khách hàng vào thứ Năm."]);
writeFileSync(path.join(out, "bao-cao-tuan.pptx"), Buffer.from(await deck.write({ outputType: "nodebuffer" })));

// ---------- Manifest + preview tĩnh ----------
const css = `body{margin:0;font-family:Arial,sans-serif;color:#222;background:#fff;font-size:9px;padding:14px 16px;zoom:1}table{border-collapse:collapse;width:100%}td,th{border:1px solid #c9ced6;padding:3px 4px}th{background:#dce8fa}`;
const pv = (body, extra = "") => `<!doctype html><html lang="vi"><head><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'"><style>${css}${extra}</style></head><body>${body}</body></html>`;
const baoGiaPreview = pv(
  `<div style="color:#1f5fd1;font-weight:700;font-size:11px">CÔNG TY TNHH AN PHÁT</div><div>Số 123 Lê Lợi, Q. Hải Châu, TP. Đà Nẵng</div><div>Điện thoại: 0236 386 8888</div><div style="text-align:right">Số: BG-00125 · Ngày: 15/01/2026</div><h2 style="text-align:center;margin:8px 0;font-size:15px">BÁO GIÁ</h2><div><b>Kính gửi:</b> Công ty Cổ phần Minh Hòa</div><p>Chúng tôi xin gửi báo giá các hạng mục sau:</p><table><tr><th>STT</th><th>Hạng mục</th><th>ĐVT</th><th>SL</th><th>Đơn giá</th><th>Thành tiền</th></tr>${items
    .map((it, i) => `<tr><td>${i + 1}</td><td>${it[0]}</td><td>${it[1]}</td><td>${it[2]}</td><td style="text-align:right">${fmt(it[3])}</td><td style="text-align:right">${fmt(it[2] * it[3])}</td></tr>`)
    .join("")}<tr><td colspan="5" style="text-align:right;background:#dce8fa"><b>Tổng thanh toán</b></td><td style="text-align:right;background:#dce8fa"><b>${fmt(sub + vat)}</b></td></tr></table><p>Báo giá có hiệu lực đến: 31/01/2026.</p><p>Trân trọng!</p>`,
);
const thuChiPreview = pv(
  `<div style="background:#dcefd9;text-align:center;font-weight:700;font-size:15px;padding:6px">THU CHI</div><p>Tháng: 01/2026</p><table style="width:60%"><tr><td><b>Tổng thu</b></td><td style="text-align:right">85.000.000</td></tr><tr><td><b>Tổng chi</b></td><td style="text-align:right">22.300.000</td></tr><tr style="background:#dcefd9"><td><b>Chênh lệch</b></td><td style="text-align:right"><b>62.700.000</b></td></tr></table><br><table><tr><th style="background:#dcefd9">Ngày</th><th style="background:#dcefd9">Nội dung</th><th style="background:#dcefd9">Thu</th><th style="background:#dcefd9">Chi</th></tr>${rows
    .map((r) => `<tr><td>${r[0]}</td><td>${r[1]}</td><td style="text-align:right">${r[2] ? fmt(r[2]) : "–"}</td><td style="text-align:right">${r[3] ? fmt(r[3]) : "–"}</td></tr>`)
    .join("")}</table>`,
);
const tuanPreview = pv(
  `<div style="border:1px solid #d5dbe5;padding:16px 14px;height:250px"><h1 style="color:#1f5fd1;text-align:center;font-size:20px;margin:6px 0 2px">BÁO CÁO TUẦN</h1><div style="text-align:center;font-size:11px;color:#444">Tuần 03/2026 (12/01 – 18/01/2026)</div><div style="background:#e3ecfb;font-weight:700;padding:4px 8px;margin-top:14px;font-size:11px">1. Kết quả công việc</div><ul style="margin:6px 0;padding-left:18px"><li>Hoàn thành 100% các đầu việc theo kế hoạch.</li><li>Bàn giao bản thử nghiệm cho khách hàng.</li></ul><div style="background:#e3ecfb;font-weight:700;padding:4px 8px;font-size:11px">2. Công việc tuần tới</div><ul style="margin:6px 0;padding-left:18px"><li>Triển khai phiên bản chính thức.</li><li>Hoàn thiện tài liệu hướng dẫn.</li></ul></div>`,
);
const manifest = {
  version: VERSION,
  note: "Dữ liệu trong mẫu là dữ liệu giả. Mẫu được sinh bởi scripts/build-templates.mjs; tài sản (font hệ thống, không có ảnh bản quyền).",
  templates: [
    { id: "bao-gia", version: VERSION, format: "docx", locale: "vi", category: "Kinh doanh", title: "Báo giá", description: "Báo giá sản phẩm/dịch vụ có bảng tính tiền, thuế GTGT và tổng thanh toán.", file: "bao-gia.docx", previewHtml: baoGiaPreview },
    { id: "thu-chi", version: VERSION, format: "xlsx", locale: "vi", category: "Kế toán", title: "Thu chi", description: "Sổ thu chi tháng có công thức tổng, số dư lũy kế, định dạng VND và ngày dd/mm/yyyy.", file: "thu-chi.xlsx", previewHtml: thuChiPreview },
    { id: "bao-cao-tuan", version: VERSION, format: "pptx", locale: "vi", category: "Báo cáo", title: "Báo cáo tuần", description: "Bản trình chiếu 16:9 báo cáo kết quả và kế hoạch tuần.", file: "bao-cao-tuan.pptx", previewHtml: tuanPreview },
  ],
};
writeFileSync(path.join(out, "manifest.json"), JSON.stringify(manifest, null, 2) + "\n");
console.log("Đã sinh", manifest.templates.length, "mẫu vào", path.relative(root, out));
