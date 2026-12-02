// Sinh bộ mẫu Việt P0/P1 (VN-03, VN-04): Báo giá (DOCX), Thu chi (XLSX), Báo cáo tuần (PPTX).
// Mẫu chứa placeholder ổn định dạng {{nhóm.trường}} để công cụ "Hồ sơ và điền mẫu" điền.
// Dữ liệu là dữ liệu giả. Chạy lại an toàn (idempotent).
import { AlignmentType, BorderStyle, Document, ImageRun, Packer, Paragraph, Table, TableCell, TableRow, TextRun, WidthType, ShadingType } from "docx";
import ExcelJS from "exceljs";
import pptxgen from "pptxgenjs";
import { mkdirSync, writeFileSync } from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { deflateSync } from "node:zlib";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const out = path.join(root, "taki/templates");
mkdirSync(out, { recursive: true });
const VERSION = "1.1.0";
const FONT = "Times New Roman";
const fmt = (n) => new Intl.NumberFormat("vi-VN").format(n);

// ---------- Ảnh giữ chỗ logo (PNG tự mã hóa, không phụ thuộc thư viện ảnh) ----------
function crc32(buf) {
  let c,
    crc = 0xffffffff;
  for (let n = 0; n < buf.length; n++) {
    c = (crc ^ buf[n]) & 0xff;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    crc = (crc >>> 8) ^ c;
  }
  return (crc ^ 0xffffffff) >>> 0;
}
function chunk(type, data) {
  const len = Buffer.alloc(4);
  len.writeUInt32BE(data.length);
  const td = Buffer.concat([Buffer.from(type, "ascii"), data]);
  const crc = Buffer.alloc(4);
  crc.writeUInt32BE(crc32(td));
  return Buffer.concat([len, td, crc]);
}
/** PNG 240×80: nền xanh nhạt, viền nét đứt — rõ ràng là “chỗ đặt logo”. */
function placeholderLogo(w = 240, h = 80) {
  const raw = Buffer.alloc((w * 4 + 1) * h);
  for (let y = 0; y < h; y++) {
    raw[y * (w * 4 + 1)] = 0;
    for (let x = 0; x < w; x++) {
      const i = y * (w * 4 + 1) + 1 + x * 4;
      const border = x < 2 || y < 2 || x >= w - 2 || y >= h - 2;
      const dash = border && Math.floor((x + y) / 8) % 2 === 0;
      const [r, g, b] = dash ? [120, 150, 200] : border ? [255, 255, 255] : [232, 240, 252];
      raw[i] = r;
      raw[i + 1] = g;
      raw[i + 2] = b;
      raw[i + 3] = 255;
    }
  }
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(w, 0);
  ihdr.writeUInt32BE(h, 4);
  ihdr[8] = 8;
  ihdr[9] = 6;
  return Buffer.concat([Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]), chunk("IHDR", ihdr), chunk("IDAT", deflateSync(raw)), chunk("IEND", Buffer.alloc(0))]);
}
const LOGO = placeholderLogo();

// ---------- Schema trường dùng chung ----------
const COMPANY_FIELDS = [
  { key: "company.name", label: "Tên doanh nghiệp", type: "text", required: true, source: "profile" },
  { key: "company.taxCode", label: "Mã số thuế", type: "taxCode", required: true, source: "profile" },
  { key: "company.address", label: "Địa chỉ", type: "text", required: true, source: "profile" },
  { key: "company.phone", label: "Điện thoại", type: "text", required: false, source: "profile" },
  { key: "company.email", label: "Email", type: "email", required: false, source: "profile" },
  { key: "company.signer", label: "Người ký", type: "text", required: false, source: "profile" },
  { key: "company.signerTitle", label: "Chức vụ người ký", type: "text", required: false, source: "profile" },
  { key: "company.logo", label: "Logo", type: "image", required: false, source: "profile" },
];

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
        new Paragraph({
          children: [new ImageRun({ type: "png", data: LOGO, transformation: { width: 150, height: 50 }, altText: { name: "Logo", title: "Logo", description: "{{company.logo}}" } })],
          spacing: { after: 80 },
        }),
        p(r("{{company.name}}", { bold: true, color: "1F5FD1" })),
        p(r("Mã số thuế: {{company.taxCode}}", { size: 22 }), { after: 0 }),
        p(r("Địa chỉ: {{company.address}}", { size: 22 }), { after: 0 }),
        p(r("Điện thoại: {{company.phone}} · Email: {{company.email}}", { size: 22 })),
        p(r("Số: {{doc.number}} · Ngày: {{doc.date}}", { size: 22, italics: true }), { align: AlignmentType.RIGHT }),
        p(r("BÁO GIÁ", { bold: true, size: 36 }), { align: AlignmentType.CENTER, after: 200 }),
        p([r("Kính gửi: ", { bold: true }), r("{{customer.name}}")]),
        p([r("Nội dung: ", { bold: true }), r("{{doc.subject}}")]),
        p(r("Chúng tôi xin gửi báo giá các hạng mục sau:")),
        table,
        p(r(""), { after: 120 }),
        p(r("Báo giá có hiệu lực đến: {{doc.validUntil}}.")),
        p(r("Điều kiện thanh toán: chuyển khoản trong 07 ngày kể từ ngày giao hàng.")),
        p(r("Trân trọng!"), { after: 240 }),
        p(r("ĐẠI DIỆN CÔNG TY", { bold: true }), { align: AlignmentType.RIGHT, after: 0 }),
        p(r("{{company.signerTitle}}", { italics: true, size: 22 }), { align: AlignmentType.RIGHT, after: 600 }),
        p(r("{{company.signer}}", { bold: true }), { align: AlignmentType.RIGHT }),
      ],
    },
  ],
});
writeFileSync(path.join(out, "bao-gia.docx"), await Packer.toBuffer(doc));

// ---------- Thu chi (XLSX) ----------
const wb = new ExcelJS.Workbook();
wb.creator = "TAKI Office Việt";
const ws = wb.addWorksheet("Thu chi tháng", { views: [{ state: "frozen", ySplit: 10 }] });
ws.columns = [{ width: 16 }, { width: 30 }, { width: 18 }, { width: 18 }, { width: 18 }, { width: 26 }];
ws.mergeCells("A1:F1");
ws.getCell("A1").value = "THU CHI";
ws.getCell("A1").font = { bold: true, size: 18, color: { argb: "FF1B5E20" } };
ws.getCell("A1").alignment = { horizontal: "center" };
ws.getCell("A1").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFDCEFD9" } };
ws.mergeCells("A2:F2");
ws.getCell("A2").value = "{{company.name}}";
ws.getCell("A2").font = { bold: true };
ws.getCell("A2").alignment = { horizontal: "center" };
ws.getCell("A3").value = "Mã số thuế:";
ws.getCell("B3").value = "{{company.taxCode}}";
ws.getCell("D3").value = "Tháng:";
ws.getCell("E3").value = "{{report.month}}";
ws.getCell("A4").value = "Ngày lập:";
ws.getCell("B4").value = "{{doc.date}}";
ws.getCell("D4").value = "Người lập:";
ws.getCell("E4").value = "{{company.signer}}";
ws.getCell("A5").value = "Đơn vị: VND (dữ liệu mẫu)";
ws.getCell("A5").font = { italic: true };
const money = '#,##0;-#,##0;"–"';
const rows = [
  ["02/01/2026", "Doanh thu bán hàng", 50000000, 0, "Khách lẻ"],
  ["04/01/2026", "Chi mua vật tư", 0, 12000000, ""],
  ["10/01/2026", "Thanh toán dịch vụ", 0, 3500000, "Internet, điện"],
  ["15/01/2026", "Doanh thu dự án", 35000000, 0, "Dự án A"],
  ["20/01/2026", "Chi văn phòng", 0, 4800000, ""],
  ["25/01/2026", "Chi tiếp khách", 0, 2000000, ""],
];
const first = 11;
const last = first + rows.length - 1;
ws.getCell("A6").value = "Số dư đầu kỳ";
ws.getCell("B6").value = "{{report.openingBalance}}";
ws.getCell("B6").numFmt = money;
ws.getCell("A7").value = "Tổng thu";
ws.getCell("B7").value = { formula: `SUM(C${first}:C${last})`, result: 85000000 };
ws.getCell("A8").value = "Tổng chi";
ws.getCell("B8").value = { formula: `SUM(D${first}:D${last})`, result: 22300000 };
ws.getCell("A9").value = "Số dư cuối kỳ";
ws.getCell("B9").value = { formula: "N(B6)+B7-B8", result: 62700000 };
for (const a of ["A6", "A7", "A8", "A9"]) ws.getCell(a).font = { bold: true };
for (const b of ["B7", "B8", "B9"]) ws.getCell(b).numFmt = money;
ws.getCell("A9").fill = ws.getCell("B9").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFDCEFD9" } };
const hdr = ws.getRow(10);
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
  ws.getCell(`E${n}`).value = { formula: i === 0 ? `N(B6)+C${n}-D${n}` : `E${n - 1}+C${n}-D${n}`, result: bal };
  ws.getCell(`F${n}`).value = row[4];
  for (const c of ["C", "D", "E"]) ws.getCell(`${c}${n}`).numFmt = money;
});
const tot = last + 1;
ws.getCell(`B${tot}`).value = "Tổng cộng";
ws.getCell(`C${tot}`).value = { formula: `SUM(C${first}:C${last})`, result: 85000000 };
ws.getCell(`D${tot}`).value = { formula: `SUM(D${first}:D${last})`, result: 22300000 };
ws.getCell(`E${tot}`).value = { formula: `N(B6)+C${tot}-D${tot}`, result: 62700000 };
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
s1.addImage({ data: "image/png;base64," + LOGO.toString("base64"), x: 0.6, y: 0.5, w: 1.8, h: 0.6, objectName: "{{company.logo}}", altText: "{{company.logo}}" });
s1.addText("BÁO CÁO TUẦN", { x: 0.8, y: 2.3, w: 11.7, h: 1.2, fontFace: "Arial", fontSize: 44, bold: true, color: blue, align: "center" });
s1.addText("{{report.week}}", { x: 0.8, y: 3.5, w: 11.7, h: 0.6, fontFace: "Arial", fontSize: 20, color: "444444", align: "center" });
// Phòng ban ở dòng riêng (không có dấu "·" nối) — để trống phòng ban không để lại dấu thừa.
s1.addText(
  [
    { text: "{{company.name}}", options: { breakLine: true } },
    { text: "{{report.department}}" },
  ],
  { x: 0.8, y: 4.1, w: 11.7, h: 0.8, fontFace: "Arial", fontSize: 14, color: "777777", align: "center" },
);
s1.addText("Người báo cáo: {{company.signer}}", { x: 0.8, y: 4.95, w: 11.7, h: 0.5, fontFace: "Arial", fontSize: 14, color: "777777", align: "center" });
const bullets = (slide, title, list) => {
  slide.addShape(deck.ShapeType.rect, { x: 0.6, y: 0.5, w: 12.1, h: 0.9, fill: { color: "E3ECFB" }, line: { color: "E3ECFB" } });
  slide.addText(title, { x: 0.8, y: 0.5, w: 11.7, h: 0.9, fontFace: "Arial", fontSize: 28, bold: true, color: blue });
  slide.addText(list.map((t) => ({ text: t, options: { bullet: true } })), { x: 0.9, y: 1.7, w: 11.5, h: 4.8, fontFace: "Arial", fontSize: 22, color: "222222", valign: "top", paraSpaceAfter: 10 });
};
bullets(deck.addSlide(), "1. Kết quả công việc", ["Hoàn thành 100% các đầu việc theo kế hoạch.", "Bàn giao bản thử nghiệm cho khách hàng.", "Không có vấn đề phát sinh đáng kể."]);
bullets(deck.addSlide(), "2. Công việc tuần tới", ["Triển khai phiên bản chính thức.", "Hoàn thiện tài liệu hướng dẫn.", "Chuẩn bị họp tổng kết tháng."]);
bullets(deck.addSlide(), "3. Khó khăn và đề xuất", ["Cần bổ sung 01 nhân sự kiểm thử.", "Đề xuất lịch họp với khách hàng vào thứ Năm."]);
writeFileSync(path.join(out, "bao-cao-tuan.pptx"), Buffer.from(await deck.write({ outputType: "nodebuffer" })));

// ---------- Xem trước ----------
// previewTemplate chứa {{khóa}} để công cụ Hồ sơ điền trực tiếp; previewHtml là bản đã điền dữ liệu mẫu cho Kho mẫu.
const css = `body{margin:0;font-family:Arial,sans-serif;color:#222;background:#fff;font-size:9px;padding:14px 16px}table{border-collapse:collapse;width:100%}td,th{border:1px solid #c9ced6;padding:3px 4px}th{background:#dce8fa}mark.missing{background:#fde4e2;color:#b3261e;border:1px solid #f1a39d;border-radius:2px;padding:0 2px}.logo{display:block;height:34px;max-width:120px;object-fit:contain;margin-bottom:4px}.logo-ph{display:inline-block;height:30px;width:96px;border:1px dashed #7896c8;background:#e8f0fc;color:#5b7bb5;font-size:8px;line-height:30px;text-align:center;margin-bottom:4px}`;
const pv = (body) =>
  `<!doctype html><html lang="vi"><head><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src data:; style-src 'unsafe-inline'"><style>${css}</style></head><body>${body}</body></html>`;
const LOGO_TOKEN = "{{company.logo}}";
const baoGiaTpl = pv(
  `${LOGO_TOKEN}<div style="color:#1f5fd1;font-weight:700;font-size:11px">{{company.name}}</div><div>Mã số thuế: {{company.taxCode}}</div><div>Địa chỉ: {{company.address}}</div><div>Điện thoại: {{company.phone}} · Email: {{company.email}}</div><div style="text-align:right">Số: {{doc.number}} · Ngày: {{doc.date}}</div><h2 style="text-align:center;margin:8px 0;font-size:15px">BÁO GIÁ</h2><div><b>Kính gửi:</b> {{customer.name}}</div><div><b>Nội dung:</b> {{doc.subject}}</div><p>Chúng tôi xin gửi báo giá các hạng mục sau:</p><table><tr><th>STT</th><th>Hạng mục</th><th>ĐVT</th><th>SL</th><th>Đơn giá</th><th>Thành tiền</th></tr>${items
    .map((it, i) => `<tr><td>${i + 1}</td><td>${it[0]}</td><td>${it[1]}</td><td>${it[2]}</td><td style="text-align:right">${fmt(it[3])}</td><td style="text-align:right">${fmt(it[2] * it[3])}</td></tr>`)
    .join("")}<tr><td colspan="5" style="text-align:right;background:#dce8fa"><b>Tổng thanh toán</b></td><td style="text-align:right;background:#dce8fa"><b>${fmt(sub + vat)}</b></td></tr></table><p>Báo giá có hiệu lực đến: {{doc.validUntil}}.</p><p>Trân trọng!</p><div style="text-align:right"><b>ĐẠI DIỆN CÔNG TY</b><br><i>{{company.signerTitle}}</i><br><br><b>{{company.signer}}</b></div>`,
);
const thuChiTpl = pv(
  `<div style="background:#dcefd9;text-align:center;font-weight:700;font-size:15px;padding:6px">THU CHI</div><div style="text-align:center;font-weight:700;margin:4px 0">{{company.name}}</div><p>Mã số thuế: {{company.taxCode}} · Tháng: {{report.month}}<br>Ngày lập: {{doc.date}} · Người lập: {{company.signer}}</p><table style="width:60%"><tr><td><b>Số dư đầu kỳ</b></td><td style="text-align:right">{{report.openingBalance}}</td></tr><tr><td><b>Tổng thu</b></td><td style="text-align:right">85.000.000</td></tr><tr><td><b>Tổng chi</b></td><td style="text-align:right">22.300.000</td></tr></table><br><table><tr><th style="background:#dcefd9">Ngày</th><th style="background:#dcefd9">Nội dung</th><th style="background:#dcefd9">Thu</th><th style="background:#dcefd9">Chi</th></tr>${rows
    .map((r) => `<tr><td>${r[0]}</td><td>${r[1]}</td><td style="text-align:right">${r[2] ? fmt(r[2]) : "–"}</td><td style="text-align:right">${r[3] ? fmt(r[3]) : "–"}</td></tr>`)
    .join("")}</table>`,
);
const tuanTpl = pv(
  `<div style="border:1px solid #d5dbe5;padding:12px 14px;height:250px">${LOGO_TOKEN}<h1 style="color:#1f5fd1;text-align:center;font-size:20px;margin:6px 0 2px">BÁO CÁO TUẦN</h1><div style="text-align:center;font-size:11px;color:#444">{{report.week}}</div><div style="text-align:center;font-size:9px;color:#777;margin-top:4px">{{company.name}}</div><div style="text-align:center;font-size:9px;color:#777">{{report.department}}</div><div style="text-align:center;font-size:9px;color:#777">Người báo cáo: {{company.signer}}</div><div style="background:#e3ecfb;font-weight:700;padding:4px 8px;margin-top:12px;font-size:11px">1. Kết quả công việc</div><ul style="margin:6px 0;padding-left:18px"><li>Hoàn thành 100% các đầu việc theo kế hoạch.</li><li>Bàn giao bản thử nghiệm cho khách hàng.</li></ul></div>`,
);
const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[c]);
/** Bản xem trước cho Kho mẫu: điền dữ liệu mẫu hư cấu, logo hiển thị khung giữ chỗ. */
const sample = (tpl, values) =>
  tpl.replace(/\{\{\s*([\w.]+)\s*\}\}/g, (_, k) => (k === "company.logo" ? '<span class="logo-ph">LOGO</span>' : esc(values[k] ?? "")));
const SAMPLE = {
  "company.name": "CÔNG TY TNHH AN PHÁT (DỮ LIỆU MẪU)",
  "company.taxCode": "0400000000",
  "company.address": "Số 123 Lê Lợi, Q. Hải Châu, TP. Đà Nẵng",
  "company.phone": "0236 386 8888",
  "company.email": "lienhe@anphat.example",
  "company.signer": "Nguyễn Văn A",
  "company.signerTitle": "Giám đốc",
  "doc.number": "BG-00125",
  "doc.date": "15/01/2026",
  "doc.validUntil": "31/01/2026",
  "doc.subject": "Cung cấp thiết bị văn phòng",
  "customer.name": "Công ty Cổ phần Minh Hòa",
  "report.month": "01/2026",
  "report.openingBalance": "10.000.000",
  "report.week": "Tuần 03/2026 (12/01 – 18/01/2026)",
  "report.department": "Phòng Kinh doanh",
};

const manifest = {
  version: VERSION,
  note: "Dữ liệu trong mẫu là dữ liệu giả. Mẫu được sinh bởi scripts/build-templates.mjs; tài sản (font hệ thống, ảnh giữ chỗ tự vẽ, không có ảnh bản quyền). Placeholder dạng {{nhóm.trường}} được công cụ Hồ sơ và điền mẫu (VN-04) thay thế.",
  templates: [
    {
      id: "bao-gia",
      version: VERSION,
      format: "docx",
      locale: "vi",
      category: "Kinh doanh",
      title: "Báo giá",
      description: "Báo giá sản phẩm/dịch vụ có logo, thông tin doanh nghiệp, bảng tính tiền, thuế GTGT và người ký.",
      file: "bao-gia.docx",
      fields: [
        ...COMPANY_FIELDS,
        { key: "doc.number", label: "Số báo giá", type: "text", required: true, source: "document", default: "BG-0001" },
        { key: "doc.date", label: "Ngày", type: "date", required: true, source: "document", default: "today" },
        { key: "doc.validUntil", label: "Hiệu lực đến", type: "date", required: true, source: "document" },
        { key: "customer.name", label: "Kính gửi (khách hàng)", type: "text", required: true, source: "document" },
        { key: "doc.subject", label: "Nội dung", type: "text", required: false, source: "document" },
      ],
      previewTemplate: baoGiaTpl,
      previewHtml: sample(baoGiaTpl, SAMPLE),
    },
    {
      id: "thu-chi",
      version: VERSION,
      format: "xlsx",
      locale: "vi",
      category: "Kế toán",
      title: "Thu chi",
      description: "Sổ thu chi tháng có số dư đầu kỳ, công thức tổng, số dư lũy kế, định dạng VND và ngày dd/mm/yyyy.",
      file: "thu-chi.xlsx",
      fields: [
        ...COMPANY_FIELDS.filter((f) => ["company.name", "company.taxCode", "company.signer"].includes(f.key)),
        { key: "report.month", label: "Tháng", type: "text", required: true, source: "document", default: "thisMonth" },
        { key: "doc.date", label: "Ngày lập", type: "date", required: true, source: "document", default: "today" },
        { key: "report.openingBalance", label: "Số dư đầu kỳ (VND)", type: "number", required: false, source: "document", default: "0" },
      ],
      previewTemplate: thuChiTpl,
      previewHtml: sample(thuChiTpl, SAMPLE),
    },
    {
      id: "bao-cao-tuan",
      version: VERSION,
      format: "pptx",
      locale: "vi",
      category: "Báo cáo",
      title: "Báo cáo tuần",
      description: "Bản trình chiếu 16:9 báo cáo kết quả và kế hoạch tuần, có logo và tên doanh nghiệp.",
      file: "bao-cao-tuan.pptx",
      fields: [
        ...COMPANY_FIELDS.filter((f) => ["company.name", "company.signer", "company.logo"].includes(f.key)),
        { key: "report.week", label: "Tuần báo cáo", type: "text", required: true, source: "document" },
        { key: "report.department", label: "Phòng ban", type: "text", required: false, source: "document" },
      ],
      previewTemplate: tuanTpl,
      previewHtml: sample(tuanTpl, SAMPLE),
    },
  ],
};
writeFileSync(path.join(out, "manifest.json"), JSON.stringify(manifest, null, 2) + "\n");
console.log("Đã sinh", manifest.templates.length, "mẫu vào", path.relative(root, out));
