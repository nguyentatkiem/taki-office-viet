import ExcelJS from "exceljs";
import { FIELD_LABEL, adapterById } from "./adapters";
import type { Field, ReconResult } from "./types";
import { CHANNEL_LABEL, minorDigits } from "./types";

export const SHEET_NAMES = ["Tổng hợp", "Chi tiết", "Dòng cần kiểm tra", "Mapping và nguồn"] as const;

const dmy = (d: string | null) => (d ? `${d.slice(8, 10)}/${d.slice(5, 7)}/${d.slice(0, 4)}` : "");
export const periodLabel = (p: { from: string; to: string }) => `${dmy(p.from)} – ${dmy(p.to)}`;

function moneyFmt(currency: string) {
  const d = minorDigits(currency);
  return d ? `#,##0.${"0".repeat(d)} "${currency}"` : `#,##0 "₫"`;
}

/** Xuất kết quả đối soát ra XLSX đúng bốn sheet. Số tiền ghi dạng số (đơn vị chính), không ghi ký hiệu vào giá trị. */
export async function exportWorkbook(r: ReconResult): Promise<Uint8Array> {
  const wb = new ExcelJS.Workbook();
  wb.creator = "TAKI Office Việt";
  wb.created = new Date(r.createdAt);
  const cur = r.options.currency;
  const scale = 10 ** minorDigits(cur);
  const m = (v: number | null) => (v === null ? null : v / scale);
  const fmt = moneyFmt(cur);
  const head = (ws: ExcelJS.Worksheet, cols: { header: string; width: number }[]) => {
    ws.columns = cols.map((c) => ({ header: c.header, width: c.width }));
    ws.getRow(1).font = { bold: true };
    ws.getRow(1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFDCE8FA" } };
    ws.views = [{ state: "frozen", ySplit: 1 }];
  };

  // 1. Tổng hợp
  const s1 = wb.addWorksheet(SHEET_NAMES[0]);
  head(s1, [
    { header: "Chỉ tiêu", width: 34 },
    { header: `Giá trị (${cur})`, width: 22 },
    { header: "Ghi chú", width: 60 },
  ]);
  const k = r.kpis;
  const kpiRows: [string, number | null, string][] = [
    ["Kỳ đối soát", null, periodLabel(r.options.period)],
    ["Kênh", null, (r.options.channels?.length ? r.options.channels : [...new Set(r.lines.map((l) => l.channel))]).map((c) => CHANNEL_LABEL[c]).join(", ")],
    ["Doanh thu đơn hàng", m(k.orderRevenue), "Tổng giá trị đơn trong kỳ (không gồm đơn hủy)"],
    ["Đã thanh toán", m(k.paid), "Số sàn đã quyết toán trong kỳ"],
    ["Hoàn / hủy", m(k.refundsAndCancels), "Tiền hoàn + giá trị đơn hủy"],
    ["Phí sàn & dịch vụ", m(k.fees), "Tổng phí (chi phí)"],
    ["Thực nhận", m(k.net), ""],
    ["Chênh lệch đối soát", m(k.diff), "Đã quyết toán − kỳ vọng, chỉ các dòng đủ hai vế cùng kỳ/nguồn/loại tiền"],
    ["Lợi nhuận", m(k.profit), k.profitNote],
  ];
  for (const [a, v, n] of kpiRows) {
    const row = s1.addRow([a, v, n]);
    row.getCell(2).numFmt = fmt;
  }
  s1.addRow([]);
  s1.addRow(["Số dòng theo trạng thái"]).font = { bold: true };
  for (const [st, n] of Object.entries(k.counts)) s1.addRow([st, n]);
  s1.addRow([]);
  s1.addRow(["Dữ liệu chốt lúc", null, new Date(r.createdAt).toLocaleString("vi-VN")]);

  // 2. Chi tiết
  const s2 = wb.addWorksheet(SHEET_NAMES[1]);
  head(s2, [
    { header: "Mã đơn", width: 22 },
    { header: "Kênh", width: 13 },
    { header: "Shop", width: 18 },
    { header: "Ngày đặt", width: 12 },
    { header: "Loại tiền", width: 9 },
    { header: "Giá trị đơn", width: 15 },
    { header: "Hoàn", width: 13 },
    { header: "Kỳ vọng", width: 15 },
    { header: "Đã thanh toán", width: 15 },
    { header: "Phí sàn", width: 13 },
    { header: "Thực nhận", width: 15 },
    { header: "Chênh lệch", width: 14 },
    { header: "Trạng thái", width: 16 },
    { header: "Ghi chú", width: 44 },
    { header: "Nguồn (tệp:dòng)", width: 50 },
  ]);
  for (const l of r.lines) {
    const sc = 10 ** minorDigits(l.currency);
    const mm = (v: number | null) => (v === null ? null : v / sc);
    const row = s2.addRow([
      l.orderId,
      CHANNEL_LABEL[l.channel],
      l.shop,
      l.orderDate ? new Date(`${l.orderDate}T00:00:00Z`) : null,
      l.currency,
      mm(l.orderAmount),
      mm(l.refund),
      mm(l.expected),
      mm(l.settled),
      mm(l.fees),
      mm(l.net),
      mm(l.diff),
      l.status,
      l.note,
      l.sources.map((s) => `${s.fileName}${s.sheet ? `[${s.sheet}]` : ""}:${s.lineNo}`).join("; "),
    ]);
    row.getCell(1).numFmt = "@";
    row.getCell(4).numFmt = "dd/mm/yyyy";
    for (let c = 6; c <= 12; c++) row.getCell(c).numFmt = moneyFmt(l.currency);
    if ((l.diff ?? 0) < 0) row.getCell(12).font = { color: { argb: "FFC0392B" } };
  }
  const t = r.totals;
  const tr = s2.addRow([`Tổng (${cur})`, "", "", "", cur, m(t.orderAmount), m(t.refund), m(t.expected), m(t.settled), m(t.fees), m(t.net), m(t.diff), "", "Chỉ cộng các dòng cùng loại tiền đối soát"]);
  tr.font = { bold: true };
  for (let c = 6; c <= 12; c++) tr.getCell(c).numFmt = fmt;

  // 3. Dòng cần kiểm tra
  const s3 = wb.addWorksheet(SHEET_NAMES[2]);
  head(s3, [
    { header: "Lý do", width: 60 },
    { header: "Mã đơn", width: 22 },
    { header: "Kênh", width: 13 },
    { header: "Tệp", width: 32 },
    { header: "Dòng", width: 8 },
    { header: "Dữ liệu gốc", width: 90 },
  ]);
  for (const v of r.review) s3.addRow([v.reason, v.orderId, CHANNEL_LABEL[v.channel], v.source.fileName, v.source.lineNo, JSON.stringify(v.raw)]).getCell(2).numFmt = "@";
  for (const e of r.errors) s3.addRow([`Lỗi dữ liệu (${e.field}): ${e.reason}`, "", "", e.source.fileName, e.source.lineNo, e.value]);

  // 4. Mapping và nguồn
  const s4 = wb.addWorksheet(SHEET_NAMES[3]);
  head(s4, [
    { header: "Tệp", width: 34 },
    { header: "Sàn / loại", width: 30 },
    { header: "Schema", width: 22 },
    { header: "Trường", width: 20 },
    { header: "Cột nguồn", width: 34 },
    { header: "Số dòng", width: 10 },
    { header: "Dòng lỗi", width: 10 },
  ]);
  for (const f of r.files) {
    const a = adapterById(f.schemaId);
    const entries = Object.entries(f.mapping) as [Field, number | number[]][];
    for (const [field, idx] of entries) {
      const cols = (Array.isArray(idx) ? idx : [idx]).map((i) => f.header[i] ?? `Cột ${i + 1}`).join(", ");
      s4.addRow([f.fileName, a?.label ?? f.schemaId, `${f.schemaId} v${f.schemaVersion}`, FIELD_LABEL[field], cols, f.rows, f.errors]);
    }
  }
  s4.addRow([]);
  s4.addRow(["Lưu ý: mapping được nhận diện từ tên cột và người dùng xác nhận trước khi đối soát. Adapter được kiểm tra với tệp mẫu hư cấu, chưa đối chiếu tệp xuất chính thức hiện hành của sàn."]);
  return new Uint8Array(await wb.xlsx.writeBuffer());
}
