import PptxGenJS from "pptxgenjs";
import { periodLabel } from "./export";
import { isCancelled } from "./reconcile";
import type { Channel, ReconResult } from "./types";
import { CHANNEL_LABEL, minorDigits } from "./types";

export interface ReportOptions {
  profileName?: string;
  /** Màu chủ đạo hex không có # */
  theme?: string;
  topN?: number;
}

/** Định dạng tiền kiểu Việt Nam từ đơn vị nhỏ nhất. */
export function fmtMoney(minor: number | null, currency = "VND"): string {
  if (minor === null) return "—";
  const d = minorDigits(currency);
  const s = new Intl.NumberFormat("vi-VN", { minimumFractionDigits: d, maximumFractionDigits: d }).format(minor / 10 ** d);
  return currency === "VND" ? `${s} ₫` : `${s} ${currency}`;
}

/** Slide báo cáo 16:9 từ kết quả đã chốt. Mọi số liệu lấy từ result (xác định), mỗi slide dữ liệu có dòng nguồn + kỳ. */
export async function buildReportPptx(r: ReconResult, opts: ReportOptions = {}): Promise<Uint8Array> {
  const Ctor = ((PptxGenJS as unknown as { default?: typeof PptxGenJS }).default ?? PptxGenJS) as typeof PptxGenJS;
  const p = new Ctor();
  p.layout = "LAYOUT_WIDE";
  p.title = "Báo cáo đối soát";
  p.author = "TAKI Office Việt";
  const color = (opts.theme ?? "1A5FD6").replace("#", "");
  const cur = r.options.currency;
  const period = periodLabel(r.options.period);
  const files = [...new Set(r.files.map((f) => f.fileName))].join(", ") || "dữ liệu đã nhập";
  const caption = `Nguồn: ${files} · Kỳ: ${period}`;
  const font = "Arial";
  const foot = (s: PptxGenJS.Slide) => s.addText(caption, { x: 0.5, y: 7.0, w: 12.3, h: 0.3, fontFace: font, fontSize: 10, color: "6B7280" });
  const titleBar = (s: PptxGenJS.Slide, t: string) => {
    s.addShape(p.ShapeType.rect, { x: 0, y: 0, w: 13.333, h: 0.9, fill: { color }, line: { color } });
    s.addText(t, { x: 0.5, y: 0.12, w: 12.3, h: 0.66, fontFace: font, fontSize: 26, bold: true, color: "FFFFFF" });
  };

  const s1 = p.addSlide();
  s1.addText("BÁO CÁO ĐỐI SOÁT DOANH THU", { x: 0.8, y: 2.2, w: 11.7, h: 1.1, fontFace: font, fontSize: 38, bold: true, color, align: "center" });
  s1.addText(`Kỳ: ${period}`, { x: 0.8, y: 3.4, w: 11.7, h: 0.6, fontFace: font, fontSize: 20, color: "374151", align: "center" });
  if (opts.profileName) s1.addText(opts.profileName, { x: 0.8, y: 4.1, w: 11.7, h: 0.5, fontFace: font, fontSize: 16, color: "6B7280", align: "center" });
  foot(s1);

  const k = r.kpis;
  const s2 = p.addSlide();
  titleBar(s2, "Chỉ số chính");
  const cards: [string, number | null][] = [
    ["Doanh thu đơn hàng", k.orderRevenue],
    ["Đã thanh toán", k.paid],
    ["Hoàn / hủy", k.refundsAndCancels],
    ["Phí sàn & dịch vụ", k.fees],
    ["Chênh lệch đối soát", k.diff],
    ["Thực nhận", k.net],
  ];
  cards.forEach(([label, v], i) => {
    const x = 0.5 + (i % 3) * 4.15;
    const y = 1.3 + Math.floor(i / 3) * 2.6;
    s2.addShape(p.ShapeType.roundRect, { x, y, w: 3.95, h: 2.3, fill: { color: "F3F6FB" }, line: { color: "DCE3EE" }, rectRadius: 0.12 });
    s2.addText(label, { x: x + 0.25, y: y + 0.25, w: 3.5, h: 0.5, fontFace: font, fontSize: 16, color: "4B5563" });
    s2.addText(fmtMoney(v, cur), { x: x + 0.25, y: y + 0.95, w: 3.5, h: 0.8, fontFace: font, fontSize: 26, bold: true, color: label.startsWith("Chênh") && (v ?? 0) < 0 ? "C0392B" : "111827" });
  });
  s2.addText(k.profit === null ? k.profitNote : `Lợi nhuận: ${fmtMoney(k.profit, cur)}`, { x: 0.5, y: 6.55, w: 12.3, h: 0.35, fontFace: font, fontSize: 12, italic: true, color: "6B7280" });
  foot(s2);

  // Doanh thu theo kênh (chỉ dòng cùng loại tiền đối soát)
  const byCh = new Map<Channel, { rev: number; paid: number }>();
  // Đơn hủy không tính doanh thu (kể cả đơn hủy vẫn có tiền quyết toán, trạng thái "Lệch"); tiền đã thanh toán vẫn hiển thị.
  for (const l of r.lines.filter((x) => x.currency === cur)) {
    const e = byCh.get(l.channel) ?? { rev: 0, paid: 0 };
    e.rev += isCancelled(l) ? 0 : (l.orderAmount ?? 0);
    e.paid += l.settled ?? 0;
    byCh.set(l.channel, e);
  }
  const s3 = p.addSlide();
  titleBar(s3, "Doanh thu theo kênh");
  const sc = 10 ** minorDigits(cur);
  const labels = [...byCh.keys()].map((c) => CHANNEL_LABEL[c]);
  if (labels.length) {
    s3.addChart(
      p.ChartType.bar,
      [
        { name: "Doanh thu đơn hàng", labels, values: [...byCh.values()].map((e) => e.rev / sc) },
        { name: "Đã thanh toán", labels, values: [...byCh.values()].map((e) => e.paid / sc) },
      ],
      { x: 0.6, y: 1.2, w: 12.1, h: 5.4, barDir: "col", barGrouping: "clustered", chartColors: [color, "34A853"], showLegend: true, legendPos: "b", showValue: true, dataLabelFormatCode: "#,##0", valAxisLabelFormatCode: "#,##0", catAxisLabelFontFace: font, valAxisLabelFontFace: font, legendFontFace: font },
    );
  } else s3.addText("Không có dữ liệu trong kỳ.", { x: 0.6, y: 3, w: 12, h: 0.6, fontFace: font, fontSize: 18 });
  foot(s3);

  const top = r.lines.filter((l) => l.diff !== null && l.diff !== 0 && l.currency === cur).sort((a, b) => Math.abs(b.diff!) - Math.abs(a.diff!)).slice(0, opts.topN ?? 8);
  const s4 = p.addSlide();
  titleBar(s4, "Các đơn chênh lệch lớn nhất");
  if (top.length) {
    const rows: PptxGenJS.TableRow[] = [
      ["Mã đơn", "Kênh", "Kỳ vọng", "Đã thanh toán", "Chênh lệch", "Ghi chú"].map((t) => ({ text: t, options: { bold: true, fill: { color: "DCE8FA" } } })),
      ...top.map((l) => [l.orderId, CHANNEL_LABEL[l.channel], fmtMoney(l.expected, l.currency), fmtMoney(l.settled, l.currency), { text: fmtMoney(l.diff, l.currency), options: { color: (l.diff ?? 0) < 0 ? "C0392B" : "111827" } }, l.note || l.status].map((c) => (typeof c === "string" ? { text: c } : c))),
    ];
    s4.addTable(rows, { x: 0.5, y: 1.2, w: 12.3, fontFace: font, fontSize: 13, border: { type: "solid", color: "C9CED6", pt: 0.75 }, colW: [2.4, 1.6, 2.1, 2.1, 1.9, 2.2] });
  } else s4.addText("Không có đơn chênh lệch trong kỳ.", { x: 0.6, y: 3, w: 12, h: 0.6, fontFace: font, fontSize: 18 });
  foot(s4);

  const out = (await p.write({ outputType: "uint8array" })) as Uint8Array | ArrayBuffer;
  return out instanceof Uint8Array ? out : new Uint8Array(out);
}
