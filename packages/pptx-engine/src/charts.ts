import ExcelJS from "exceljs";
import type { ChartModel, ChartSeries, ChartType } from "./model";
import { attr, child, childrenNamed, els, escapeXml, find, findAll, parseXml, textOf, type XEl } from "./xml";

export const CT_CHART = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
export const REL_CHART = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";
export const REL_PACKAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package";
export const CT_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
export const CHART_URI = "http://schemas.openxmlformats.org/drawingml/2006/chart";

function cacheValues(ref: XEl | undefined): string[] {
  if (!ref) return [];
  // Danh mục nhiều cấp: lấy cấp trong cùng (c:lvl đầu tiên)
  const multi = find(ref, "c:multiLvlStrCache");
  if (multi) {
    const count = Number(attr(child(multi, "c:ptCount"), "val") ?? 0);
    const out: string[] = new Array(count).fill("");
    for (const pt of childrenNamed(child(multi, "c:lvl"), "c:pt")) out[Number(attr(pt, "idx") ?? 0)] = textOf(child(pt, "c:v"));
    return out;
  }
  const cache = find(ref, "c:strCache") ?? find(ref, "c:numCache");
  if (cache) {
    const count = Number(attr(child(cache, "c:ptCount"), "val") ?? 0);
    const out: string[] = new Array(count).fill("");
    for (const pt of childrenNamed(cache, "c:pt")) {
      const i = Number(attr(pt, "idx") ?? 0);
      out[i] = textOf(child(pt, "c:v"));
    }
    return out;
  }
  // c:strLit / c:numLit
  const lit = find(ref, "c:strLit") ?? find(ref, "c:numLit");
  if (lit) return childrenNamed(lit, "c:pt").map((p) => textOf(child(p, "c:v")));
  const v = child(ref, "c:v");
  return v ? [textOf(v)] : [];
}

function seriesColor(ser: XEl): string | undefined {
  const sf = find(child(ser, "c:spPr"), "a:solidFill");
  const srgb = child(sf, "a:srgbClr");
  return srgb ? attr(srgb, "val")?.toUpperCase() : undefined;
}

/** Đọc c:chartSpace thành ChartModel (giá trị từ cache trong tệp). */
export function parseChartXml(xml: string, target?: string): ChartModel {
  const doc = parseXml(xml);
  const plot = find(doc.root, "c:plotArea");
  const kinds = els(plot).filter((c) => /Chart$/.test(c.name) && c.name !== "c:chart");
  const first = kinds[0];
  let type: ChartType = "col";
  let readOnlyReason: string | undefined;
  if (!first) readOnlyReason = "Không đọc được kiểu biểu đồ";
  else if (first.name === "c:barChart" || first.name === "c:bar3DChart") type = attr(child(first, "c:barDir"), "val") === "bar" ? "bar" : "col";
  else if (first.name === "c:lineChart" || first.name === "c:line3DChart") type = "line";
  else if (first.name === "c:pieChart" || first.name === "c:pie3DChart" || first.name === "c:doughnutChart") type = "pie";
  else if (first.name === "c:areaChart" || first.name === "c:area3DChart") type = "area";
  else readOnlyReason = `Kiểu ${first.name.replace("c:", "")} chỉ hiển thị gần đúng`;
  if (kinds.length > 1) readOnlyReason = "Biểu đồ kết hợp chỉ hiển thị chuỗi đầu tiên";
  const series: ChartSeries[] = [];
  let categories: string[] = [];
  for (const ser of childrenNamed(first, "c:ser")) {
    const tx = child(ser, "c:tx");
    const name = tx ? cacheValues(child(tx, "c:strRef") ?? tx)[0] ?? textOf(find(tx, "c:v")) : `Chuỗi ${series.length + 1}`;
    const cat = child(ser, "c:cat") ?? child(ser, "c:xVal");
    if (!categories.length && cat) categories = cacheValues(child(cat, "c:multiLvlStrRef") ?? child(cat, "c:strRef") ?? child(cat, "c:numRef") ?? cat);
    const val = child(ser, "c:val") ?? child(ser, "c:yVal");
    const values = cacheValues(child(val, "c:numRef") ?? val).map((v) => (v === "" ? null : Number(v)));
    series.push({ name: name || `Chuỗi ${series.length + 1}`, values, color: seriesColor(ser) });
  }
  const n = Math.max(categories.length, ...series.map((s) => s.values.length), 0);
  if (categories.length < n) categories = Array.from({ length: n }, (_, i) => categories[i] ?? String(i + 1));
  const titleNode = child(find(doc.root, "c:chart"), "c:title");
  const title = titleNode ? findAll(titleNode, "a:t").map((t) => textOf(t)).join("") || undefined : undefined;
  const deleted = attr(child(find(doc.root, "c:chart"), "c:autoTitleDeleted"), "val") === "1";
  const showLabels = attr(find(first, "c:showVal"), "val") === "1";
  const showLegend = !!child(find(doc.root, "c:chart"), "c:legend");
  return { type, title: deleted && !title ? undefined : title, categories, series, showLabels, showLegend, target, readOnlyReason };
}

/** Tên cột Excel (0 → A). */
function colName(i: number): string {
  let s = "";
  i++;
  while (i > 0) {
    const m = (i - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    i = Math.floor((i - 1) / 26);
  }
  return s;
}

const v = (s: string) => `<c:v>${escapeXml(s)}</c:v>`;

function strCache(vals: string[]): string {
  return `<c:strCache><c:ptCount val="${vals.length}"/>${vals.map((x, i) => `<c:pt idx="${i}">${v(x)}</c:pt>`).join("")}</c:strCache>`;
}
function numCache(vals: (number | null)[]): string {
  return `<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${vals.length}"/>${vals
    .map((x, i) => (x === null || !Number.isFinite(x) ? "" : `<c:pt idx="${i}">${v(String(x))}</c:pt>`))
    .join("")}</c:numCache>`;
}

const DEFAULT_COLORS = ["4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47"];

/**
 * Dựng chart part (DrawingML) có tham chiếu Sheet1 và cache giá trị — PowerPoint/LibreOffice hiển thị
 * ngay, PowerPoint sửa dữ liệu qua workbook nhúng (rId1).
 */
export function buildChartXml(m: ChartModel, opts: { embedRid?: string } = {}): string {
  const n = m.categories.length;
  const catRef = `Sheet1!$A$2:$A$${n + 1}`;
  const sers = m.series
    .map((s, i) => {
      const col = colName(i + 1);
      // Chỉ nhận hex 6 ký tự (giá trị từ bảng tạm/tệp lạ không được chèn thẳng vào XML).
      const color = typeof s.color === "string" && /^[0-9A-Fa-f]{6}$/.test(s.color) ? s.color : DEFAULT_COLORS[i % DEFAULT_COLORS.length];
      const spPr =
        m.type === "line"
          ? `<c:spPr><a:ln w="28575" cap="rnd"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill><a:round/></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="5"/></c:marker>`
          : m.type === "pie"
            ? ""
            : `<c:spPr><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></c:spPr>`;
      const dPts =
        m.type === "pie"
          ? m.categories.map((_, k) => `<c:dPt><c:idx val="${k}"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="${DEFAULT_COLORS[k % DEFAULT_COLORS.length]}"/></a:solidFill></c:spPr></c:dPt>`).join("")
          : "";
      const inv = m.type === "col" || m.type === "bar" ? `<c:invertIfNegative val="0"/>` : "";
      const smooth = m.type === "line" ? `<c:smooth val="0"/>` : "";
      return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:strRef><c:f>Sheet1!$${col}$1</c:f>${strCache([s.name])}</c:strRef></c:tx>${spPr}${inv}${dPts}<c:cat><c:strRef><c:f>${catRef}</c:f>${strCache(m.categories)}</c:strRef></c:cat><c:val><c:numRef><c:f>Sheet1!$${col}$2:$${col}$${n + 1}</c:f>${numCache(s.values.slice(0, n))}</c:numRef></c:val>${smooth}</c:ser>`;
    })
    .join("");
  const dLbls = `<c:dLbls><c:showLegendKey val="0"/><c:showVal val="${m.showLabels ? 1 : 0}"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>${m.type === "pie" ? `<c:showLeaderLines val="1"/>` : ""}</c:dLbls>`;
  const axIds = `<c:axId val="111111111"/><c:axId val="222222222"/>`;
  let chart: string;
  if (m.type === "pie") chart = `<c:pieChart><c:varyColors val="1"/>${sers}${dLbls}<c:firstSliceAng val="0"/></c:pieChart>`;
  else if (m.type === "line") chart = `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${sers}${dLbls}<c:marker val="1"/>${axIds}</c:lineChart>`;
  else if (m.type === "area") chart = `<c:areaChart><c:grouping val="standard"/><c:varyColors val="0"/>${sers}${dLbls}${axIds}</c:areaChart>`;
  else chart = `<c:barChart><c:barDir val="${m.type === "bar" ? "bar" : "col"}"/><c:grouping val="clustered"/><c:varyColors val="0"/>${sers}${dLbls}<c:gapWidth val="150"/>${axIds}</c:barChart>`;
  const axes =
    m.type === "pie"
      ? ""
      : `<c:catAx><c:axId val="111111111"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${m.type === "bar" ? "l" : "b"}"/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="222222222"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx><c:valAx><c:axId val="222222222"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${m.type === "bar" ? "b" : "l"}"/><c:majorGridlines><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr></c:majorGridlines><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="111111111"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>`;
  const title = m.title
    ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1600" b="1"/></a:pPr><a:r><a:rPr lang="vi-VN" sz="1600" b="1"/><a:t>${escapeXml(m.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>`
    : `<c:autoTitleDeleted val="1"/>`;
  const legend = m.showLegend !== false ? `<c:legend><c:legendPos val="${m.type === "pie" ? "r" : "b"}"/><c:overlay val="0"/></c:legend>` : "";
  const ext = opts.embedRid ? `<c:externalData r:id="${opts.embedRid}"><c:autoUpdate val="0"/></c:externalData>` : "";
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:date1904 val="0"/><c:lang val="vi-VN"/><c:roundedCorners val="0"/><c:chart>${title}<c:plotArea><c:layout/>${chart}${axes}</c:plotArea>${legend}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1200"/></a:pPr><a:endParaRPr lang="vi-VN"/></a:p></c:txPr>${ext}</c:chartSpace>`;
}

/** Workbook nhúng (Sheet1) để PowerPoint mở "Sửa dữ liệu". */
export async function buildChartWorkbook(m: ChartModel): Promise<Uint8Array> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("Sheet1");
  ws.getCell(1, 1).value = "";
  m.series.forEach((s, i) => (ws.getCell(1, i + 2).value = s.name));
  m.categories.forEach((c, r) => {
    ws.getCell(r + 2, 1).value = c;
    m.series.forEach((s, i) => {
      const x = s.values[r];
      ws.getCell(r + 2, i + 2).value = x === null || x === undefined || !Number.isFinite(x) ? null : x;
    });
  });
  const out = await wb.xlsx.writeBuffer();
  return new Uint8Array(out as ArrayBuffer);
}

/** Biểu đồ mặc định cho lệnh Chèn → Biểu đồ. */
export function sampleChart(type: ChartType = "col"): ChartModel {
  return {
    type,
    title: "Doanh thu theo quý",
    categories: ["Quý 1", "Quý 2", "Quý 3", "Quý 4"],
    series: [
      { name: "Năm 2025", values: [120, 150, 170, 210] },
      { name: "Năm 2026", values: [140, 165, 190, 240] },
    ],
    showLabels: false,
    showLegend: true,
  };
}
