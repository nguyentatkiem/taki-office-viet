import ExcelJS from "exceljs";
import JSZip from "jszip";
import { formatValue } from "./format";
import { recalc } from "./formula";
import { injectCharts, readCharts, sheetPathsOf } from "./charts";
import { readCondFormats, writeCondFormats } from "./condfmt";
import { DEFAULT_COL_PX, key, newSheet, parseKey, parseRangeA1, typeOf, usedExtent, type BorderLine, type CellBorder, type CellModel, type CellStyle, type CellValue, type CfRule, type CfValue, type FilterColumnModel, type SheetModel, type WorkbookModel } from "./model";
import { readValidations, writeValidations } from "./validation";
import { alignPivotFieldsToHeaders, injectPivots, readPivots } from "./pivot";

/** Handle giữ workbook gốc để ghi ngược, bảo toàn phần chưa sửa mà thư viện giữ được. */
export interface XlsxHandle {
  wb: ExcelJS.Workbook;
}

export interface LoadResult {
  model: WorkbookModel;
  warnings: string[];
  handle: XlsxHandle;
}

type ExcelCell = ExcelJS.Cell;

const VT = ExcelJS.ValueType;

function argbToHex(argb: string | undefined): string | undefined {
  if (!argb || typeof argb !== "string") return undefined;
  const h = argb.length === 8 ? argb.slice(2) : argb;
  return /^[0-9a-f]{6}$/i.test(h) ? `#${h.toUpperCase()}` : undefined;
}
function hexToArgb(hex: string): string {
  return `FF${hex.replace("#", "").toUpperCase()}`;
}

function readStyle(cell: ExcelCell): CellStyle | undefined {
  const s: CellStyle = {};
  const f = cell.font;
  if (f?.bold) s.bold = true;
  if (f?.italic) s.italic = true;
  if (f?.underline) s.underline = true;
  if (f?.size && f.size !== 11) s.fontSize = f.size;
  if (f?.name && f.name !== "Calibri") s.font = f.name;
  const v = cell.alignment?.vertical;
  if (v === "top" || v === "middle" || v === "bottom") s.valign = v;
  const color = argbToHex(f?.color?.argb);
  if (color && color !== "#000000") s.color = color;
  const fill = cell.fill as ExcelJS.FillPattern | undefined;
  if (fill?.type === "pattern" && fill.pattern === "solid") {
    const fg = argbToHex(fill.fgColor?.argb);
    if (fg) s.fill = fg;
  }
  const h = cell.alignment?.horizontal;
  if (h === "left" || h === "center" || h === "right") s.align = h;
  if (cell.alignment?.wrapText) s.wrap = true;
  const b = cell.border as Partial<Record<"top" | "bottom" | "left" | "right", { style?: string }>> | undefined;
  if (b) {
    const out: CellBorder = {};
    for (const side of ["top", "bottom", "left", "right"] as const) {
      const st = b[side]?.style;
      if (st && ["thin", "medium", "thick", "double", "dotted", "dashed"].includes(st)) out[side] = st as BorderLine;
      else if (st) out[side] = "thin";
    }
    if (Object.keys(out).length) s.border = out;
  }
  return Object.keys(s).length ? s : undefined;
}

function readValue(cell: ExcelCell): Pick<CellModel, "v" | "t" | "f" | "cached"> | null {
  const raw = cell.value as unknown;
  if (raw === null || raw === undefined) return null;
  switch (cell.type) {
    case VT.Number:
      return { v: raw as number, t: "n" };
    case VT.String:
    case VT.SharedString:
      return { v: String(raw), t: "s" };
    case VT.Date:
      return { v: raw as Date, t: "d" };
    case VT.Boolean:
      return { v: raw as boolean, t: "b" };
    case VT.RichText:
      return { v: ((raw as { richText: { text: string }[] }).richText ?? []).map((r) => r.text).join(""), t: "s" };
    case VT.Hyperlink: {
      const h = raw as { text?: unknown };
      return { v: typeof h.text === "string" ? h.text : String(h.text ?? ""), t: "s" };
    }
    case VT.Error:
      return { v: (raw as { error: string }).error, t: "e" };
    case VT.Formula: {
      const f = cell.formula;
      let res = (cell.result as unknown) ?? null;
      if (res && typeof res === "object" && !(res instanceof Date)) res = (res as { error?: string }).error ?? null;
      const cached = res as CellValue;
      if (!f) return { v: cached, t: typeOf(cached) };
      const isErr = typeof cached === "string" && /^#[A-Z/0!?]+/.test(cached) && cached.length < 10;
      return { v: cached, t: isErr ? "e" : typeOf(cached), f, cached };
    }
    default:
      return { v: String(raw), t: "s" };
  }
}

/** Drawing có đối tượng sẽ mất khi lưu: hình vẽ/nhóm/đường nối, khung đồ họa không phải biểu đồ, nội dung thay thế (mc:). */
export function drawingAtRisk(xml: string): boolean {
  for (const m of xml.matchAll(/<xdr:(twoCellAnchor|oneCellAnchor|absoluteAnchor)\b[\s\S]*?<\/xdr:\1>/g)) {
    const a = m[0];
    if (/<xdr:(sp|grpSp|cxnSp|contentPart)\b/.test(a) || /<mc:AlternateContent\b/.test(a)) return true;
    if (/<xdr:graphicFrame\b/.test(a) && !/<(?:\w+:)?chart\b[^>]*\br:id=/.test(a)) return true;
  }
  return /<mc:AlternateContent\b/.test(xml.replace(/<xdr:(twoCellAnchor|oneCellAnchor|absoluteAnchor)\b[\s\S]*?<\/xdr:\1>/g, ""));
}

async function inspectParts(bytes: Uint8Array): Promise<string[]> {
  const warnings: string[] = [];
  try {
    const zip = await JSZip.loadAsync(bytes);
    const names = Object.keys(zip.files);
    if (names.some((n) => n.startsWith("xl/charts/"))) warnings.push("chartsMayBeLost");
    if (names.some((n) => n.startsWith("xl/pivotTables/") || n.startsWith("xl/pivotCache/"))) warnings.push("pivotsMayBeLost");
    if (names.some((n) => n.startsWith("xl/externalLinks/"))) warnings.push("externalLinks");
    if (names.some((n) => /vbaProject\.bin$/i.test(n))) warnings.push("macrosDropped");
    // ExcelJS không đọc ghi chú ô (xl/comments*.xml + VML, bình luận dạng luồng) → sẽ mất khi lưu.
    if (names.some((n) => /^xl\/comments\d*\.xml$/i.test(n) || n.startsWith("xl/threadedComments/"))) warnings.push("commentsMayBeLost");
    // Chỉ cảnh báo khi drawing có thứ ExcelJS/TAKI không giữ được (hình vẽ, nhóm, đường nối, khung không phải biểu đồ).
    const drawingXml = await Promise.all(names.filter((n) => /^xl\/drawings\/[^/]+\.xml$/.test(n)).slice(0, 50).map((n) => zip.file(n)!.async("string")));
    if (drawingXml.some(drawingAtRisk)) warnings.push("drawingsMayBeLost");
    if (names.some((n) => n.startsWith("xl/slicers/") || n.startsWith("xl/timelines/"))) warnings.push("slicersMayBeLost");
    const sheetXml = await Promise.all(names.filter((n) => /^xl\/worksheets\/sheet\d+\.xml$/.test(n)).slice(0, 50).map((n) => zip.file(n)!.async("string")));
    if (sheetXml.some((x) => x.includes("<conditionalFormatting"))) warnings.push("conditionalFormatsMayChange");
    if (sheetXml.some((x) => x.includes("<sparklineGroups") || x.includes("x14:sparkline"))) warnings.push("sparklinesMayBeLost");
  } catch {
    /* sniff đã kiểm tra */
  }
  return warnings;
}

function sheetFromWorksheet(ws: ExcelJS.Worksheet): SheetModel {
  const s = newSheet(ws.name);
  s.sourceId = ws.id;
  s.state = (ws.state as SheetModel["state"]) ?? "visible";
  s.protected = !!(ws as unknown as { sheetProtection?: { sheet?: boolean } }).sheetProtection?.sheet;
  const view = ws.views?.[0] as { state?: string; xSplit?: number; ySplit?: number } | undefined;
  if (view?.state === "frozen") s.frozen = { rows: view.ySplit ?? 0, cols: view.xSplit ?? 0 };
  ws.eachRow({ includeEmpty: false }, (row, rn) => {
    if (row.height) s.rowHeights[rn - 1] = Math.round((row.height * 4) / 3);
    row.eachCell({ includeEmpty: false }, (cell, cn) => {
      if (cell.type === VT.Merge) return;
      const val = readValue(cell);
      const style = readStyle(cell);
      const numFmt = cell.numFmt && cell.numFmt !== "General" ? cell.numFmt : undefined;
      if (!val && !style) return;
      const cm: CellModel = { ...(val ?? { v: null, t: "s" }), numFmt, style };
      if (val && !val.f) cm.src = valueSig(cm);
      s.cells.set(key(rn - 1, cn - 1), cm);
    });
  });
  (ws.columns ?? []).forEach((col, i) => {
    if (col && col.width && Math.abs(col.width - 8.43) > 0.2) s.colWidths[i] = Math.round(col.width * 7 + 5);
  });
  const merges = (ws.model as unknown as { merges?: string[] }).merges;
  s.merges = Array.isArray(merges) ? [...merges] : [];
  s.sourceMerges = [...s.merges];
  const af = ws.autoFilter as unknown;
  if (typeof af === "string") s.autoFilter = af;
  else if (af && typeof af === "object" && "from" in (af as object)) {
    const a = af as { from: string | { row: number; column: number }; to: string | { row: number; column: number } };
    const cell = (x: string | { row: number; column: number }) => (typeof x === "string" ? x : `${String.fromCharCode(64 + x.column)}${x.row}`);
    s.autoFilter = `${cell(a.from)}:${cell(a.to)}`;
  }
  try {
    const cf = readCondFormats(ws);
    if (cf.length) s.condFormats = cf;
    const dv = readValidations(ws);
    if (dv.length) s.validations = dv;
  } catch {
    /* quy tắc lạ — giữ nguyên trong tệp */
  }
  const ext = usedExtent(s);
  s.rowCount = Math.max(ext.rows + 50, 100, ws.rowCount);
  s.colCount = Math.max(ext.cols + 5, 26, ws.columnCount);
  return s;
}

function readNameDisplay(wb: ExcelJS.Workbook): Record<string, string> {
  const out: Record<string, string> = {};
  try {
    const list = (wb.definedNames as unknown as { model?: { name: string; ranges: string[] }[] }).model ?? [];
    for (const d of list) if (d?.name && d.ranges?.length === 1) out[d.name.toLowerCase()] = d.name;
  } catch {
    /* không có tên */
  }
  return out;
}

/** Tên được định nghĩa (workbook-level) → tham chiếu "Sheet!$A$1:$B$2". */
function readDefinedNames(wb: ExcelJS.Workbook): Record<string, string> {
  const out: Record<string, string> = {};
  try {
    const list = (wb.definedNames as unknown as { model?: { name: string; ranges: string[] }[] }).model ?? [];
    for (const d of list) if (d?.name && d.ranges?.length === 1) out[d.name.toLowerCase()] = d.ranges[0];
  } catch {
    /* không có tên */
  }
  return out;
}

interface CfBlock {
  sqref: string;
  type: string;
  priority: number;
  vals: (string | undefined)[];
  gte: (boolean | undefined)[];
  showValue?: boolean;
  /** Kiểu mốc ở khối x14 (thanh dữ liệu). */
  types?: string[];
}
const unXml = (v: string) => v.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, "&");

/** Khối cfRule (thanh dữ liệu / biểu tượng / thang màu) trong XML sheet, cả phần thường và phần mở rộng x14. */
function cfBlocks(xml: string): CfBlock[] {
  const out: CfBlock[] = [];
  const keep = (type: string) => ["dataBar", "iconSet", "colorScale"].includes(type);
  for (const cf of xml.matchAll(/<conditionalFormatting\b[^>]*sqref="([^"]+)"[^>]*>([\s\S]*?)<\/conditionalFormatting>/g)) {
    for (const r of cf[2].matchAll(/<cfRule\b([^>]*)>([\s\S]*?)<\/cfRule>/g)) {
      const type = /\btype="([^"]+)"/.exec(r[1])?.[1] ?? "";
      if (!keep(type)) continue;
      const cfvos = [...r[2].matchAll(/<cfvo\b([^>]*?)\/?>/g)].map((m) => m[1]);
      const sv = /<(?:dataBar|iconSet)\b[^>]*\bshowValue="(0|1|false|true)"/.exec(r[2])?.[1];
      // Thanh dữ liệu: kiểu mốc thật (autoMin/autoMax) nằm ở khối x14 tương ứng.
      const xid = type === "dataBar" ? /<x14:id>([^<]+)<\/x14:id>/.exec(r[2])?.[1] : undefined;
      const xr = xid ? new RegExp(`<x14:cfRule\\b[^>]*\\bid="${xid.replace(/[{}-]/g, "\\$&")}"[^>]*>([\\s\\S]*?)<\/x14:cfRule>`).exec(xml) : null;
      const xtypes = xr ? [...xr[1].matchAll(/<x14:cfvo\b[^>]*\btype="([^"]+)"/g)].map((m) => m[1]) : undefined;
      out.push({
        ...(xtypes?.length ? { types: xtypes } : {}),
        sqref: cf[1],
        type,
        priority: Number(/\bpriority="(\d+)"/.exec(r[1])?.[1] ?? 0),
        vals: cfvos.map((a) => { const v = /\bval="([^"]*)"/.exec(a)?.[1]; return v === undefined ? undefined : unXml(v); }),
        gte: cfvos.map((a) => { const g = /\bgte="(0|1|false|true)"/.exec(a)?.[1]; return g === undefined ? undefined : g === "1" || g === "true"; }),
        ...(sv !== undefined ? { showValue: sv === "1" || sv === "true" } : {}),
      });
    }
  }
  for (const cf of xml.matchAll(/<x14:conditionalFormatting\b[^>]*>([\s\S]*?)<\/x14:conditionalFormatting>/g)) {
    const sqref = /<xm:sqref>([^<]+)<\/xm:sqref>/.exec(cf[1])?.[1] ?? "";
    for (const r of cf[1].matchAll(/<x14:cfRule\b([^>]*)>([\s\S]*?)<\/x14:cfRule>/g)) {
      const type = /\btype="([^"]+)"/.exec(r[1])?.[1] ?? "";
      if (type !== "iconSet") continue; // thanh dữ liệu x14 đi kèm khối thường (đã đọc ở trên)
      const cfvos = [...r[2].matchAll(/<x14:cfvo\b([^>]*?)(?:\/>|>([\s\S]*?)<\/x14:cfvo>)/g)];
      const sv = /<x14:iconSet\b[^>]*\bshowValue="(0|1|false|true)"/.exec(r[2])?.[1];
      out.push({
        sqref,
        type,
        priority: Number(/\bpriority="(\d+)"/.exec(r[1])?.[1] ?? 0),
        vals: cfvos.map((m) => { const f = /<xm:f>([\s\S]*?)<\/xm:f>/.exec(m[2] ?? "")?.[1]; return f === undefined ? undefined : unXml(f); }),
        gte: cfvos.map((m) => { const g = /\bgte="(0|1|false|true)"/.exec(m[1])?.[1]; return g === undefined ? undefined : g === "1" || g === "true"; }),
        ...(sv !== undefined ? { showValue: sv === "1" || sv === "true" } : {}),
      });
    }
  }
  return out;
}

/** ExcelJS ép mốc cfvo thành số (mất công thức như $B$1), bỏ gte và showValue của dataBar — bù lại từ XML gốc. */
function patchCfFromXml(s: SheetModel, xml: string) {
  const blocks = cfBlocks(xml);
  const used = new Set<number>();
  for (const rule of s.condFormats ?? []) {
    const type = rule.kind === "dataBar" ? "dataBar" : rule.kind === "iconSet" ? "iconSet" : rule.scaleCfvo ? "colorScale" : "";
    if (!type) continue;
    const i = blocks.findIndex((b, j) => !used.has(j) && b.type === type && b.sqref.replace(/\$/g, "") === rule.ref.replace(/\$/g, ""));
    if (i < 0) continue;
    used.add(i);
    const b = blocks[i];
    const fix = (list: CfValue[]) =>
      list.map((cv, k) => {
        const raw = b.vals[k];
        let out: CfValue = cv;
        if (raw !== undefined) {
          const n = Number(raw);
          out = { ...out, value: raw.trim() !== "" && Number.isFinite(n) ? n : raw };
        }
        if (b.gte[k] === false) out = { ...out, gte: false };
        return out;
      });
    if (rule.kind === "dataBar" && rule.bar) {
      let [min, max] = fix([rule.bar.min, rule.bar.max]);
      if (b.types?.[0] === "autoMin") min = { type: "autoMin" };
      if (b.types?.[1] === "autoMax") max = { type: "autoMax" };
      rule.bar = { ...rule.bar, min, max, ...(b.showValue === false ? { hideValue: true } : {}) };
    } else if (rule.kind === "iconSet" && rule.icons) rule.icons = { ...rule.icons, cfvo: fix(rule.icons.cfvo), ...(b.showValue === false ? { hideValue: true } : {}) };
    else if (rule.scaleCfvo) rule.scaleCfvo = fix(rule.scaleCfvo);
  }
}

/** Thêm gte="0" vào cfvo thứ k của một khối cfRule (thường hoặc x14). */
function setGteInRule(block: string, cfvoTag: "cfvo" | "x14:cfvo", flags: (boolean | undefined)[]): string {
  let k = 0;
  const re = new RegExp(`<${cfvoTag}\\b([^>]*?)(\\/?)>`, "g");
  return block.replace(re, (m, attrs: string, slash: string) => {
    const off = flags[k++] === false;
    if (!off || /\bgte=/.test(attrs)) return m;
    return `<${cfvoTag}${attrs} gte="0"${slash}>`;
  });
}

/** Ghi lại những gì ExcelJS không ghi: showValue="0" (thanh dữ liệu) và gte="0" (mốc biểu tượng). Quy tắc của sheet có ưu tiên 1..n theo thứ tự. */
const X14_NS = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const XM_NS = "http://schemas.microsoft.com/office/excel/2006/main";
const argbOf = (hex: string) => "FF" + hex.replace(/^#/, "").toUpperCase();

/** Khối x14:conditionalFormatting cho thanh dữ liệu (Excel 2010+: số âm, trục, tô đặc, viền, autoMin/autoMax). */
function x14DataBarBlock(r: CfRule, id: string): string {
  const b = r.bar!;
  const cfvo = (c: CfValue) => `<x14:cfvo type="${c.type}"${c.gte === false ? ' gte="0"' : ""}${c.value !== undefined ? `><xm:f>${xmlAttr(String(c.value))}</xm:f></x14:cfvo>` : "/>"}`;
  const attrs = [
    'minLength="0" maxLength="100"',
    b.border ? 'border="1"' : "",
    b.gradient ? "" : 'gradient="0"',
    b.direction === "rightToLeft" ? 'direction="rightToLeft"' : "",
    b.negColor ? 'negativeBarColorSameAsPositive="0"' : "",
    b.axis !== "auto" ? `axisPosition="${b.axis === "middle" ? "middle" : "none"}"` : "",
  ].filter(Boolean).join(" ");
  const kids = [
    cfvo(b.min),
    cfvo(b.max),
    b.border ? `<x14:borderColor rgb="${argbOf(b.borderColor ?? b.color)}"/>` : "",
    b.negColor ? `<x14:negativeFillColor rgb="${argbOf(b.negColor)}"/>` : "",
    b.axis !== "none" ? `<x14:axisColor rgb="${argbOf(b.axisColor ?? "#000000")}"/>` : "",
  ].join("");
  return `<x14:conditionalFormatting xmlns:xm="${XM_NS}"><x14:cfRule type="dataBar" id="${id}"><x14:dataBar ${attrs}>${kids}</x14:dataBar></x14:cfRule><xm:sqref>${xmlAttr(r.ref)}</xm:sqref></x14:conditionalFormatting>`;
}

/**
 * Bù phần ExcelJS không ghi: showValue="0" (chỉ hiện thanh/biểu tượng), gte="0" của mốc bộ biểu tượng,
 * và khối x14 của thanh dữ liệu (ExcelJS chỉ ghi khi tô đặc → thanh chuyển màu mất màu số âm/trục).
 */
async function writeCfExtras(bytes: Uint8Array, model: WorkbookModel): Promise<Uint8Array> {
  const needs = (r: CfRule) => r.kind === "dataBar" || !!r.stopIfTrue || (r.kind === "iconSet" && (r.icons?.cfvo.some((c) => c.gte === false) || r.icons?.hideValue));
  const targets = model.sheets.filter((s) => s.condFormats?.some(needs));
  if (!targets.length) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  const paths = await sheetPathsOf(zip);
  for (const s of targets) {
    const p = paths.get(s.name);
    if (!p) continue;
    let xml = await zip.file(p)!.async("string");
    const before = xml;
    const blocks: string[] = [];
    const seen = new Map<string, number>();
    s.condFormats!.forEach((r, i) => {
      if (!needs(r)) return;
      // Ưu tiên thật đã ghi (giữ ưu tiên gốc khi không sửa — không nhất thiết là 1..n).
      const pr = r.priority ?? i + 1;
      if (r.stopIfTrue) {
        const re = new RegExp(`(<(?:x14:)?cfRule\\b(?![^>]*stopIfTrue)[^>]*\\bpriority="${pr}")`, "g");
        xml = xml.replace(re, '$1 stopIfTrue="1"');
      }
      if (r.kind === "iconSet" && r.icons?.hideValue) {
        xml = xml.replace(new RegExp(`(<cfRule\\b[^>]*\\btype="iconSet"[^>]*\\bpriority="${pr}"[^>]*>\\s*<iconSet)(?![^>]*showValue)`), '$1 showValue="0"');
        xml = xml.replace(new RegExp(`(<x14:cfRule\\b[^>]*\\btype="iconSet"[^>]*\\bpriority="${pr}"[^>]*>\\s*<x14:iconSet)(?![^>]*showValue)`), '$1 showValue="0"');
      }
      if (r.kind === "dataBar") {
        if (r.bar?.hideValue) {
          const re = new RegExp(`(<cfRule\\b[^>]*\\btype="dataBar"[^>]*\\bpriority="${pr}"[^>]*>\\s*<dataBar)(?![^>]*showValue)`);
          xml = xml.replace(re, '$1 showValue="0"');
        }
        if (!r.bar) return;
        // Quy tắc thanh dữ liệu thứ n của vùng này trong XML cổ điển.
        const nth = seen.get(r.ref) ?? 0;
        seen.set(r.ref, nth + 1);
        const cfRe = new RegExp(`(<conditionalFormatting\\b[^>]*\\bsqref="${xmlAttr(r.ref).replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}"[^>]*>)([\\s\\S]*?)(<\\/conditionalFormatting>)`);
        xml = xml.replace(cfRe, (_m, open: string, body: string, close: string) => {
          let k = -1;
          const nb = body.replace(/<cfRule\b[^>]*\btype="dataBar"[^>]*>[\s\S]*?<\/cfRule>/g, (rule) => {
            if (++k !== nth) return rule;
            // Mốc autoMin/autoMax không hợp lệ ở phần cổ điển.
            let out = rule.replace(/<cfvo type="autoMin"/g, '<cfvo type="min"').replace(/<cfvo type="autoMax"/g, '<cfvo type="max"');
            const idm = /<x14:id>([^<]+)<\/x14:id>/.exec(out);
            if (idm && xml.includes(`<x14:cfRule type="dataBar" id="${idm[1]}"`)) return out;
            // Đúng MỘT extLst: bỏ extLst ExcelJS ghi (id rỗng/không có khối) rồi ghi lại.
            const id = idm?.[1] ?? `{${globalThis.crypto.randomUUID().toUpperCase()}}`;
            out = out.replace(/<extLst>[\s\S]*?<\/extLst>/g, "").replace(/<\/cfRule>$/, `<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="${X14_NS}"><x14:id>${id}</x14:id></ext></extLst></cfRule>`);
            blocks.push(x14DataBarBlock(r, id));
            return out;
          });
          return open + nb + close;
        });
        return;
      }
      if (r.kind !== "iconSet" || !r.icons?.cfvo.some((c) => c.gte === false)) return;
      const flags = r.icons.cfvo.map((c) => c.gte);
      xml = xml.replace(new RegExp(`<cfRule\\b[^>]*\\btype="iconSet"[^>]*\\bpriority="${pr}"[^>]*>[\\s\\S]*?<\\/cfRule>`), (m) => setGteInRule(m, "cfvo", flags));
      xml = xml.replace(new RegExp(`<x14:cfRule\\b[^>]*\\btype="iconSet"[^>]*\\bpriority="${pr}"[^>]*>[\\s\\S]*?<\\/x14:cfRule>`), (m) => setGteInRule(m, "x14:cfvo", flags));
    });
    if (blocks.length) {
      const all = blocks.join("");
      const tail = /<extLst>((?:(?!<extLst>)[\s\S])*)<\/extLst>(\s*<\/worksheet>)$/.exec(xml);
      if (tail && tail[1].includes("</x14:conditionalFormattings>")) {
        const inner = tail[1].replace("</x14:conditionalFormattings>", all + "</x14:conditionalFormattings>");
        xml = xml.slice(0, tail.index) + `<extLst>${inner}</extLst>` + tail[2];
      } else {
        const ext = `<ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${X14_NS}"><x14:conditionalFormattings>${all}</x14:conditionalFormattings></ext>`;
        xml = tail ? xml.slice(0, tail.index) + `<extLst>${ext}${tail[1]}</extLst>` + tail[2] : xml.replace(/<\/worksheet>\s*$/, `<extLst>${ext}</extLst></worksheet>`);
      }
    }
    if (xml !== before) zip.file(p, xml);
  }
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

/** Điều kiện lọc (filterColumn) của AutoFilter trong XML sheet — ExcelJS không đọc phần này. */
async function readFilterColumns(zip: JSZip, sheetPath: string): Promise<Record<number, FilterColumnModel> | undefined> {
  const xml = await zip.file(sheetPath)?.async("string");
  const af = xml && /<autoFilter\b[^>]*ref="([^"]+)"[^>]*>([\s\S]*?)<\/autoFilter>/.exec(xml);
  if (!af) return undefined;
  const rg = parseRangeA1(af[1].replace(/\$/g, ""));
  if (!rg) return undefined;
  const out: Record<number, FilterColumnModel> = {};
  const un = (t: string) => t.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, "&");
  for (const m of af[2].matchAll(/<filterColumn\b[^>]*colId="(\d+)"[^>]*>([\s\S]*?)<\/filterColumn>/g)) {
    const col = rg.c1 + Number(m[1]);
    const vals = [...m[2].matchAll(/<filter\b[^>]*val="([^"]*)"/g)].map((x) => un(x[1]));
    const custom = /<customFilter\b[^>]*val="\*([^"*]*)\*"/.exec(m[2]);
    if (vals.length || /<filters\b[^>]*blank="1"/.test(m[2])) out[col] = { values: vals };
    else if (custom) out[col] = { values: null, contains: un(custom[1]) };
  }
  return out;
}

/**
 * Phần xl/drawings/*.xml không phải drawing của sheet (vd. c:userShapes của biểu đồ) làm ExcelJS lỗi khi có rels.
 * Bỏ chúng khỏi bản đưa cho ExcelJS; biểu đồ (kèm userShapes) được đọc/ghi riêng từ gói gốc.
 */
async function withoutChartDrawings(bytes: Uint8Array): Promise<Uint8Array> {
  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(bytes);
  } catch {
    return bytes;
  }
  const names = Object.keys(zip.files).filter((n) => /^xl\/drawings\/[^/]+\.xml$/.test(n));
  let changed = false;
  for (const n of names) {
    const head = (await zip.file(n)!.async("string")).slice(0, 600);
    if (/<(?:\w+:)?userShapes\b/.test(head) || !/<(?:\w+:)?wsDr\b/.test(head)) {
      zip.remove(n);
      zip.remove(n.replace(/([^/]+)$/, "_rels/$1.rels"));
      changed = true;
    }
  }
  return changed ? new Uint8Array(await zip.generateAsync({ type: "uint8array" })) : bytes;
}

export async function loadXlsx(bytes: Uint8Array): Promise<LoadResult> {
  const wb = new ExcelJS.Workbook();
  const forExcelJs = await withoutChartDrawings(bytes);
  await wb.xlsx.load(forExcelJs.buffer.slice(forExcelJs.byteOffset, forExcelJs.byteOffset + forExcelJs.byteLength) as ArrayBuffer);
  const warnings = await inspectParts(bytes);
  const sheets = wb.worksheets.map(sheetFromWorksheet);
  if (!sheets.length) sheets.push(newSheet("Trang tính 1"));
  const names = readDefinedNames(wb);
  const model: WorkbookModel = { sheets, activeSheet: Math.max(0, sheets.findIndex((s) => s.state === "visible")), names, nameDisplay: readNameDisplay(wb), namesLoaded: Object.keys(names) };
  // Biểu đồ, liên kết ngoài, điều kiện lọc: đọc thẳng từ gói (ExcelJS bỏ qua).
  try {
    const { bySheet, externalLinks } = await readCharts(bytes);
    for (const s of sheets) {
      const ch = bySheet.get(s.name);
      if (ch?.length) s.charts = ch;
    }
    if (externalLinks.length) model.externalLinks = externalLinks;
    const all = [...bySheet.values()].flat();
    const wi = warnings.indexOf("chartsMayBeLost");
    if (wi >= 0 && all.length && all.every((c) => c.srcXml)) warnings.splice(wi, 1);
    if (all.some((c) => !c.source)) warnings.push("chartsReadOnly");
    const zip = await JSZip.loadAsync(bytes);
    const paths = await sheetPathsOf(zip);
    let cfXml = 0;
    for (const s of sheets) {
      const p = paths.get(s.name);
      if (!p) continue;
      if (s.autoFilter) {
        const fc = await readFilterColumns(zip, p);
        if (fc && Object.keys(fc).length) s.filterCols = fc;
      }
      const x = await zip.file(p)?.async("string");
      if (x && s.condFormats?.some((r) => r.kind === "dataBar" || r.kind === "iconSet" || r.scaleCfvo)) patchCfFromXml(s, x);
      if (x && s.condFormats?.length && /stopIfTrue="(1|true)"/.test(x)) {
        // ExcelJS không đọc stopIfTrue: lấy theo ưu tiên (duy nhất trong sheet).
        const stop = new Set([...x.matchAll(/<(?:x14:)?cfRule\b[^>]*>/g)].map((m) => m[0]).filter((t) => /\bstopIfTrue="(1|true)"/.test(t)).map((t) => Number(/\bpriority="(\d+)"/.exec(t)?.[1])));
        for (const r of s.condFormats) if (r.priority !== undefined && stop.has(r.priority)) r.stopIfTrue = true;
      }
      if (x) cfXml += (x.match(/<cfRule\b/g) ?? []).length + (x.match(/<x14:cfRule\b/g) ?? []).length;
    }
    const cfLoaded = sheets.reduce((n, s) => n + (s.condFormats?.length ?? 0), 0);
    const ci = warnings.indexOf("conditionalFormatsMayChange");
    if (ci >= 0 && cfXml <= cfLoaded) warnings.splice(ci, 1);
  } catch {
    /* gói lạ: vẫn mở được dữ liệu */
  }
  // PivotTable: ExcelJS bỏ qua → đọc thẳng từ gói; giữ nguyên văn khi ghi (sửa được nếu thuộc phạm vi hỗ trợ).
  try {
    const pv = await readPivots(bytes);
    let all = 0;
    for (const s of sheets) {
      const list = pv.get(s.name);
      if (list?.length) {
        s.pivots = list;
        all += list.length;
      }
    }
    // Chỉ số trường trong tệp là chỉ số cache: khớp lại theo tên tiêu đề nguồn hiện tại.
    for (const s of sheets) for (const p of s.pivots ?? []) alignPivotFieldsToHeaders(model, s, p);
    if (all) {
      const wi = warnings.indexOf("pivotsMayBeLost");
      if (wi >= 0) warnings.splice(wi, 1);
      if (sheets.some((s) => s.pivots?.some((p) => p.readOnly))) warnings.push("pivotsReadOnly");
    }
  } catch {
    /* giữ cảnh báo pivotsMayBeLost */
  }
  const view = (wb.views?.[0] as { activeTab?: number } | undefined)?.activeTab;
  if (typeof view === "number" && sheets[view]?.state === "visible") model.activeSheet = view;
  const rc = recalc(model);
  if (rc.stale) warnings.push("staleFormulas");
  if (rc.cycles.length) warnings.push("circularReferences");
  return { model, warnings, handle: { wb } };
}

function writeValue(cell: ExcelCell, m: CellModel) {
  if (m.f) {
    const result = m.t === "e" ? { error: m.v } : m.v instanceof Date ? m.v : m.v;
    cell.value = { formula: m.f, result } as ExcelJS.CellFormulaValue;
    return;
  }
  if (m.t === "e" && typeof m.v === "string") {
    cell.value = { error: m.v } as ExcelJS.CellErrorValue;
    return;
  }
  cell.value = m.v as ExcelJS.CellValue;
}

/**
 * ExcelJS dùng chung MỘT đối tượng style cho mọi ô cùng chỉ số kiểu (s="…") khi đọc tệp:
 * gán `cell.font`/`cell.numFmt`… là sửa đối tượng chung → lan sang mọi ô khác cùng kiểu.
 * Tách bản sao riêng cho ô trước khi sửa (các thuộc tính con luôn được gán mới, không sửa tại chỗ).
 */
function ownStyle(cell: ExcelCell): void {
  cell.style = { ...cell.style };
}

function writeStyle(cell: ExcelCell, st: CellStyle | undefined) {
  ownStyle(cell);
  const s = st ?? {};
  cell.font = {
    ...(cell.font ?? {}),
    bold: !!s.bold,
    italic: !!s.italic,
    underline: !!s.underline,
    size: s.fontSize ?? 11,
    name: s.font ?? cell.font?.name ?? "Calibri",
    color: s.color ? { argb: hexToArgb(s.color) } : cell.font?.color,
  };
  if (s.fill) cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: hexToArgb(s.fill) } };
  else if ((cell.fill as ExcelJS.FillPattern | undefined)?.pattern === "solid") cell.fill = { type: "pattern", pattern: "none" };
  cell.alignment = { ...(cell.alignment ?? {}), horizontal: s.align, vertical: s.valign, wrapText: !!s.wrap };
  if (s.border) {
    const b: Partial<ExcelJS.Borders> = {};
    for (const side of ["top", "bottom", "left", "right"] as const) if (s.border[side]) b[side] = { style: s.border[side] as ExcelJS.BorderStyle, color: { argb: "FF000000" } };
    cell.border = b as ExcelJS.Borders;
  } else if (cell.border && Object.keys(cell.border).length) cell.border = {} as ExcelJS.Borders;
}

/** Chữ ký giá trị để nhận ra ô chưa sửa. */
export function valueSig(m: Pick<CellModel, "v" | "t">): string {
  const v = m.v instanceof Date ? `D${m.v.getTime()}` : String(m.v);
  return `${m.t}:${v}`;
}
function sigOfExcel(cell: ExcelCell): string | null {
  const v = readValue(cell);
  return v && !v.f ? valueSig(v) : null;
}

function isMergeSlave(cell: ExcelCell): boolean {
  return cell.type === VT.Merge;
}

/** Ghi model vào workbook gốc (nếu có) rồi tuần tự hóa XLSX. */
export async function saveXlsx(model: WorkbookModel, handle?: XlsxHandle): Promise<Uint8Array> {
  const wb = handle?.wb ?? new ExcelJS.Workbook();
  if (!handle) {
    wb.creator = "TAKI Office Việt";
    wb.created = new Date();
  }
  wb.modified = new Date();
  const keepIds = new Set(model.sheets.map((s) => s.sourceId).filter((x): x is number => x !== undefined));
  // Xóa sheet người dùng đã xóa.
  for (const ws of [...wb.worksheets]) if (!keepIds.has(ws.id)) wb.removeWorksheet(ws.id);

  model.sheets.forEach((sheet, order) => {
    let ws = sheet.sourceId !== undefined ? wb.getWorksheet(sheet.sourceId) : undefined;
    if (!ws) {
      ws = wb.addWorksheet(`__taki_tmp_${order}_${Date.now()}`);
      sheet.sourceId = ws.id;
      const src = sheet.duplicateOf !== undefined ? wb.getWorksheet(sheet.duplicateOf) : undefined;
      if (src) {
        // Chép style ô từ sheet nguồn để bản sao giữ định dạng.
        src.eachRow({ includeEmpty: false }, (row, rn) => {
          row.eachCell({ includeEmpty: true }, (c, cn) => {
            ws!.getCell(rn, cn).style = JSON.parse(JSON.stringify(c.style ?? {}));
          });
          if (row.height) ws!.getRow(rn).height = row.height;
        });
      }
      sheet.duplicateOf = undefined;
    }
    ws.name = sheet.name;
    ws.state = sheet.state;
    (ws as unknown as { orderNo: number }).orderNo = order;
    // ExcelJS không dời vùng gộp khi splice → tách hết vùng gộp gốc trước, gộp lại theo model sau.
    if (sheet.ops.length > 0) {
      for (const m of sheet.sourceMerges ?? []) { try { ws.unMergeCells(m); } catch { /* đã tách */ } }
      sheet.sourceMerges = [];
    }
    // Phát lại chèn/xóa hàng cột để style ô chưa sửa đi theo dữ liệu.
    // Trang tính chưa có định nghĩa cột (sổ mới, trang thêm trong phiên, trang trống) có `_columns = null`:
    // ExcelJS.spliceColumns đọc `_columns.length` sau khi đã dời hàng → lỗi. Khởi tạo mảng rỗng trước.
    const wsCols = ws as unknown as { _columns: unknown[] | null };
    if (!wsCols._columns) wsCols._columns = [];
    for (const op of sheet.ops) {
      // Việc phát lại chỉ để style ô chưa sửa đi theo dữ liệu; giá trị lấy từ model ở dưới.
      // Một lần phát lại lỗi không được làm hỏng cả lần lưu (nếu không, mọi lần lưu sau cũng lỗi).
      try {
        if (op.kind === "rows") {
          if (op.delta > 0) ws.spliceRows(op.at + 1, 0, ...Array.from({ length: op.delta }, () => []));
          else ws.spliceRows(op.at + 1, -op.delta);
        } else if (op.delta > 0) ws.spliceColumns(op.at + 1, 0, ...Array.from({ length: op.delta }, () => []));
        else ws.spliceColumns(op.at + 1, -op.delta);
      } catch (e) {
        console.warn("[xlsx] bỏ qua phát lại chèn/xóa", op, (e as Error).message);
      }
    }
    sheet.ops = [];
    // Gộp/tách ô theo thay đổi trong phiên.
    const before = new Set(sheet.sourceMerges ?? []);
    const after = new Set(sheet.merges);
    for (const m of before) if (!after.has(m)) { try { ws.unMergeCells(m); } catch { /* đã tách */ } }
    for (const m of after) if (!before.has(m)) { try { ws.mergeCells(m); } catch { /* chồng lấn */ } }
    sheet.sourceMerges = [...sheet.merges];
    // Ô không còn trong model → xóa giá trị (giữ style).
    ws.eachRow({ includeEmpty: false }, (row, rn) => {
      row.eachCell({ includeEmpty: false }, (cell, cn) => {
        if (isMergeSlave(cell)) return;
        const m = sheet.cells.get(key(rn - 1, cn - 1));
        if (!m && cell.value !== null) cell.value = null;
      });
    });
    for (const [k, m] of sheet.cells) {
      const [r, c] = parseKey(k);
      const cell = ws.getCell(r + 1, c + 1);
      if (isMergeSlave(cell)) continue;
      // Ô không đổi so với tệp gốc: giữ nguyên giá trị gốc (siêu liên kết, rich text…).
      if (!(m.src !== undefined && !m.f && m.src === valueSig(m) && sigOfExcel(cell) === m.src)) writeValue(cell, m);
      const fmt = m.numFmt ?? (m.v instanceof Date ? "dd/mm/yyyy" : undefined);
      if (fmt && cell.numFmt !== fmt) {
        ownStyle(cell);
        cell.numFmt = fmt;
      } else if (!fmt && cell.numFmt && cell.numFmt !== "General" && m.t !== "d") {
        ownStyle(cell);
        cell.numFmt = "General";
      }
      if (m.styleChanged || !handle) {
        writeStyle(cell, m.style);
        m.styleChanged = false;
      }
    }
    if (sheet.colWidthsChanged || !handle) {
      for (const [ci, px] of Object.entries(sheet.colWidths)) ws.getColumn(Number(ci) + 1).width = Math.max(1, Math.round(((px - 5) / 7) * 100) / 100);
      sheet.colWidthsChanged = false;
    }
    if (sheet.cfChanged) {
      writeCondFormats(ws, sheet.condFormats ?? []);
      sheet.cfChanged = false;
    }
    if (sheet.dvChanged) {
      writeValidations(ws, sheet.validations ?? []);
      sheet.dvChanged = false;
    }
    if (sheet.autoFilterChanged) {
      const rg = sheet.autoFilter ? parseRangeA1(sheet.autoFilter.replace(/\$/g, "")) : null;
      (ws as unknown as { autoFilter: unknown }).autoFilter = sheet.autoFilter ?? null;
      // Hàng ẩn do lọc: ghi hidden đúng theo trạng thái lọc hiện tại trong vùng dữ liệu.
      const hidden = new Set(sheet.filterHidden ?? []);
      if (rg) for (let r = rg.r1 + 1; r <= Math.max(rg.r2, ...hidden); r++) {
        const row = ws.getRow(r + 1);
        const h = hidden.has(r);
        if (!!row.hidden !== h) row.hidden = h;
      }
    }
    ws.views = sheet.frozen.rows || sheet.frozen.cols
      ? [{ state: "frozen", xSplit: sheet.frozen.cols, ySplit: sheet.frozen.rows, topLeftCell: undefined, activeCell: undefined }]
      : [{ state: "normal" }];
  });
  if (model.namesChanged) {
    // Chỉ thay tên do ứng dụng quản lý (đơn vùng); tên hệ thống (_xlnm.*) và đa vùng giữ nguyên.
    const dn = wb.definedNames as unknown as { model: { name: string; ranges: string[] }[] };
    const managed = new Set([...(model.namesLoaded ?? []), ...Object.keys(model.names ?? {})]);
    const keep = (dn.model ?? []).filter((d) => !managed.has(d.name.toLowerCase()));
    const mine = Object.entries(model.names ?? {}).map(([k, ref]) => ({ name: model.nameDisplay?.[k] ?? k, ranges: [ref] }));
    dn.model = [...keep, ...mine];
    model.namesChanged = false;
    model.namesLoaded = Object.keys(model.names ?? {});
  }
  wb.views = [{ x: 0, y: 0, width: 20000, height: 12000, firstSheet: 0, activeTab: model.activeSheet, visibility: "visible" }];
  const buf = await wb.xlsx.writeBuffer();
  let out = new Uint8Array(buf as ArrayBuffer);
  out = await writeFilterColumns(out, model);
  out = await writeCfExtras(out, model);
  out = await injectCharts(out, model);
  out = await injectPivots(out, model);
  return out;
}

function xmlAttr(s: string): string {
  return s.replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[c]!);
}

/** Ghi điều kiện lọc (filterColumn) vào phần tử autoFilter mà ExcelJS tạo. */
async function writeFilterColumns(bytes: Uint8Array, model: WorkbookModel): Promise<Uint8Array> {
  const targets = model.sheets.filter((s) => s.autoFilter && s.filterCols && Object.keys(s.filterCols).length);
  if (!targets.length) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  const paths = await sheetPathsOf(zip);
  for (const s of targets) {
    const p = paths.get(s.name);
    const rg = parseRangeA1(s.autoFilter!.replace(/\$/g, ""));
    if (!p || !rg) continue;
    let xml = await zip.file(p)!.async("string");
    const cols = Object.entries(s.filterCols!)
      .map(([c, f]) => {
        const id = Number(c) - rg.c1;
        if (id < 0 || id > rg.c2 - rg.c1) return "";
        if (f.values) return `<filterColumn colId="${id}"><filters>${f.values.map((v) => `<filter val="${xmlAttr(v)}"/>`).join("")}</filters></filterColumn>`;
        if (f.contains) return `<filterColumn colId="${id}"><customFilters><customFilter operator="equal" val="*${xmlAttr(f.contains)}*"/></customFilters></filterColumn>`;
        return "";
      })
      .join("");
    if (!cols) continue;
    xml = xml.replace(/<autoFilter\b([^>]*?)\/>/, `<autoFilter$1>${cols}</autoFilter>`).replace(/<autoFilter\b([^>]*?)>(?:(?!<\/autoFilter>)[\s\S])*<\/autoFilter>/, (m, attrs: string) => (m.includes(cols) ? m : `<autoFilter${attrs}>${cols}</autoFilter>`));
    zip.file(p, xml);
  }
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

export interface WorkbookSummary {
  sheets: { name: string; state: string; rows: number; cols: number; formulas: number; sample: string[][] }[];
  warnings: string[];
}

/** Tóm tắt workbook cho CLI/MCP: tên sheet, kích thước dữ liệu, mẫu giá trị hiển thị. */
export async function readSummary(bytes: Uint8Array, sampleRows = 10): Promise<WorkbookSummary> {
  const { model, warnings } = await loadXlsx(bytes);
  return {
    warnings,
    sheets: model.sheets.map((s) => {
      const ext = usedExtent(s);
      const sample: string[][] = [];
      for (let r = 0; r < Math.min(ext.rows, sampleRows); r++) {
        const row: string[] = [];
        for (let c = 0; c < Math.min(ext.cols, 20); c++) row.push(formatValue(s.cells.get(key(r, c))));
        sample.push(row);
      }
      return { name: s.name, state: s.state, rows: ext.rows, cols: ext.cols, formulas: [...s.cells.values()].filter((c) => c.f).length, sample };
    }),
  };
}

export { DEFAULT_COL_PX };
