/**
 * Bộ ghi OOXML từ mô hình trung gian — dùng thư viện đã có trong dự án (docx, ExcelJS, pptxgenjs).
 * Mọi chữ đi qua cleanText; số không hữu hạn bị bỏ; vùng gộp/ô gộp bị kẹp trong giới hạn Excel/Word
 * và một ngân sách diện tích (chống tệp nguồn khai báo vùng gộp khổng lồ làm cạn bộ nhớ).
 */
import { AlignmentType, Document, ExternalHyperlink, HeadingLevel, ImageRun, LevelFormat, Packer, Paragraph, Tab, Table, TableCell, TableRow, TextRun, WidthType, type ParagraphChild } from "docx";
import ExcelJS from "exceljs";
import PptxGenJS from "pptxgenjs";
import type { Deck, Para, Run, Sheet, TextDoc, Workbook } from "./model";
import { cleanText, finite } from "./sanitize";
import { quoteSheet } from "./xls";

const HEADINGS = [HeadingLevel.HEADING_1, HeadingLevel.HEADING_2, HeadingLevel.HEADING_3, HeadingLevel.HEADING_4, HeadingLevel.HEADING_5, HeadingLevel.HEADING_6];
const ALIGN = { left: AlignmentType.LEFT, center: AlignmentType.CENTER, right: AlignmentType.RIGHT, justify: AlignmentType.JUSTIFIED } as const;

/** Giới hạn Excel. */
const XL_ROWS = 1_048_576;
const XL_COLS = 16_384;
/** Tổng diện tích (số ô) của mọi vùng gộp trong một sổ — ExcelJS cấp phát từng ô trong vùng gộp. */
const MERGE_AREA_BUDGET = 250_000;
const MAX_MERGES = 100_000;
/** Word: tối đa 63 cột. */
const WORD_MAX_COLS = 63;

const hexColor = (c: string | undefined) => (c && /^[0-9A-F]{6}$/i.test(c) ? c : undefined);

function textRuns(r: Run): TextRun[] {
  const lines = cleanText(r.text).replace(/\r\n?/g, "\n").split("\n");
  return lines.map((line, i) => {
    const parts: (string | Tab)[] = [];
    line.split("\t").forEach((seg, j) => {
      if (j > 0) parts.push(new Tab());
      if (seg) parts.push(seg);
    });
    const size = finite(r.sizePt);
    return new TextRun({
      children: parts,
      break: i > 0 ? 1 : undefined,
      bold: r.bold,
      italics: r.italic,
      underline: r.underline ? {} : undefined,
      strike: r.strike,
      color: hexColor(r.color),
      size: size && size > 0 && size < 1639 ? Math.round(size * 2) : undefined,
      font: r.font ? cleanText(r.font).slice(0, 31) || undefined : undefined,
    });
  });
}

function paragraph(p: Para): Paragraph {
  const children: ParagraphChild[] = [];
  for (const r of p.runs) {
    if ("image" in r) {
      const w = finite(r.widthPx) ?? 200;
      const h = finite(r.heightPx) ?? 150;
      children.push(new ImageRun({ type: r.ext, data: r.image, transformation: { width: Math.max(1, Math.min(w, 1600)), height: Math.max(1, Math.min(h, 2400)) } } as ConstructorParameters<typeof ImageRun>[0]));
      continue;
    }
    if (!r.text) continue;
    const link = r.link && /^(https?:|mailto:)/i.test(r.link) ? cleanText(r.link) : undefined;
    if (link) children.push(new ExternalHyperlink({ link, children: textRuns({ ...r, underline: true, color: r.color ?? "1155CC" }) }));
    else children.push(...textRuns(r));
  }
  return new Paragraph({
    children,
    heading: p.heading ? HEADINGS[Math.min(Math.max(p.heading, 1), 6) - 1] : undefined,
    alignment: p.align ? ALIGN[p.align] : undefined,
    numbering: p.list ? { reference: p.list.ordered ? "taki-num" : "taki-bullet", level: Math.min(Math.max(p.list.level, 0), 8) } : undefined,
  });
}

/** Kẹp colSpan/rowSpan vào kích thước bảng thật (ô gộp khổng lồ làm Word/trình biên tập treo). */
function clampTable(rows: Extract<TextDoc["blocks"][number], { type: "table" }>["rows"], declaredCols?: number) {
  // Số cột thật: số cột khai báo, hoặc số ô nhiều nhất trong một hàng (ô gộp không tự tạo thêm cột).
  const width = Math.min(WORD_MAX_COLS, Math.max(1, Math.floor(finite(declaredCols) ?? 0) || Math.max(1, ...rows.map((r) => r.cells.length))));
  return rows.map((r, ri) => {
    let used = 0;
    const cells = [];
    for (const c of r.cells) {
      if (used >= width) break;
      const colSpan = Math.min(Math.max(1, Math.floor(finite(c.colSpan) ?? 1)), width - used);
      const rowSpan = Math.min(Math.max(1, Math.floor(finite(c.rowSpan) ?? 1)), rows.length - ri);
      used += colSpan;
      cells.push({ ...c, colSpan, rowSpan });
    }
    return { cells };
  });
}

export async function writeDocx(doc: TextDoc, title?: string): Promise<Uint8Array> {
  const children: (Paragraph | Table)[] = [];
  for (const b of doc.blocks) {
    if (b.type === "p") children.push(paragraph(b));
    else if (b.rows.length) {
      const rows = clampTable(b.rows, b.cols).filter((r) => r.cells.length);
      if (!rows.length) continue;
      const width = Math.max(...rows.map((r) => r.cells.reduce((n, c) => n + c.colSpan, 0)));
      children.push(
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          columnWidths: Array.from({ length: width }, () => Math.floor(9000 / width)),
          rows: rows.map(
            (r) =>
              new TableRow({
                children: r.cells.map(
                  (c) =>
                    new TableCell({
                      children: c.blocks.length ? c.blocks.map(paragraph) : [new Paragraph("")],
                      columnSpan: c.colSpan > 1 ? c.colSpan : undefined,
                      rowSpan: c.rowSpan > 1 ? c.rowSpan : undefined,
                    }),
                ),
              }),
          ),
        }),
      );
      children.push(new Paragraph(""));
    }
  }
  const levels = (ordered: boolean) =>
    Array.from({ length: 9 }, (_, level) => ({
      level,
      format: ordered ? LevelFormat.DECIMAL : LevelFormat.BULLET,
      text: ordered ? `%${level + 1}.` : ["•", "◦", "▪"][level % 3],
      alignment: AlignmentType.LEFT,
      style: { paragraph: { indent: { left: 720 * (level + 1), hanging: 360 } } },
    }));
  const d = new Document({
    title: title ? cleanText(title) : undefined,
    creator: "TAKI Office Việt",
    numbering: { config: [{ reference: "taki-bullet", levels: levels(false) }, { reference: "taki-num", levels: levels(true) }] },
    sections: [{ children: children.length ? children : [new Paragraph("")] }],
  });
  return new Uint8Array(await Packer.toBuffer(d));
}

export function safeSheetName(name: string, used: Set<string>): string {
  const base = cleanText(name).replace(/[[\]:*?/\\]/g, "_").replace(/^'+|'+$/g, "").slice(0, 31).trim() || "Sheet";
  let n = base;
  for (let i = 2; used.has(n.toLowerCase()); i++) n = `${base.slice(0, 31 - String(i).length - 1)}_${i}`;
  used.add(n.toLowerCase());
  return n;
}

/** Đổi tên sheet trong công thức (ngoài chuỗi) theo bảng tên cũ → tên mới. null nếu gặp tên không chắc chắn. */
export function renameSheetRefs(f: string, map: Map<string, string>): string | null {
  let out = "";
  let i = 0;
  const lower = new Map([...map].map(([k, v]) => [k.toLowerCase(), v]));
  while (i < f.length) {
    const ch = f[i];
    if (ch === '"') {
      let j = i + 1;
      while (j < f.length && !(f[j] === '"' && f[j + 1] !== '"')) j += f[j] === '"' ? 2 : 1;
      out += f.slice(i, j + 1);
      i = j + 1;
      continue;
    }
    if (ch === "'") {
      let j = i + 1;
      let name = "";
      while (j < f.length) {
        if (f[j] === "'" && f[j + 1] === "'") {
          name += "'";
          j += 2;
        } else if (f[j] === "'") break;
        else name += f[j++];
      }
      if (f[j + 1] !== "!") return null;
      const nn = lower.get(name.toLowerCase());
      out += nn !== undefined ? quoteSheet(nn) : f.slice(i, j + 1);
      i = j + 1;
      continue;
    }
    const m = /^[A-Za-z_À-￿][\w.À-￿]*!/.exec(f.slice(i));
    if (m && (i === 0 || /[^\w.À-￿]/.test(f[i - 1]))) {
      const name = m[0].slice(0, -1);
      const nn = lower.get(name.toLowerCase());
      out += (nn !== undefined ? quoteSheet(nn) : name) + "!";
      i += m[0].length;
      continue;
    }
    out += ch;
    i++;
  }
  return out;
}

/** Vùng gộp trong giới hạn Excel, bỏ vùng ngược/1 ô, trong ngân sách diện tích. */
export function normalizeMerges(merges: Sheet["merges"], budget: { area: number; count: number }): { kept: Sheet["merges"]; dropped: number } {
  const kept: Sheet["merges"] = [];
  let dropped = 0;
  for (const m of merges) {
    const r1 = Math.max(0, Math.floor(finite(m.r1) ?? -1));
    const c1 = Math.max(0, Math.floor(finite(m.c1) ?? -1));
    const r2 = Math.min(XL_ROWS - 1, Math.floor(finite(m.r2) ?? -1));
    const c2 = Math.min(XL_COLS - 1, Math.floor(finite(m.c2) ?? -1));
    if (!(r2 >= r1 && c2 >= c1) || (r1 === r2 && c1 === c2)) {
      dropped++;
      continue;
    }
    const area = (r2 - r1 + 1) * (c2 - c1 + 1);
    if (budget.count >= MAX_MERGES || budget.area + area > MERGE_AREA_BUDGET) {
      dropped++;
      continue;
    }
    budget.area += area;
    budget.count++;
    kept.push({ r1, c1, r2, c2 });
  }
  return { kept, dropped };
}

export async function writeXlsx(wb: Workbook, notes: string[] = []): Promise<Uint8Array> {
  const out = new ExcelJS.Workbook();
  out.creator = "TAKI Office Việt";
  if (wb.date1904) out.properties.date1904 = true;
  const used = new Set<string>();
  const sheets: Sheet[] = wb.sheets.length ? wb.sheets : [{ name: "Sheet1", cells: new Map(), merges: [], colWidths: new Map() }];
  // Tên sheet hợp lệ cho Excel; công thức tham chiếu tên cũ được viết lại.
  const names = sheets.map((s) => safeSheetName(s.name, used));
  const renames = new Map<string, string>();
  sheets.forEach((s, i) => {
    if (s.name !== names[i]) renames.set(s.name, names[i]);
  });
  const allHidden = sheets.every((s) => s.hidden);
  const budget = { area: 0, count: 0 };
  let droppedMerges = 0;
  let droppedFormulas = 0;
  sheets.forEach((s, i) => {
    const ws = out.addWorksheet(names[i], { state: s.hidden && !(allHidden && i === 0) ? "hidden" : "visible" });
    for (const [c, w] of s.colWidths) {
      const ww = finite(w);
      if (ww && ww > 0 && c >= 0 && c < XL_COLS) ws.getColumn(c + 1).width = Math.min(255, Math.max(1, ww));
    }
    for (const [key, cell] of s.cells) {
      const [r, c] = key.split(",").map(Number);
      if (!(r >= 0 && r < XL_ROWS && c >= 0 && c < XL_COLS)) continue;
      const target = ws.getCell(r + 1, c + 1);
      const v = typeof cell.v === "number" ? finite(cell.v) : typeof cell.v === "string" ? cleanText(cell.v) : cell.v;
      const errVal = cell.error && typeof v === "string" ? { error: v as ExcelJS.CellErrorValue["error"] } : null;
      let f = cell.f ? cleanText(cell.f) : undefined;
      if (f && renames.size) {
        const r2 = renameSheetRefs(f, renames);
        if (r2 === null) {
          f = undefined;
          droppedFormulas++;
        } else f = r2;
      }
      if (f) target.value = { formula: f, result: (errVal ?? v ?? undefined) as ExcelJS.CellFormulaValue["result"] };
      else if (errVal) target.value = errVal;
      else if (v !== null && v !== "") target.value = v as ExcelJS.CellValue;
      if (cell.numFmt) target.numFmt = cleanText(cell.numFmt).slice(0, 255);
      if (cell.bold || cell.italic) target.font = { bold: cell.bold, italic: cell.italic };
    }
    const { kept, dropped } = normalizeMerges(s.merges, budget);
    droppedMerges += dropped;
    for (const m of kept) {
      try {
        ws.mergeCells(m.r1 + 1, m.c1 + 1, m.r2 + 1, m.c2 + 1);
      } catch {
        droppedMerges++; // vùng gộp chồng nhau trong tệp nguồn: bỏ vùng sau
      }
    }
  });
  if (droppedMerges) notes.push(`${droppedMerges} vùng gộp ô không hợp lệ, chồng nhau hoặc quá lớn đã bị bỏ.`);
  if (droppedFormulas) notes.push(`${droppedFormulas} công thức tham chiếu sheet bị đổi tên không viết lại được — chỉ giữ giá trị.`);
  if (renames.size) notes.push(`${renames.size} tên sheet không hợp lệ trong Excel (quá 31 ký tự, ký tự cấm hoặc trùng) đã được đổi.`);
  if (allHidden && sheets.length) notes.push("Mọi sheet trong tệp nguồn đều ẩn — sheet đầu tiên được hiện ra.");
  return new Uint8Array(await out.xlsx.writeBuffer());
}

const b64 = (u: Uint8Array) => Buffer.from(u).toString("base64");
const MIME = { png: "image/png", jpg: "image/jpeg", gif: "image/gif", svg: "image/svg+xml" } as const;

export async function writePptx(deck: Deck, title?: string): Promise<Uint8Array> {
  const Ctor = ((PptxGenJS as unknown as { default?: typeof PptxGenJS }).default ?? PptxGenJS) as typeof PptxGenJS;
  const p = new Ctor();
  const w = Math.min(Math.max(finite(deck.widthIn) ?? 10, 1), 56);
  const h = Math.min(Math.max(finite(deck.heightIn) ?? 7.5, 1), 56);
  p.defineLayout({ name: "TAKI", width: w, height: h });
  p.layout = "TAKI";
  p.author = "TAKI Office Việt";
  if (title) p.title = cleanText(title);
  const num = (x: number, lo: number, hi: number, d: number) => Math.max(lo, Math.min(finite(x) ?? d, hi));
  for (const sl of deck.slides.length ? deck.slides : [{ boxes: [] }]) {
    const slide = p.addSlide();
    for (const b of sl.boxes) {
      const box = { x: num(b.x, 0, w, 0), y: num(b.y, 0, h, 0), w: num(b.w, 0.2, w, w / 2), h: num(b.h, 0.2, h, 1) };
      if (b.kind === "image" && b.image) {
        slide.addImage({ data: `${MIME[b.image.ext]};base64,${b64(b.image.data)}`, ...box });
        continue;
      }
      const paras = b.paragraphs ?? [];
      if (!paras.length) continue;
      const isTitle = b.kind === "title";
      slide.addText(
        paras.map((q) => ({
          text: cleanText(q.text),
          options: {
            breakLine: true,
            bullet: q.bullet ? true : undefined,
            indentLevel: q.bullet ? Math.min(Math.max(Math.floor(finite(q.level) ?? 0), 0), 8) : undefined,
            bold: isTitle || q.bold || undefined,
            fontSize: num(q.sizePt ?? (isTitle ? 28 : 18), 1, 400, 18),
          },
        })),
        { ...box, valign: "top", fontFace: "Arial", color: "1F2937" },
      );
    }
    if (sl.notes) slide.addNotes(cleanText(sl.notes));
  }
  const out = (await p.write({ outputType: "uint8array" })) as Uint8Array | ArrayBuffer;
  return out instanceof Uint8Array ? out : new Uint8Array(out);
}
