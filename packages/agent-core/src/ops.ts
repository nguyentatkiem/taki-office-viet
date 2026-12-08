import { promises as fsp } from "node:fs";
import path from "node:path";
import { baseName, formatFromName, listCapabilities, TakiError, type DocFormat, type TemplateRecord } from "@taki/core";
import { docxToMarkdown, docxToText, exportDocx, htmlToMarkdown, importDocx, inspectDocx } from "@taki/docx-engine";
import { bodyOf, markdownOutline, renderMarkdown, sanitizeHtml, wordCount } from "@taki/markup";
import { deletePages, extractPages, mergePdfs, pdfInfo, rotatePages, type PdfWarning } from "@taki/pdf-ops";
import { pptxSummary, pptxToText } from "@taki/pptx-engine";
import { csvToModel, loadXlsx, modelSheetToCsv, readSummary, saveXlsx } from "@taki/xlsx-gateway";
import { decodeText, type Delimiter } from "@taki/vn-tools";
import { sniff } from "@taki/zip-gate";
import { convertLegacy, FIDELITY, legacyKindFromName, TARGET_OF } from "@taki/legacy-import";
import { readBytes, writeAtomic } from "./io";
import type { PathScope } from "./scope";

export type Progress = (msg: string) => void;
const noop: Progress = () => undefined;

function requireSupported(s: Awaited<ReturnType<typeof sniff>>) {
  if (!s.format || s.status === "unsupported" || s.status === "needsConversion") throw new TakiError(s.status === "needsConversion" ? "FORMAT_UNSUPPORTED" : "INVALID_FILE", s.reasonKey);
  return s.format;
}

function text(bytes: Uint8Array) {
  return decodeText(bytes).text;
}

/** Thông tin cấu trúc tệp (không gửi toàn văn). */
export async function info(scope: PathScope, file: string) {
  const p = await scope.forRead(file);
  const bytes = await readBytes(p);
  const s = await sniff(bytes, baseName(p));
  const base = { name: baseName(p), size: bytes.byteLength, format: s.format, status: s.status, reason: s.reasonKey, warnings: s.warnings };
  if (!s.format || s.status !== "editable") return base;
  switch (s.format) {
    case "docx": {
      const i = await inspectDocx(bytes);
      const t = await docxToText(bytes);
      return { ...base, warnings: [...s.warnings, ...i.warnings], words: wordCount(t), page: i.page };
    }
    case "xlsx": {
      const sum = await readSummary(bytes, 3);
      return { ...base, warnings: [...s.warnings, ...sum.warnings], sheets: sum.sheets.map(({ name, state, rows, cols, formulas }) => ({ name, state, rows, cols, formulas })) };
    }
    case "pptx": {
      const sum = await pptxSummary(bytes);
      return { ...base, ...sum, warnings: [...s.warnings, ...sum.warnings] };
    }
    case "pdf": {
      const i = await pdfInfo(bytes);
      return { ...base, pageCount: i.pageCount, hasForm: i.hasForm, hasSignature: i.hasSignature, hasOutline: i.hasOutline, title: i.title };
    }
    case "md": {
      const src = text(bytes);
      return { ...base, words: wordCount(src), outline: markdownOutline(src).map((o) => ({ level: o.level, text: o.text })) };
    }
    case "html": {
      const src = text(bytes);
      return { ...base, words: wordCount(htmlToMarkdown(bodyOf(sanitizeHtml(src)))) };
    }
    case "csv":
    case "tsv": {
      const r = csvToModel(bytes, { hasHeader: true });
      return { ...base, delimiter: r.delimiter, encoding: r.encoding, rows: r.result.importedCount, rejected: r.result.rejectedRows.length, schema: r.schema };
    }
  }
}

/** Đọc nội dung dạng văn bản có cấu trúc, giới hạn độ dài. */
export async function read(scope: PathScope, file: string, opts: { maxChars?: number; sheet?: string } = {}) {
  const p = await scope.forRead(file);
  const bytes = await readBytes(p);
  const fmt = requireSupported(await sniff(bytes, baseName(p)));
  let content: string;
  let kind = "markdown";
  switch (fmt) {
    case "docx":
      content = await docxToMarkdown(bytes);
      break;
    case "xlsx": {
      const { model } = await loadXlsx(bytes);
      const sheet = opts.sheet ? model.sheets.find((s) => s.name === opts.sheet) : model.sheets.find((s) => s.state === "visible") ?? model.sheets[0];
      if (!sheet) throw new TakiError("NOT_FOUND", "sheet");
      content = new TextDecoder().decode(modelSheetToCsv(sheet, { values: "display", bom: false }).bytes);
      kind = `csv (sheet: ${sheet.name})`;
      break;
    }
    case "pptx":
      content = await pptxToText(bytes);
      kind = "text";
      break;
    case "pdf":
      throw new TakiError("FEATURE_UNAVAILABLE", "pdfTextExtraction");
    case "md":
      content = text(bytes);
      break;
    case "html":
      content = htmlToMarkdown(bodyOf(sanitizeHtml(text(bytes))));
      break;
    default:
      content = text(bytes);
      kind = fmt;
  }
  const max = opts.maxChars ?? 50000;
  return { name: baseName(p), format: fmt, kind, truncated: content.length > max, content: content.slice(0, max) };
}

const ROUTES: Record<string, DocFormat[]> = {
  docx: ["html", "md"],
  md: ["html", "docx"],
  html: ["docx", "md"],
  csv: ["xlsx"],
  tsv: ["xlsx"],
  xlsx: ["csv"],
};

export function conversionRoutes() {
  return ROUTES;
}

/** Bộ chạy chuyển đổi tệp cũ: mặc định trong tiến trình (test); CLI/MCP thay bằng worker có giới hạn heap/thời gian. */
let legacyRunner: (bytes: Uint8Array, name: string) => Promise<Awaited<ReturnType<typeof convertLegacy>>> = (b, n) => convertLegacy(b, n);
export function setLegacyRunner(fn: typeof legacyRunner): void {
  legacyRunner = fn;
}

/** Chuyển đổi luôn tạo tệp mới (Save As), không ghi đè tệp nguồn. */
export async function convert(scope: PathScope, input: string, output: string, opts: { overwrite?: boolean; sheet?: string; delimiter?: Delimiter; bom?: boolean } = {}, progress: Progress = noop) {
  const src = await scope.forRead(input);
  const outFmt = formatFromName(output);
  if (!outFmt) throw new TakiError("FORMAT_UNSUPPORTED", "output");
  const dst = await scope.forWrite(output, opts.overwrite);
  if (path.resolve(src) === path.resolve(dst)) throw new TakiError("FILE_EXISTS", "sameAsInput");
  const bytes = await readBytes(src);
  // Định dạng cũ/ODF/có macro → chỉ sang đúng định dạng OOXML tương ứng (bộ chuyển có sẵn, không cần LibreOffice).
  const legacy = legacyKindFromName(src);
  if (legacy) {
    if (TARGET_OF[legacy] !== outFmt) throw new TakiError("FORMAT_UNSUPPORTED", `${legacy}->${outFmt}`);
    progress(`Đang chuyển ${legacy.toUpperCase()} → ${outFmt.toUpperCase()}…`);
    const r = await legacyRunner(bytes, baseName(src));
    await writeAtomic(dst, r.bytes);
    return { output: dst, format: outFmt, bytes: r.bytes.byteLength, warnings: [`Chuyển được: ${FIDELITY[legacy]}`, ...r.notes] };
  }
  const inFmt = requireSupported(await sniff(bytes, baseName(src)));
  if (!ROUTES[inFmt]?.includes(outFmt)) throw new TakiError("FORMAT_UNSUPPORTED", `${inFmt}->${outFmt}`);
  progress(`Đang chuyển ${inFmt.toUpperCase()} → ${outFmt.toUpperCase()}…`);
  const warnings: string[] = [];
  let out: Uint8Array;
  const enc = (s: string) => new TextEncoder().encode(s);
  const doc = (title: string, body: string) => `<!doctype html>\n<html lang="vi">\n<head>\n<meta charset="utf-8">\n<title>${title}</title>\n</head>\n<body>\n${body}\n</body>\n</html>\n`;
  switch (`${inFmt}->${outFmt}`) {
    case "docx->html": {
      const r = await importDocx(bytes);
      warnings.push(...r.warnings);
      out = enc(doc(baseName(src), r.html));
      break;
    }
    case "docx->md":
      out = enc(await docxToMarkdown(bytes));
      warnings.push(...(await inspectDocx(bytes)).warnings);
      break;
    case "md->html":
      out = enc(doc(baseName(src), renderMarkdown(text(bytes))));
      break;
    case "md->docx":
      out = await exportDocx(renderMarkdown(text(bytes), { docxMath: true }));
      break;
    case "html->docx":
      out = await exportDocx(bodyOf(sanitizeHtml(text(bytes))));
      warnings.push("cssLayoutMayDiffer");
      break;
    case "html->md":
      out = enc(htmlToMarkdown(bodyOf(sanitizeHtml(text(bytes)))));
      break;
    case "csv->xlsx":
    case "tsv->xlsx": {
      const r = csvToModel(bytes, { hasHeader: true, rejectedSheet: true, delimiter: inFmt === "tsv" ? "\t" : opts.delimiter });
      if (r.result.rejectedRows.length) warnings.push(`rejectedRows:${r.result.rejectedRows.length}`);
      if (r.result.formulaWarnings.length) warnings.push(`formulaLikeCells:${r.result.formulaWarnings.length}`);
      out = await saveXlsx(r.model);
      break;
    }
    case "xlsx->csv": {
      const { model } = await loadXlsx(bytes);
      const sheet = opts.sheet ? model.sheets.find((s) => s.name === opts.sheet) : model.sheets.find((s) => s.state === "visible") ?? model.sheets[0];
      if (!sheet) throw new TakiError("NOT_FOUND", "sheet");
      const c = modelSheetToCsv(sheet, { delimiter: opts.delimiter ?? ",", bom: opts.bom ?? true });
      if (c.formulaCells) warnings.push(`formulasExportedAsValues:${c.formulaCells}`);
      if (c.injectionWarnings.length) warnings.push(`formulaLikeCells:${c.injectionWarnings.length}`);
      out = c.bytes;
      break;
    }
    default:
      throw new TakiError("FORMAT_UNSUPPORTED");
  }
  await writeAtomic(dst, out);
  return { output: dst, format: outFmt, bytes: out.byteLength, warnings };
}

function parsePages(spec: string, count: number): number[] {
  const out = new Set<number>();
  for (const part of spec.split(",").map((s) => s.trim()).filter(Boolean)) {
    const m = /^(\d+)(?:-(\d+))?$/.exec(part);
    if (!m) throw new TakiError("INVALID_FILE", `pages:${part}`);
    const a = Number(m[1]);
    const b = m[2] ? Number(m[2]) : a;
    for (let i = Math.min(a, b); i <= Math.max(a, b); i++) {
      if (i < 1 || i > count) throw new TakiError("INVALID_FILE", `pageOutOfRange:${i}`);
      out.add(i - 1);
    }
  }
  return [...out].sort((x, y) => x - y);
}

/** Thao tác trang PDF; luôn ghi ra tệp mới. */
export async function pdfPages(scope: PathScope, op: "rotate" | "delete" | "extract" | "merge", inputs: string[], output: string, opts: { pages?: string; degrees?: number; overwrite?: boolean } = {}) {
  const srcs = await Promise.all(inputs.map((i) => scope.forRead(i)));
  const dst = await scope.forWrite(output, opts.overwrite);
  if (srcs.some((s) => path.resolve(s) === path.resolve(dst))) throw new TakiError("FILE_EXISTS", "sameAsInput");
  const datas = await Promise.all(srcs.map(readBytes));
  let res: { bytes: Uint8Array; warnings: PdfWarning[] };
  if (op === "merge") res = await mergePdfs(datas);
  else {
    const i = await pdfInfo(datas[0]);
    const pages = parsePages(opts.pages ?? `1-${i.pageCount}`, i.pageCount);
    if (op === "rotate") res = await rotatePages(datas[0], pages, opts.degrees ?? 90);
    else if (op === "delete") res = await deletePages(datas[0], pages);
    else res = await extractPages(datas[0], pages);
  }
  await writeAtomic(dst, res.bytes);
  return { output: dst, pageCount: (await pdfInfo(res.bytes)).pageCount, warnings: res.warnings };
}

export async function listTemplates(dir: string): Promise<TemplateRecord[]> {
  try {
    const m = JSON.parse(await fsp.readFile(path.join(dir, "manifest.json"), "utf8")) as { templates: TemplateRecord[] };
    return m.templates.map(({ previewHtml: _p, ...rest }) => rest as TemplateRecord);
  } catch {
    return [];
  }
}

/** Tạo tài liệu từ mẫu: luôn là bản sao, mẫu gốc không đổi. */
export async function createFromTemplate(scope: PathScope, dir: string, id: string, output: string, opts: { overwrite?: boolean } = {}) {
  const t = (await listTemplates(dir)).find((x) => x.id === id);
  if (!t) throw new TakiError("NOT_FOUND", `template:${id}`);
  if (formatFromName(output) !== t.format) throw new TakiError("FORMAT_UNSUPPORTED", `expected .${t.format}`);
  const dst = await scope.forWrite(output, opts.overwrite);
  const bytes = await readBytes(path.join(dir, t.file));
  await writeAtomic(dst, bytes);
  return { output: dst, template: t.id, version: t.version };
}

export function capabilities() {
  return listCapabilities().map((c) => ({ id: c.id, editor: c.editor, priority: c.priority, state: c.state, label: c.label }));
}
