/**
 * Nhập tệp định dạng cũ (DOC/XLS/PPT 97–2003), OpenDocument (ODT/ODS/ODP) và Office có macro (DOCM/XLSM/PPTM)
 * thành BẢN SAO OOXML chưa đặt tên. Không bao giờ ghi vào tệp gốc; không thực thi macro.
 * Chạy ở tiến trình Main/worker hoặc CLI (không chạy trong renderer).
 */
import { TakiError } from "@taki/core";
import { isZip, openZipSafely, sniff, verifyZipInflation } from "@taki/zip-gate";
import { assertWellFormed } from "./sanitize";
import { Cfb, CfbError, isCfb } from "./cfb";
import { DocError, readDoc, type DocBlock, type DocHeaderSet, type DocPara } from "./doc";
import type { Para, SlideBox, TextDoc } from "./model";
import { openOdf, readOdp, readOds, readOdt } from "./odf";
import { writeDocx, writePptx, writeXlsx } from "./ooxml";
import { readPpt } from "./ppt";
import type { PptShape } from "./pptdraw";
import { readXls, XlsError } from "./xls";
import { decryptDoc, decryptPpt, decryptXls, pptIsEncrypted } from "./decrypt";

export { convertOfFormula } from "./odf";
export { Cfb, isCfb } from "./cfb";

export type LegacyKind = "doc" | "xls" | "ppt" | "odt" | "ods" | "odp" | "docm" | "xlsm" | "pptm" | "rtf";
export type TargetFormat = "docx" | "xlsx" | "pptx";

/** Đuôi tệp được nhập (để chọn tệp, Open With, phân loại). */
export const LEGACY_IMPORT_EXTENSIONS = [".doc", ".dot", ".xls", ".xlt", ".ppt", ".pot", ".pps", ".odt", ".ott", ".ods", ".ots", ".odp", ".otp", ".docm", ".dotm", ".xlsm", ".xltm", ".pptm", ".potm", ".rtf"];

export const TARGET_OF: Record<LegacyKind, TargetFormat> = { doc: "docx", rtf: "docx", odt: "docx", docm: "docx", xls: "xlsx", ods: "xlsx", xlsm: "xlsx", ppt: "pptx", odp: "pptx", pptm: "pptx" };

/** Mức độ chuyển đổi của bộ chuyển có sẵn (hiển thị cho người dùng). */
export const FIDELITY: Record<LegacyKind, string> = {
  odt: "Chữ, tiêu đề, định dạng ký tự, căn lề, danh sách, bảng (có ô gộp), ảnh, liên kết.",
  ods: "Giá trị, công thức, định dạng số/ngày, ô gộp, độ rộng cột, chữ đậm/nghiêng, nhiều sheet.",
  odp: "Hộp chữ (vị trí, danh sách), ảnh, ghi chú người thuyết trình, cỡ slide.",
  doc: "Chữ, định dạng ký tự (đậm, nghiêng, gạch chân, cỡ, phông, màu), căn lề/thụt lề/giãn dòng, kiểu tiêu đề, danh sách, bảng (độ rộng cột, ô gộp ngang, màu nền ô), ảnh PNG/JPEG/BMP/EMF/WMF, phần (khổ giấy, hướng, lề), đầu/chân trang, chú thích cuối trang/cuối tài liệu (kể cả ảnh), ảnh nổi, hộp chữ, hình khối đơn giản, nhận xét — không giữ hình trong đầu/chân trang, hình tự do.",
  xls: "Giá trị, công thức thông dụng, định dạng số/ngày, ô gộp, độ rộng cột, chữ đậm/nghiêng, nhiều sheet.",
  ppt: "Giữ chữ có định dạng, vị trí khung, lề chữ, xoay/lật, ảnh PNG/JPEG/BMP/EMF/WMF, hình dựng sẵn, hình tự do và hình theo công thức, bảng, biểu đồ (dạng ảnh), hình trên slide cái, ngày/số trang/chân trang, màu nền — không giữ hiệu ứng, chuyển cảnh, biểu đồ sửa được.",
  docm: "Giữ nguyên tài liệu, chỉ gỡ macro.",
  xlsm: "Giữ nguyên bảng tính, chỉ gỡ macro.",
  pptm: "Giữ nguyên bản trình chiếu, chỉ gỡ macro.",
  rtf: "Chưa có bộ chuyển có sẵn — cần LibreOffice.",
};

export interface Inspection {
  kind: LegacyKind | null;
  encrypted: boolean;
  macros: boolean;
  /** Khóa lý do (i18n) khi không chuyển được. */
  problem?: string;
  /** Tệp thực chất là OOXML hợp lệ bị đổi đuôi (ví dụ DOCX đặt tên .doc) → mở thẳng. */
  ooxml?: TargetFormat;
  /** Mã hóa RC4 của Office 97–2003 (DOC/XLS/PPT) — bộ chuyển có sẵn giải mã được khi có mật khẩu. */
  rc4?: boolean;
}

export interface ConversionResult {
  kind: LegacyKind;
  format: TargetFormat;
  bytes: Uint8Array;
  /** Ghi chú cho người dùng: phần không chuyển được, macro đã gỡ… (tiếng Việt). */
  notes: string[];
  /** Phông chữ khai báo trong tệp nguồn (để kiểm phông thiếu ở giao diện). */
  fonts: string[];
  /** Phông cũ TCVN3/VNI phát hiện được → nên chuyển mã bằng Công cụ tiếng Việt. */
  legacyVnFonts: string[];
  engine: "builtin";
  /** Tệp nguồn có mật khẩu và đã được giải mã (bản sao không có mật khẩu). */
  decrypted?: boolean;
  /** Giải mã bằng mật khẩu người dùng nhập (không phải mật khẩu mặc định "chống sửa"). */
  passwordUsed?: boolean;
}

const EXT_KIND: [RegExp, LegacyKind][] = [
  [/\.(doc|dot)$/i, "doc"],
  [/\.(xls|xlt)$/i, "xls"],
  [/\.(ppt|pot|pps)$/i, "ppt"],
  [/\.(odt|ott)$/i, "odt"],
  [/\.(ods|ots)$/i, "ods"],
  [/\.(odp|otp)$/i, "odp"],
  [/\.(docm|dotm)$/i, "docm"],
  [/\.(xlsm|xltm)$/i, "xlsm"],
  [/\.(pptm|potm)$/i, "pptm"],
  [/\.rtf$/i, "rtf"],
];

export function legacyKindFromName(name: string): LegacyKind | null {
  for (const [re, k] of EXT_KIND) if (re.test(name)) return k;
  return null;
}

const looksHtml = (b: Uint8Array) => /^\s*(<!doctype html|<html|<\?xml[^>]*\?>\s*<html)/i.test(new TextDecoder("latin1").decode(b.subarray(0, 512)).replace(/^\ufeff|^\xef\xbb\xbf/, ""));
const isRtf = (b: Uint8Array) => b.length > 5 && b[0] === 0x7b && b[1] === 0x5c && b[2] === 0x72 && b[3] === 0x74 && b[4] === 0x66;

/** Phát hiện loại thực theo nội dung (đuôi tệp chỉ là gợi ý); nhanh, không chuyển đổi. */
export async function inspectLegacy(bytes: Uint8Array, name: string): Promise<Inspection> {
  const byExt = legacyKindFromName(name);
  try {
    if (isRtf(bytes)) return { kind: "rtf", encrypted: false, macros: false, problem: "legacy.rtf" };
    if (looksHtml(bytes)) return { kind: byExt, encrypted: false, macros: false, problem: "legacy.htmlDoc" };
    if (isCfb(bytes)) {
      const cfb = new Cfb(bytes);
      if (cfb.has("EncryptionInfo") || cfb.has("EncryptedPackage")) return { kind: byExt, encrypted: true, macros: false, problem: "legacy.encrypted" };
      if (cfb.find("WordDocument")) {
        const wd = cfb.read("WordDocument")!;
        const wdv = new DataView(wd.buffer, wd.byteOffset, wd.byteLength);
        if (wd.length < 0x0c) return { kind: "doc", encrypted: false, macros: false, problem: "legacy.corrupt" };
        const ident = wdv.getUint16(0, true);
        if (ident === 0xa5dc || (ident === 0xa5ec && wdv.getUint16(2, true) < 0x00c1)) return { kind: "doc", encrypted: false, macros: false, problem: "legacy.word95" };
        const enc = (wdv.getUint16(0x0a, true) & 0x0100) !== 0;
        return { kind: "doc", encrypted: enc, macros: cfb.has("Macros"), problem: enc ? "legacy.encrypted" : undefined, rc4: enc };
      }
      if (cfb.find("Workbook")) {
        const ws = cfb.read("Workbook")!;
        // FILEPASS (0x002F) nằm ngay sau BOF trong luồng toàn cục.
        let enc = false;
        const dv = new DataView(ws.buffer, ws.byteOffset, ws.byteLength);
        for (let p = 0, i = 0; p + 4 <= ws.length && i < 64; i++) {
          const t = dv.getUint16(p, true);
          if (t === 0x002f) enc = true;
          if (t === 0x0085 || t === 0x000a) break;
          p += 4 + dv.getUint16(p + 2, true);
        }
        // FILEPASS: mật khẩu mở thật, hoặc chỉ "bảo vệ chống sửa" (mật khẩu mặc định VelvetSweatshop — giải mã tự động).
        return { kind: "xls", encrypted: enc, macros: cfb.has("_VBA_PROJECT_CUR"), problem: enc ? "legacy.xlsEncrypted" : undefined, rc4: enc };
      }
      if (cfb.find("Book")) return { kind: "xls", encrypted: false, macros: false, problem: "legacy.biff5" };
      if (cfb.find("PowerPoint Document")) {
        const enc = pptIsEncrypted(cfb);
        return { kind: "ppt", encrypted: enc, macros: false, problem: enc ? "legacy.encrypted" : undefined, rc4: enc };
      }
      return { kind: byExt, encrypted: false, macros: false, problem: "legacy.unknownOle" };
    }
    if (isZip(bytes)) {
      if (byExt === "docm" || byExt === "xlsm" || byExt === "pptm") return { kind: byExt, encrypted: false, macros: true };
      // OOXML bị đổi đuôi (ví dụ báo cáo.doc thực ra là DOCX).
      const z = await openZipSafely(bytes);
      if (z.file("[Content_Types].xml")) {
        const fmt: TargetFormat | null = z.file("word/document.xml") ? "docx" : z.file("xl/workbook.xml") ? "xlsx" : z.file("ppt/presentation.xml") ? "pptx" : null;
        if (fmt && (await sniff(bytes, `x.${fmt}`)).status === "editable") return { kind: byExt, encrypted: false, macros: false, ooxml: fmt };
      }
      // Phân loại nhẹ: chỉ đọc mimetype + manifest, không giải nén toàn bộ gói.
      const pkg = await openOdf(bytes, { light: true });
      return { kind: pkg.kind, encrypted: pkg.encrypted, macros: pkg.macros, problem: pkg.encrypted ? "legacy.encrypted" : undefined };
    }
  } catch {
    return { kind: byExt, encrypted: false, macros: false, problem: "legacy.corrupt" };
  }
  return { kind: byExt, encrypted: false, macros: false, problem: "legacy.corrupt" };
}

const VN_LEGACY_FONT = /^(\.vn|vn[ -]?|vni[- ]|\.vni)/i;
const IGNORE_FONT = /^(\+|symbol$|wingdings|webdings|marlett|opensymbol|ms mincho|ms gothic|simsun|wenquanyi|droid sans fallback|noto (sans|serif) cjk)/i;

function cleanFonts(list: string[]): string[] {
  return [...new Set(list.map((f) => f.trim()).filter((f) => f && f.length < 64 && !IGNORE_FONT.test(f)))];
}

function docToTextDoc(r: ReturnType<typeof readDoc>): TextDoc {
  const p = (d: DocPara): Para => {
    const { text: _text, ...rest } = d;
    void _text;
    return rest;
  };
  const conv = (blocks: DocBlock[]): TextDoc["blocks"] =>
    blocks.map((b) =>
      b.type === "p"
        ? p(b)
        : {
            type: "table" as const,
            ...(b.colWidthsTw ? { colWidthsTw: b.colWidthsTw } : {}),
            rows: b.rows.map((row, ri) => ({ cells: row.map((c, ci) => ({ blocks: c.map(p), ...((b.spans?.[ri]?.[ci] ?? 1) > 1 ? { colSpan: b.spans![ri][ci] } : {}), ...(b.shades?.[ri]?.[ci] ? { shade: b.shades[ri][ci] } : {}) })) })),
          },
    );
  const hs = (h: DocHeaderSet) => ({ ...(h.default ? { default: conv(h.default) } : {}), ...(h.first ? { first: conv(h.first) } : {}), ...(h.even ? { even: conv(h.even) } : {}) });
  let from = 0;
  const sections = r.sections.map((s) => {
    const blocks = conv(r.blocks.slice(from, s.blockEnd));
    from = Math.max(from, s.blockEnd);
    return { blocks, page: s.page, titlePage: s.titlePage, start: s.start, headers: hs(s.headers), footers: hs(s.footers) };
  });
  if (sections.length && from < r.blocks.length) for (const b of conv(r.blocks.slice(from))) sections[sections.length - 1].blocks.push(b);
  const notes = (m: Map<number, DocPara[]>) => new Map([...m].map(([id, ps]) => [id, ps.map(p)]));
  return {
    blocks: sections.length ? [] : conv(r.blocks),
    ...(sections.length ? { sections } : {}),
    ...(r.evenAndOdd ? { evenAndOdd: true } : {}),
    ...(r.footnotes.size ? { footnotes: notes(r.footnotes) } : {}),
    ...(r.endnotes.size ? { endnotes: notes(r.endnotes) } : {}),
    ...(r.comments.size ? { comments: new Map([...r.comments].map(([id, c]) => [id, { ...c, paras: c.paras.map(p) }])) } : {}),
  };
}

/** Kiểu nội dung phần chính sau khi gỡ macro (mẫu .dotm/.xltm/.potm cũng thành tài liệu thường). */
const MAIN_CT: Record<"docm" | "xlsm" | "pptm", [RegExp, string]> = {
  docm: [/application\/vnd\.ms-word\.[A-Za-z.]*macroEnabled[A-Za-z.]*\.main\+xml/g, "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"],
  xlsm: [/application\/vnd\.ms-excel\.[A-Za-z.]*macroEnabled[A-Za-z.]*\.main\+xml/g, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"],
  pptm: [/application\/vnd\.ms-powerpoint\.[A-Za-z.]*macroEnabled[A-Za-z.]*\.main\+xml/g, "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"],
};
/** Phần có thể chạy mã/gọi macro: VBA, chữ ký VBA, ribbon tùy biến (customUI), phím tắt/thanh công cụ gắn macro. */
const ACTIVE_PART = /(^|\/)(vbaProject\.bin|vbaData\.xml|vbaProjectSignature[^/]*\.bin|customizations\.xml|attachedToolbars\.bin)$|^customUI\//i;
const ACTIVE_REL = /\/(vbaProject|wordVbaData|vbaProjectSignature|vbaProjectSignatureAgile|vbaProjectSignatureV3|keyMapCustomizations|attachedToolbars|ui\/extensibility|ui\/userCustomization)$/i;

/** Gỡ macro VBA và phần liên quan khỏi DOCM/XLSM/PPTM (và mẫu) → DOCX/XLSX/PPTX; gỡ liên kết mẫu bên ngoài. */
async function stripMacros(bytes: Uint8Array, kind: "docm" | "xlsm" | "pptm", notes: string[]): Promise<Uint8Array> {
  const zip = await openZipSafely(bytes);
  await verifyZipInflation(zip);
  if (Object.keys(zip.files).some((n) => /^xl\/macrosheets\//i.test(n))) throw new TakiError("FORMAT_UNSUPPORTED", "legacy.xlm");
  const ctFile = zip.file("[Content_Types].xml");
  if (!ctFile) throw new TakiError("INVALID_FILE", "legacy.corrupt");
  let ct = await ctFile.async("string");
  const [re, to] = MAIN_CT[kind];
  ct = ct.replace(re, to).replace(/application\/vnd\.openxmlformats-officedocument\.(wordprocessingml|spreadsheetml|presentationml)\.template\.main\+xml/g, to);
  // Phần bị gỡ.
  const removed = Object.keys(zip.files).filter((n) => !zip.files[n].dir && ACTIVE_PART.test(n));
  for (const n of removed) zip.remove(n);
  for (const n of Object.keys(zip.files)) if (zip.files[n]?.dir && /^customUI\//i.test(n)) zip.remove(n);
  // rels của chính phần đã gỡ (ví dụ word/_rels/vbaProject.bin.rels).
  for (const n of removed) {
    const i = n.lastIndexOf("/");
    const relsOf = `${n.slice(0, i + 1)}_rels/${n.slice(i + 1)}.rels`;
    if (zip.file(relsOf)) zip.remove(relsOf);
  }
  // Khai báo kiểu cho phần đã gỡ.
  ct = ct.replace(/<Default[^>]*ContentType="application\/vnd\.ms-office\.vbaProject"[^>]*\/>/gi, "");
  // Một lượt duy nhất (tuyến tính): bỏ Override của mọi phần đã gỡ.
  const removedSet = new Set(removed);
  ct = ct.replace(/<Override\b[^>]*\/>/gi, (o) => {
    const part = /PartName="\/?([^"]*)"/i.exec(o)?.[1];
    return part !== undefined && removedSet.has(part) ? "" : o;
  });
  // Đích quan hệ có thể là đường dẫn tương đối: so khớp mọi hậu tố đường dẫn của phần đã gỡ (tập băm, không quét).
  const removedSuffixes = new Set<string>();
  for (const n of removed) {
    removedSuffixes.add(n);
    for (let i = n.indexOf("/"); i >= 0; i = n.indexOf("/", i + 1)) removedSuffixes.add(n.slice(i + 1));
  }
  zip.file("[Content_Types].xml", ct);
  // Quan hệ trỏ tới phần đã gỡ; quan hệ mẫu đính kèm ở ngoài (tải mẫu từ xa khi mở tệp).
  let externalTemplate = false;
  for (const relName of Object.keys(zip.files).filter((n) => n.endsWith(".rels"))) {
    const xml = await zip.file(relName)!.async("string");
    const next = xml.replace(/<Relationship\b[^>]*\/>/gi, (rel) => {
      const type = /Type="([^"]*)"/i.exec(rel)?.[1] ?? "";
      const target = /Target="([^"]*)"/i.exec(rel)?.[1] ?? "";
      const t = target.replace(/^\.?\//, "").replace(/^(\.\.\/)+/, "");
      if (ACTIVE_REL.test(type) || removedSuffixes.has(t)) return "";
      if (/\/attachedTemplate$/i.test(type) && /TargetMode="External"/i.test(rel)) {
        externalTemplate = true;
        return "";
      }
      return rel;
    });
    if (next !== xml) zip.file(relName, next);
  }
  if (externalTemplate) {
    const settings = zip.file("word/settings.xml");
    if (settings) zip.file("word/settings.xml", (await settings.async("string")).replace(/<w:attachedTemplate\b[^>]*\/>/g, ""));
    notes.push("Đã gỡ liên kết tới mẫu (template) ở bên ngoài — tránh tải nội dung từ xa khi mở tệp.");
  }
  if (removed.some((n) => /customUI|customizations|attachedToolbars/i.test(n))) notes.push("Đã gỡ ribbon/phím tắt tùy biến gắn với macro.");
  return new Uint8Array(await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" }));
}

function classify(e: unknown): TakiError {
  if (e instanceof TakiError) return e;
  if (e instanceof Error && /tooMany|TooLarge|tooLarge/.test(e.message)) return new TakiError("FORMAT_UNSUPPORTED", "legacy.tooLarge");
  if (e instanceof XlsError && e.message === "biff5") return new TakiError("FORMAT_UNSUPPORTED", "legacy.biff5");
  if (e instanceof DocError && e.message === "word95") return new TakiError("FORMAT_UNSUPPORTED", "legacy.word95");
  if (e instanceof CfbError || e instanceof Error) return new TakiError("INVALID_FILE", "legacy.corrupt", { cause: e });
  return new TakiError("INVALID_FILE", "legacy.corrupt");
}

/** Chuyển tệp cũ/ODF/có macro thành bản sao OOXML. Ném TakiError (FORMAT_UNSUPPORTED/INVALID_FILE) với lý do `legacy.*`. */
export interface ConvertOptions {
  /** Mật khẩu mở tệp (chỉ cho lần chuyển này; không lưu). */
  password?: string;
}

export async function convertLegacy(bytes: Uint8Array, name: string, opts: ConvertOptions = {}): Promise<ConversionResult> {
  const info = await inspectLegacy(bytes, name);
  // DOC/XLS/PPT mã hóa RC4: giải mã (VelvetSweatshop tự động, hoặc mật khẩu người dùng). Kiểu mã hóa khác (OOXML AES, ODF) chưa hỗ trợ.
  let cfbOverride: Cfb | undefined;
  const cryptNotes: string[] = [];
  let picturesSkipped = false;
  let passwordUsed = false;
  if (info.encrypted && info.rc4 && (info.kind === "doc" || info.kind === "xls" || info.kind === "ppt")) {
    let r: ReturnType<typeof decryptDoc> | ReturnType<typeof decryptPpt>;
    try {
      const base = new Cfb(bytes);
      r = info.kind === "doc" ? decryptDoc(base, opts.password) : info.kind === "xls" ? decryptXls(base, opts.password) : decryptPpt(base, opts.password);
    } catch (e) {
      // Lỗi cấu trúc khi đọc luồng để giải mã (FAT hỏng…) → tệp hỏng; lỗi mật khẩu/kiểu mã hóa giữ nguyên.
      if (e instanceof TakiError) throw e;
      throw new TakiError("INVALID_FILE", "legacy.corrupt");
    }
    cfbOverride = r.cfb;
    cryptNotes.push(r.usedDefault ? "Tệp chỉ được “bảo vệ chống sửa” (không có mật khẩu mở) — đã mở khóa tự động." : "Tệp có mật khẩu đã được giải mã. Bản sao lưu ra KHÔNG có mật khẩu — hãy cẩn thận khi chia sẻ.");
    picturesSkipped = cfbOverride !== undefined && info.kind === "ppt";
    passwordUsed = !r.usedDefault;
    if ("picturesSkipped" in r && r.picturesSkipped) cryptNotes.push("Ảnh trong bản trình chiếu có mật khẩu chưa giải mã được — đã bỏ qua.");
  } else if (info.encrypted) throw new TakiError("PASSWORD_REQUIRED", info.rc4 === undefined ? "legacy.encryptedUnsupported" : (info.problem ?? "legacy.encrypted"));
  if (info.problem && !cfbOverride) throw new TakiError(info.problem === "legacy.corrupt" ? "INVALID_FILE" : "FORMAT_UNSUPPORTED", info.problem);
  const kind = info.kind;
  if (!kind) throw new TakiError("FORMAT_UNSUPPORTED", "legacy.unknown");
  const title = name.replace(/\.[^.]+$/, "");
  if (info.ooxml) {
    // Đổi đuôi: nội dung đã là OOXML hợp lệ — mở thẳng, không chuyển.
    return { kind, format: info.ooxml, bytes, notes: [`Tệp thực chất là ${info.ooxml.toUpperCase()} (bị đổi đuôi) — mở trực tiếp, không cần chuyển đổi.`], fonts: [], legacyVnFonts: [], engine: "builtin" };
  }
  const notes: string[] = [...cryptNotes];
  let fonts: string[] = [];
  let out: Uint8Array;
  try {
    switch (kind) {
      case "doc": {
        const r = readDoc(bytes, cfbOverride);
        out = await writeDocx(docToTextDoc(r), title);
        fonts = r.fonts;
        if (r.objects) notes.push(`${r.objects} ảnh/đối tượng nhúng không được chuyển.`);
        if (r.extraStories) notes.push("Một phần đầu trang/chân trang hoặc chú thích bị hỏng hay quá lớn — không được chuyển.");
        if (r.macros) notes.push("Macro trong tệp đã bị bỏ (ứng dụng không chạy macro).");
        break;
      }
      case "xls": {
        const r = readXls(bytes, cfbOverride);
        notes.push(...r.notes);
        out = await writeXlsx(r.workbook, notes);
        fonts = r.fonts;
        if (r.macros) notes.push("Macro VBA trong tệp đã bị bỏ (ứng dụng không chạy macro).");
        break;
      }
      case "ppt": {
        const r = readPpt(bytes, cfbOverride, { pictures: !picturesSkipped });
        if (r.encrypted) throw new TakiError("PASSWORD_REQUIRED", "legacy.passwordNeeded");
        const w = r.widthIn;
        const h = r.heightIn;
        let drawn = 0;
        type PPara = NonNullable<PptShape["paragraphs"]>[number];
        const para = (q: PPara) => ({ text: q.runs.map((r) => r.text).join(""), level: q.level, bullet: q.bullet, ...(q.align ? { align: q.align } : {}), runs: q.runs });
        const toBox = ({ table, paragraphs, ...x }: PptShape): SlideBox => ({
          ...x,
          ...(paragraphs ? { paragraphs: paragraphs.map(para) } : {}),
          ...(table ? { table: { ...table, rows: table.rows.map((row) => row.map(({ paragraphs: ps, ...c }) => ({ ...c, text: ps.map(para) }))) } } : {}),
        });
        const foot = (s: (typeof r.slides)[number]) => (s.footers ?? []).map(toBox);
        const masterOf = (s: (typeof r.slides)[number]) => (s.master !== undefined ? { master: s.master } : {});
        out = await writePptx(
          {
            widthIn: w,
            heightIn: h,
            ...(r.masters ? { masters: r.masters.map((m) => ({ boxes: m.shapes.map(toBox), ...(m.background ? { background: m.background } : {}) })) } : {}),
            slides: r.slides.map((s) => {
              const notes = s.notes.filter(Boolean).length ? { notes: s.notes.filter(Boolean).join("\n") } : {};
              const bg = s.background ? { background: s.background } : {};
              const shapes = s.shapes ?? [];
              // Có hình chứa chữ (hoặc bảng) → dựng theo vị trí, định dạng gốc.
              if (shapes.some((x) => x.paragraphs?.length || x.table)) {
                drawn++;
                return { boxes: [...shapes.map(toBox), ...foot(s)], ...notes, ...bg, ...masterOf(s) };
              }
              const extra: SlideBox[] = shapes.filter((x) => x.kind === "image" || x.kind === "shape").map(toBox);
              const title = s.title.filter(Boolean).join(" ") || "";
              const body = s.body.filter((b, i) => !(title === "" && i === 0 && b.text.trim()) || title !== "");
              const titleText = title || s.body.find((b) => b.text.trim())?.text || "";
              const rest = title ? body : s.body.slice(s.body.findIndex((b) => b.text.trim()) + 1);
              return {
                boxes: [
                  ...extra,
                  ...(titleText ? [{ kind: "title" as const, x: 0.5, y: 0.35, w: w - 1, h: 1.1, paragraphs: [{ text: titleText, level: 0, bullet: false }] }] : []),
                  ...(rest.length ? [{ kind: "body" as const, x: 0.6, y: 1.6, w: w - 1.2, h: Math.max(1, h - 2.1), paragraphs: rest.map((b) => ({ text: b.text, level: b.level, bullet: !!b.text.trim() })) }] : []),
                  ...foot(s),
                ],
                ...notes,
                ...bg,
                ...masterOf(s),
              };
            }),
          },
          title,
        );
        fonts = r.fonts;
        if (r.skippedImages) notes.push(`${r.skippedImages} ảnh không chuyển được (định dạng PICT/TIFF, hỏng hoặc vượt giới hạn dung lượng).`);
        if (r.slides.length && drawn < r.slides.length) notes.push(`${r.slides.length - drawn}/${r.slides.length} slide không đọc được bố cục — chữ được dàn lại theo tiêu đề/nội dung.`);
        if (r.truncated) notes.push("Tệp có quá nhiều chữ hoặc tham chiếu lặp — chỉ chuyển phần đầu.");
        break;
      }
      case "odt":
      case "ods":
      case "odp": {
        const pkg = await openOdf(bytes);
        if (pkg.macros) notes.push("Macro (Basic/Script) trong tệp đã bị bỏ (ứng dụng không chạy macro).");
        if (pkg.kind === "odt") {
          const r = await readOdt(pkg);
          out = await writeDocx(r.doc, title);
          fonts = r.fonts;
          notes.push(...r.notes);
        } else if (pkg.kind === "ods") {
          const r = await readOds(pkg);
          notes.push(...r.notes);
          out = await writeXlsx(r.workbook, notes);
          fonts = r.fonts;
        } else {
          const r = await readOdp(pkg);
          out = await writePptx(r.deck, title);
          fonts = r.fonts;
          notes.push(...r.notes);
        }
        break;
      }
      case "docm":
      case "xlsm":
      case "pptm": {
        out = await stripMacros(bytes, kind, notes);
        notes.push("Macro VBA đã được gỡ khỏi bản sao (ứng dụng không bao giờ chạy macro). Tệp gốc vẫn giữ macro.");
        break;
      }
      default:
        throw new TakiError("FORMAT_UNSUPPORTED", "legacy.rtf");
    }
  } catch (e) {
    throw classify(e);
  }
  // Tự kiểm: đầu ra phải được bộ phân loại nhận là OOXML hợp lệ.
  const format = TARGET_OF[kind];
  const check = await sniff(out, `${title}.${format}`);
  if (check.status !== "editable") throw new TakiError("PROCESS_FAILED", "legacy.outputInvalid");
  // Mọi phần XML của tệp tạo ra phải hợp lệ (ký tự cấm, NaN…) — hỏng thì hủy, không đưa ra tệp hỏng.
  await assertWellFormed(await openZipSafely(out));
  const all = cleanFonts(fonts);
  const legacyVnFonts = all.filter((f) => VN_LEGACY_FONT.test(f));
  if (legacyVnFonts.length) notes.push(`Tài liệu dùng phông cũ ${legacyVnFonts.join(", ")} (TCVN3/VNI) — chữ có thể hiện sai dấu. Dùng Công cụ tiếng Việt để chuyển sang Unicode.`);
  return { kind, format, bytes: out, notes, fonts: all, legacyVnFonts, engine: "builtin", ...(cfbOverride ? { decrypted: true, ...(passwordUsed ? { passwordUsed } : {}) } : {}) };
}

export type { TextDoc, Workbook, Deck } from "./model";
export { runIsolated, runIsolatedProcess, serveLegacyChild, serveLegacyWorker, ISOLATE_DEFAULTS } from "./isolate";
