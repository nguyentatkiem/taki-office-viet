/**
 * Đầu trang / chân trang / số trang (DOC-05).
 *
 * Mô hình chỉ gồm đoạn chữ có định dạng cơ bản (căn lề, đậm, nghiêng, cỡ) và trường PAGE/NUMPAGES.
 * Phần có ảnh, bảng, hình, trường khác… được đánh dấu chỉ đọc và giữ nguyên XML khi lưu.
 * Đoạn sửa lại giữ pPr/rPr gốc của đoạn/run đầu (phông, màu…), chỉ ghi đè thuộc tính trong mô hình.
 */
import JSZip from "jszip";
import { attr, children, innerOf, kids, PPR_ORDER, RPR_ORDER, SECTPR_ORDER, setChild, startTag, unescapeXml } from "./xmlscan";
import { sectionEndBlocks, sectionPage, type SectionPage } from "./sections";
import { renderPartXml, type RenderOptions } from "./hfrender";

export type HFKind = "header" | "footer";
export type HFType = "default" | "first" | "even";
export type HFAlign = "left" | "center" | "right" | "justify";

export interface HFSegment {
  text?: string;
  field?: "PAGE" | "NUMPAGES";
}

export interface HFParagraph {
  align: HFAlign;
  bold: boolean;
  italic: boolean;
  sizePt?: number;
  segments: HFSegment[];
  /** pPr/rPr gốc (để giữ phông, màu, khoảng cách khi sửa). */
  basePPr?: string;
  baseRPr?: string;
}

export interface HFPart {
  kind: HFKind;
  type: HFType;
  paragraphs: HFParagraph[];
  editable: boolean;
  /** Lý do chỉ đọc. */
  reason?: "image" | "table" | "shape" | "field" | "link" | "mixed" | "other";
  /** Đã sửa trong phiên này → ghi lại khi lưu. */
  dirty?: boolean;
  /**
   * Phần chỉ đọc có ảnh/bảng/hình/trường: HTML hiển thị đầy đủ (logo dạng data URI, bảng) cho PDF, In và khung trang.
   * Số trang là chỗ giữ `span.pageNumber` / `span.totalPages`.
   */
  printHtml?: string;
  /** Chiều cao ước tính (pt) của printHtml. */
  printHeightPt?: number;
  /** printHtml thiếu một số hình (ảnh EMF/WMF, quá lớn…). */
  printIncomplete?: boolean;
}

export interface HFSection {
  titlePg: boolean;
  landscape: boolean;
  parts: HFPart[];
  /** Thiết lập trang, đánh số và đoạn kết thúc của section (đọc từ tệp; tài liệu mới không có). */
  page?: SectionPage;
}

export interface HeaderFooterModel {
  sections: HFSection[];
  evenAndOdd: boolean;
  /** Cờ trang đầu/chẵn lẻ đã đổi. */
  dirty?: boolean;
}

const HF_TYPES: HFType[] = ["default", "first", "even"];

export function emptyHeaderFooter(): HeaderFooterModel {
  return { sections: [{ titlePg: false, landscape: false, parts: [] }], evenAndOdd: false };
}

export function hasChanges(m: HeaderFooterModel | undefined): boolean {
  return !!m && (!!m.dirty || m.sections.some((s) => s.parts.some((p) => p.dirty)));
}

/* ------------------------------ đọc ------------------------------ */

const ALIGN: Record<string, HFAlign> = { left: "left", start: "left", center: "center", right: "right", end: "right", both: "justify", distribute: "justify" };

function on(el: string | undefined): boolean {
  if (!el) return false;
  const v = attr(el, "w:val");
  return v === undefined || !(v === "0" || v === "false" || v === "none");
}

/** Đọc một phần header/footer thành mô hình. */
export function parsePart(xml: string, kind: HFKind, type: HFType): HFPart {
  const root = children(xml).find((k) => k.name === "w:hdr" || k.name === "w:ftr");
  const body = root ? innerOf(root.xml) : "";
  const paragraphs: HFParagraph[] = [];
  let reason: HFPart["reason"];
  for (const el of children(body)) {
    if (el.name === "w:tbl") reason ??= "table";
    else if (el.name === "w:sdt") reason ??= "other";
    if (el.name !== "w:p") continue;
    if (/<w:drawing\b|<w:pict\b/.test(el.xml)) reason ??= /<pic:pic\b|<v:imagedata\b/.test(el.xml) ? "image" : "shape";
    if (/<w:object\b|<m:oMath\b|<w:txbxContent\b|<w:sdt\b/.test(el.xml)) reason ??= "shape";
    const pk = kids(el.xml);
    const pPr = pk.find((k) => k.name === "w:pPr")?.xml ?? "";
    const jc = pPr ? kids(pPr).find((k) => k.name === "w:jc")?.xml : undefined;
    const segs: HFSegment[] = [];
    const textRuns: string[] = [];
    let fieldDepth = 0;
    let instr = "";
    let inResult = false;
    const push = (s: HFSegment) => {
      const last = segs[segs.length - 1];
      if (s.text !== undefined && last && last.text !== undefined) last.text += s.text;
      else segs.push(s);
    };
    const walk = (xml: string) => {
      for (const k of children(xml)) {
        if (k.name === "w:pPr") continue;
        if (k.name === "w:fldSimple") {
          const ins = (attr(k.xml, "w:instr") ?? "").trim().split(/\s+/)[0].toUpperCase();
          if (ins === "PAGE" || ins === "NUMPAGES") push({ field: ins });
          else reason ??= "field";
          continue;
        }
        if (k.name === "w:hyperlink") {
          reason ??= "link";
          continue;
        }
        if (k.name === "w:smartTag" || k.name === "w:ins") {
          walk(innerOf(k.xml));
          continue;
        }
        // Thay đổi theo dõi (xóa), trường nội dung, phần tử lạ: không dựng lại được → chỉ đọc.
        if (k.name === "w:del" || k.name === "w:sdt" || k.name === "w:customXml" || k.name === "w:moveFrom" || k.name === "w:moveTo") {
          reason ??= "other";
          continue;
        }
        if (k.name === "w:bookmarkStart" || k.name === "w:bookmarkEnd" || k.name === "w:proofErr") continue;
        if (k.name !== "w:r") continue;
        for (const x of kids(k.xml)) {
          if (x.name === "w:fldChar") {
            const t = attr(x.xml, "w:fldCharType");
            if (t === "begin") {
              fieldDepth++;
              instr = "";
              inResult = false;
            } else if (t === "separate") {
              inResult = true;
              const ins = instr.trim().split(/\s+/)[0]?.toUpperCase();
              if (ins === "PAGE" || ins === "NUMPAGES") push({ field: ins });
              else reason ??= "field";
            } else if (t === "end") {
              if (!inResult) {
                const ins = instr.trim().split(/\s+/)[0]?.toUpperCase();
                if (ins === "PAGE" || ins === "NUMPAGES") push({ field: ins });
                else if (instr.trim()) reason ??= "field";
              }
              fieldDepth = Math.max(0, fieldDepth - 1);
              inResult = false;
            }
          } else if (x.name === "w:instrText") instr += unescapeXml(innerOf(x.xml));
          else if (fieldDepth > 0) continue; // kết quả trường được tính lại
          else if (x.name === "w:t") {
            push({ text: unescapeXml(innerOf(x.xml)) });
            textRuns.push(k.xml);
          } else if (x.name === "w:tab") push({ text: "\t" });
          else if (x.name === "w:br" || x.name === "w:cr") push({ text: "\n" });
          else if (x.name === "w:noBreakHyphen") push({ text: "\u2011" });
          else if (x.name === "w:softHyphen") push({ text: "\u00AD" });
          else if (x.name === "w:drawing" || x.name === "w:pict" || x.name === "w:object") reason ??= "shape";
          else if (x.name === "w:ptab" || x.name === "w:sym" || x.name === "w:footnoteReference" || x.name === "w:endnoteReference" || x.name === "w:commentReference") reason ??= "other";
        }
      }
    };
    walk(innerOf(el.xml));
    const rPrs = textRuns.map((r) => kids(r).find((k) => k.name === "w:rPr")?.xml ?? "");
    // Nhiều định dạng chữ khác nhau trong cùng đoạn: dựng lại sẽ mất → chỉ đọc.
    const norm = (r: string) => r.replace(/<w:(lang|noProof|rtl)\b[^>]*\/>/g, "").replace(/\s+/g, "");
    if (new Set(rPrs.map(norm)).size > 1) reason ??= "mixed";
    const firstRun = kids(innerOf(el.xml)).find((k) => k.name === "w:r")?.xml;
    const baseRPr = rPrs[0] ?? (firstRun ? kids(firstRun).find((k) => k.name === "w:rPr")?.xml ?? "" : "");
    const prop = (r: string, n: string) => (r ? kids(r).find((k) => k.name === n)?.xml : undefined);
    const sz = prop(baseRPr, "w:sz");
    paragraphs.push({
      align: ALIGN[(jc && attr(jc, "w:val")) ?? ""] ?? "left",
      bold: rPrs.length > 0 && rPrs.every((r) => on(prop(r, "w:b"))),
      italic: rPrs.length > 0 && rPrs.every((r) => on(prop(r, "w:i"))),
      sizePt: sz ? Number(attr(sz, "w:val")) / 2 : undefined,
      segments: segs,
      basePPr: pPr || undefined,
      baseRPr: baseRPr || undefined,
    });
  }
  return { kind, type, paragraphs, editable: !reason, reason };
}

/** Tất cả sectPr trong document.xml theo thứ tự (đoạn cấp thân + sectPr cuối). */
export function sectionList(docXml: string): { xml: string; start: number }[] {
  const open = /<w:body\b[^>]*>/.exec(docXml);
  if (!open) return [];
  const out: { xml: string; start: number }[] = [];
  const paraSect = (el: { xml: string; start: number }) => {
    const pPr = children(el.xml, startTag(el.xml).length).find((k) => k.name === "w:pPr");
    if (!pPr) return;
    const pPrXml = el.xml.slice(pPr.start, pPr.end);
    const sp = children(pPrXml, startTag(pPrXml).length).find((k) => k.name === "w:sectPr");
    if (sp) out.push({ xml: sp.xml, start: el.start + pPr.start + sp.start });
  };
  // Đoạn ngắt section cũng có thể nằm trong điều khiển nội dung (w:sdt/w:sdtContent) hoặc w:customXml cấp thân.
  const visit = (xml: string, from: number, offset: number, top: boolean) => {
    for (const el of children(xml, from)) {
      const abs = { xml: el.xml, start: offset + el.start };
      if (top && el.name === "w:sectPr") out.push(abs);
      else if (el.name === "w:p") paraSect(abs);
      else if (el.name === "w:sdt" || el.name === "w:sdtContent" || el.name === "w:customXml") visit(el.xml, startTag(el.xml).length, abs.start, false);
    }
  };
  visit(docXml, open.index + open[0].length, 0, true);
  return out;
}

async function relTargets(zip: JSZip): Promise<Map<string, string>> {
  const xml = (await zip.file("word/_rels/document.xml.rels")?.async("string")) ?? "";
  const out = new Map<string, string>();
  for (const m of xml.matchAll(/<Relationship\b[^>]*>/g)) {
    const id = attr(m[0], "Id");
    const t = attr(m[0], "Target");
    if (id && t) out.set(id, "word/" + t.replace(/^\/?word\//, "").replace(/^\.\//, ""));
  }
  return out;
}

/** Đọc mô hình đầu/chân trang của mọi section. */
export async function readHeaderFooter(bytes: Uint8Array, opts: RenderOptions = {}): Promise<HeaderFooterModel> {
  const zip = await JSZip.loadAsync(bytes);
  const doc = (await zip.file("word/document.xml")?.async("string")) ?? "";
  const settings = (await zip.file("word/settings.xml")?.async("string")) ?? "";
  const rels = await relTargets(zip);
  const sections: HFSection[] = [];
  const ends = sectionEndBlocks(doc);
  const list = sectionList(doc);
  for (const [si, s] of list.entries()) {
    const sk = kids(s.xml);
    const parts: HFPart[] = [];
    for (const ref of sk.filter((k) => k.name === "w:headerReference" || k.name === "w:footerReference")) {
      const kind: HFKind = ref.name === "w:headerReference" ? "header" : "footer";
      const type = (attr(ref.xml, "w:type") ?? "default") as HFType;
      const path = rels.get(attr(ref.xml, "r:id") ?? "");
      const xml = path ? ((await zip.file(path)?.async("string")) ?? "") : "";
      if (!HF_TYPES.includes(type)) continue;
      const part = parsePart(xml, kind, type);
      // Phần chỉ đọc (logo, bảng 2 cột, trường…): dựng HTML hiển thị đầy đủ cho PDF/In/khung trang.
      if (!part.editable && path) {
        try {
          const r = await renderPartXml(xml, zip, path, undefined, opts);
          if (r.html) {
            part.printHtml = r.html;
            part.printHeightPt = r.heightPt;
            if (r.incomplete) part.printIncomplete = true;
          }
        } catch {
          /* hiển thị phần chữ như trước */
        }
      }
      parts.push(part);
    }
    const pg = sk.find((k) => k.name === "w:pgSz")?.xml ?? "";
    const w = Number(attr(pg, "w:w") ?? 0);
    const h = Number(attr(pg, "w:h") ?? 0);
    const page = sectionPage(s.xml);
    // Section không phải section cuối kết thúc tại đoạn mang sectPr thứ si (cùng thứ tự với sectionList).
    if (si < list.length - 1 && ends[si]) page.endBlock = ends[si];
    sections.push({ titlePg: on(sk.find((k) => k.name === "w:titlePg")?.xml), landscape: attr(pg, "w:orient") === "landscape" || (w > 0 && h > 0 && w > h), parts, page });
  }
  if (!sections.length) sections.push({ titlePg: false, landscape: false, parts: [] });
  return { sections, evenAndOdd: on(/<w:evenAndOddHeaders\b[^>]*\/?>/.exec(settings)?.[0]) };
}

/** Phần có hiệu lực của một section (kế thừa section trước khi section không tự định nghĩa). */
export function effectivePart(m: HeaderFooterModel, section: number, kind: HFKind, type: HFType): HFPart | undefined {
  for (let i = Math.min(section, m.sections.length - 1); i >= 0; i--) {
    const p = m.sections[i].parts.find((x) => x.kind === kind && x.type === type);
    if (p) return p;
  }
  return undefined;
}

/** Phần dùng cho trang `page` (1-based) của section đầu. */
export function partForPage(m: HeaderFooterModel, kind: HFKind, page: number, section = 0): HFPart | undefined {
  const s = m.sections[section] ?? m.sections[0];
  if (page === 1 && s?.titlePg) return effectivePart(m, section, kind, "first");
  if (m.evenAndOdd && page % 2 === 0) return effectivePart(m, section, kind, "even") ?? undefined;
  return effectivePart(m, section, kind, "default");
}

/* ------------------------------ ghi ------------------------------ */

/** Ký tự không hợp lệ trong XML 1.0 (giữ Tab/LF/CR). */
function stripInvalid(t: string): string {
  return t.replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]/g, "");
}

function esc(s: string): string {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

function runPr(p: HFParagraph): string {
  let r = p.baseRPr ?? "";
  r = setChild(r, "w:b", p.bold ? "<w:b/>" : null, RPR_ORDER, "w:rPr");
  r = setChild(r, "w:bCs", p.bold ? "<w:bCs/>" : null, RPR_ORDER, "w:rPr");
  r = setChild(r, "w:i", p.italic ? "<w:i/>" : null, RPR_ORDER, "w:rPr");
  r = setChild(r, "w:iCs", p.italic ? "<w:iCs/>" : null, RPR_ORDER, "w:rPr");
  if (p.sizePt) {
    r = setChild(r, "w:sz", `<w:sz w:val="${Math.round(p.sizePt * 2)}"/>`, RPR_ORDER, "w:rPr");
    r = setChild(r, "w:szCs", `<w:szCs w:val="${Math.round(p.sizePt * 2)}"/>`, RPR_ORDER, "w:rPr");
  }
  return r;
}

export function paragraphXml(p: HFParagraph): string {
  const jc = { left: "left", center: "center", right: "right", justify: "both" }[p.align];
  const pPr = setChild(p.basePPr ?? "", "w:jc", `<w:jc w:val="${jc}"/>`, PPR_ORDER, "w:pPr");
  const rPr = runPr(p);
  const runs = p.segments
    .map((s) => {
      if (s.field) {
        const r = (inner: string) => `<w:r>${rPr}${inner}</w:r>`;
        return r('<w:fldChar w:fldCharType="begin"/>') + r(`<w:instrText xml:space="preserve"> ${s.field} </w:instrText>`) + r('<w:fldChar w:fldCharType="separate"/>') + r(`<w:t>${s.field === "PAGE" ? "1" : "1"}</w:t>`) + r('<w:fldChar w:fldCharType="end"/>');
      }
      // Ký tự đặc biệt → phần tử Word tương ứng (tab, ngắt dòng, gạch nối không ngắt, gạch nối mềm).
      return stripInvalid(s.text ?? "")
        .split(/([\t\n\u2011\u00AD])/)
        .map((t) => {
          if (!t) return "";
          if (t === "\t") return `<w:r>${rPr}<w:tab/></w:r>`;
          if (t === "\n") return `<w:r>${rPr}<w:br/></w:r>`;
          if (t === "\u2011") return `<w:r>${rPr}<w:noBreakHyphen/></w:r>`;
          if (t === "\u00AD") return `<w:r>${rPr}<w:softHyphen/></w:r>`;
          return `<w:r>${rPr}<w:t xml:space="preserve">${esc(t)}</w:t></w:r>`;
        })
        .join("");
    })
    .join("");
  return `<w:p>${pPr}${runs}</w:p>`;
}

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const REL_TYPE = { header: `${R_NS}/header`, footer: `${R_NS}/footer` };
const CT = { header: "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml", footer: "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml" };

/** Thứ tự phần tử con của w:settings đến w:evenAndOddHeaders (phần sau nó được chèn trước). */
const SETTINGS_AFTER_EVEN = [
  "w:bookFoldRevPrinting", "w:bookFoldPrinting", "w:bookFoldPrintingSheets", "w:drawingGridHorizontalSpacing", "w:drawingGridVerticalSpacing", "w:displayHorizontalDrawingGridEvery",
  "w:displayVerticalDrawingGridEvery", "w:doNotUseMarginsForDrawingGridOrigin", "w:drawingGridHorizontalOrigin", "w:drawingGridVerticalOrigin", "w:doNotShadeFormData",
  "w:noPunctuationKerning", "w:characterSpacingControl", "w:printTwoOnOne", "w:strictFirstAndLastChars", "w:noLineBreaksAfter", "w:noLineBreaksBefore", "w:savePreviewPicture",
  "w:doNotValidateAgainstSchema", "w:saveInvalidXml", "w:ignoreMixedContent", "w:alwaysShowPlaceholderText", "w:doNotDemarcateInvalidXml", "w:saveXmlDataOnly",
  "w:useXSLTWhenSaving", "w:saveThroughXslt", "w:showXMLTags", "w:alwaysMergeEmptyNamespace", "w:updateFields", "w:hdrShapeDefaults", "w:footnotePr", "w:endnotePr", "w:compat",
  "w:docVars", "w:rsids", "m:mathPr", "w:attachedSchema", "w:themeFontLang", "w:clrSchemeMapping", "w:doNotIncludeSubdocsInStats", "w:doNotAutoCompressPictures",
  "w:forceUpgrade", "w:captions", "w:readModeInkLockDown", "w:smartTagType", "sl:schemaLibrary", "w:shapeDefaults", "w:doNotEmbedSmartTags", "w:decimalSymbol", "w:listSeparator",
];

function setEvenOdd(settings: string, on: boolean): string {
  const root = children(settings).find((k) => k.name === "w:settings");
  if (!root) return settings;
  const has = /<w:evenAndOddHeaders\b[^>]*\/?>/.exec(settings);
  if (!on) return has ? settings.replace(has[0], "") : settings;
  if (has) return settings.replace(has[0], "<w:evenAndOddHeaders/>");
  if (/\/>$/.test(startTag(root.xml))) return settings.replace(root.xml, startTag(root.xml).replace(/\s*\/>$/, "><w:evenAndOddHeaders/></w:settings>"));
  const inner = innerOf(root.xml);
  const after = children(inner).find((k) => SETTINGS_AFTER_EVEN.includes(k.name));
  const open = startTag(root.xml);
  const pos = root.start + open.length + (after ? after.start : inner.length);
  return settings.slice(0, pos) + "<w:evenAndOddHeaders/>" + settings.slice(pos);
}

/** Ghi các phần đã sửa, cờ trang đầu/chẵn lẻ vào gói DOCX. */
export async function applyHeaderFooter(bytes: Uint8Array, model: HeaderFooterModel): Promise<Uint8Array> {
  if (!hasChanges(model)) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  let doc = (await zip.file("word/document.xml")?.async("string")) ?? "";
  const relsPath = "word/_rels/document.xml.rels";
  let rels = (await zip.file(relsPath)?.async("string")) ?? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`;
  let ct = (await zip.file("[Content_Types].xml")?.async("string")) ?? "";
  const targets = await relTargets(zip);
  const sects = sectionList(doc);
  let relN = 0;
  const newId = () => {
    let id: string;
    do id = `rIdTkHf${++relN}`;
    while (rels.includes(`Id="${id}"`));
    return id;
  };
  let partN = 0;
  const newPath = (kind: HFKind) => {
    let p: string;
    do p = `word/${kind}${++partN}.xml`;
    while (zip.file(p));
    return p;
  };
  // Số section tham chiếu tới từng phần (để sửa phần dùng chung thì tách bản riêng).
  const refCount = new Map<string, number>();
  for (const s of sects) for (const k of kids(s.xml)) if (k.name === "w:headerReference" || k.name === "w:footerReference") {
    const t = targets.get(attr(k.xml, "r:id") ?? "");
    if (t) refCount.set(t, (refCount.get(t) ?? 0) + 1);
  }
  const replacements: { from: string; to: string; at: number }[] = [];
  for (let i = 0; i < model.sections.length; i++) {
    const sec = model.sections[i];
    const s = sects[i];
    if (!s) continue;
    let sx = s.xml;
    const sectChanged = model.dirty || sec.parts.some((p) => p.dirty);
    if (!sectChanged) continue;
    for (const part of sec.parts) {
      if (!part.dirty || !part.editable) continue;
      const refName = part.kind === "header" ? "w:headerReference" : "w:footerReference";
      const ref = kids(sx).find((k) => k.name === refName && (attr(k.xml, "w:type") ?? "default") === part.type);
      const body = (part.paragraphs.length ? part.paragraphs : [{ align: "left", bold: false, italic: false, segments: [] } as HFParagraph]).map(paragraphXml).join("");
      const existing = ref ? targets.get(attr(ref.xml, "r:id") ?? "") : undefined;
      const shared = !!existing && (refCount.get(existing) ?? 0) > 1;
      if (existing && zip.file(existing) && shared) {
        // Phần dùng chung giữa nhiều section: tạo bản riêng cho section này (các section khác giữ nguyên).
        const old = (await zip.file(existing)!.async("string")) as string;
        const root = children(old).find((k) => k.name === "w:hdr" || k.name === "w:ftr");
        const path = newPath(part.kind);
        zip.file(path, root ? old.slice(0, root.start) + startTag(root.xml).replace(/\/>$/, ">") + body + `</${root.name}>` + old.slice(root.end) : old);
        // Quan hệ của phần cũ (ảnh…) chép theo.
        const oldRels = await zip.file(existing.replace(/^word\//, "word/_rels/") + ".rels")?.async("string");
        if (oldRels) zip.file(path.replace(/^word\//, "word/_rels/") + ".rels", oldRels);
        const id = newId();
        rels = rels.replace("</Relationships>", `<Relationship Id="${id}" Type="${REL_TYPE[part.kind]}" Target="${path.slice(5)}"/></Relationships>`);
        if (!ct.includes(`PartName="/${path}"`)) ct = ct.replace("</Types>", `<Override PartName="/${path}" ContentType="${CT[part.kind]}"/></Types>`);
        refCount.set(existing, (refCount.get(existing) ?? 1) - 1);
        sx = sx.replace(ref!.xml, ref!.xml.replace(/r:id="[^"]*"/, `r:id="${id}"`));
        continue;
      }
      if (existing && zip.file(existing)) {
        // Giữ thẻ gốc (namespace) và chỉ thay nội dung.
        const old = (await zip.file(existing)!.async("string")) as string;
        const root = children(old).find((k) => k.name === "w:hdr" || k.name === "w:ftr");
        if (root) zip.file(existing, old.slice(0, root.start) + startTag(root.xml).replace(/\/>$/, ">") + body + `</${root.name}>` + old.slice(root.end));
        continue;
      }
      const path = newPath(part.kind);
      const tag = part.kind === "header" ? "w:hdr" : "w:ftr";
      zip.file(path, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<${tag} xmlns:w="${W_NS}" xmlns:r="${R_NS}">${body}</${tag}>`);
      const id = newId();
      rels = rels.replace("</Relationships>", `<Relationship Id="${id}" Type="${REL_TYPE[part.kind]}" Target="${path.slice(5)}"/></Relationships>`);
      if (!ct.includes(`PartName="/${path}"`)) ct = ct.replace("</Types>", `<Override PartName="/${path}" ContentType="${CT[part.kind]}"/></Types>`);
      const refXml = `<${refName} w:type="${part.type}" r:id="${id}"/>`;
      // headerReference/footerReference đứng đầu sectPr; giữ thứ tự header trước footer.
      const list = kids(sx).map((k) => ({ name: k.name, xml: k.xml }));
      list.push({ name: refName, xml: refXml });
      sx = rebuildSect(sx, list);
    }
    sx = setChild(sx, "w:titlePg", sec.titlePg ? "<w:titlePg/>" : null, SECTPR_ORDER, "w:sectPr");
    if (sx !== s.xml) replacements.push({ from: s.xml, to: sx, at: s.start });
  }
  for (const r of replacements.sort((a, b) => b.at - a.at)) doc = doc.slice(0, r.at) + r.to + doc.slice(r.at + r.from.length);
  if (!/xmlns:r=/.test(/<w:document\b[^>]*>/.exec(doc)?.[0] ?? "")) doc = doc.replace(/<w:document\b/, `<w:document xmlns:r="${R_NS}"`);
  zip.file("word/document.xml", doc);
  zip.file(relsPath, rels);
  zip.file("[Content_Types].xml", ct);
  if (model.dirty) {
    let settings = (await zip.file("word/settings.xml")?.async("string")) ?? "";
    if (!settings && model.evenAndOdd) {
      // Gói không có settings.xml: tạo phần cài đặt tối thiểu.
      settings = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:settings xmlns:w="${W_NS}"></w:settings>`;
      const id = newId();
      rels = rels.replace("</Relationships>", `<Relationship Id="${id}" Type="${R_NS}/settings" Target="settings.xml"/></Relationships>`);
      if (!ct.includes('PartName="/word/settings.xml"')) ct = ct.replace("</Types>", `<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>`);
      zip.file(relsPath, rels);
      zip.file("[Content_Types].xml", ct);
    }
    if (settings) zip.file("word/settings.xml", setEvenOdd(settings, model.evenAndOdd));
  }
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

function rebuildSect(sx: string, list: { name: string; xml: string }[]): string {
  const rank = (n: string) => (n === "w:headerReference" ? 0 : n === "w:footerReference" ? 1 : 2 + Math.max(0, SECTPR_ORDER.indexOf(n as (typeof SECTPR_ORDER)[number])));
  const sorted = list.map((k, i) => ({ ...k, i })).sort((a, b) => rank(a.name) - rank(b.name) || a.i - b.i);
  const open = sx ? startTag(sx).replace(/\/>$/, ">") : "<w:sectPr>";
  return `${open}${sorted.map((k) => k.xml).join("")}</w:sectPr>`;
}

/* ------------------------------ HTML ------------------------------ */

function escHtml(s: string): string {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

/**
 * HTML của một phần. `fields`: "values" thay số trang thật; "chromium" dùng span pageNumber/totalPages
 * (mẫu đầu/chân trang của printToPDF).
 */
/** Cỡ chữ (pt) và khoảng cách trước/sau đoạn (pt) theo đoạn gốc: sizePt đã sửa, ngược lại w:sz của rPr gốc. */
export function paragraphMetrics(p: HFParagraph): { sizePt?: number; beforePt: number; afterPt: number } {
  const sz = p.baseRPr ? /<w:sz w:val="(\d+)"/.exec(p.baseRPr)?.[1] : undefined;
  const sp = p.basePPr ? /<w:spacing\b[^>]*>/.exec(p.basePPr)?.[0] ?? "" : "";
  const tw = (k: string) => Math.max(0, Math.min(1440, Number(new RegExp(`w:${k}="(\\d+)"`).exec(sp)?.[1] ?? 0))) / 20;
  return { sizePt: p.sizePt ?? (sz ? Number(sz) / 2 : undefined), beforePt: tw("before"), afterPt: tw("after") };
}

/** Chiều cao ước tính (pt) của một phần đầu/chân trang khi in (dòng × cỡ chữ × 1,2 + khoảng cách đoạn). */
export function partHeightPt(part: HFPart | undefined, defaultSizePt = 10): number {
  if (!part) return 0;
  if (part.printHtml && !part.dirty && part.printHeightPt !== undefined) return part.printHeightPt;
  let h = 0;
  for (const p of part.paragraphs) {
    const m = paragraphMetrics(p);
    const lines = 1 + p.segments.reduce((n, s) => n + ((s.text ?? "").match(/\n/g) ?? []).length, 0);
    h += lines * (m.sizePt ?? defaultSizePt) * 1.2 + m.beforePt + m.afterPt;
  }
  return h;
}

export function partHtml(part: HFPart | undefined, opts: { fields: "values" | "chromium"; page?: number; total?: number; sectionPages?: number } = { fields: "values" }): string {
  if (!part) return "";
  if (part.printHtml && !part.dirty) {
    if (opts.fields === "chromium") return part.printHtml;
    return part.printHtml
      .replace(/<span class="pageNumber"><\/span>/g, String(opts.page ?? 1))
      .replace(/<span class="totalPages"><\/span>/g, String(opts.total ?? 1))
      .replace(/<span class="sectionPages"><\/span>/g, String(opts.sectionPages ?? opts.total ?? 1));
  }
  return part.paragraphs
    .map((p) => {
      const m = paragraphMetrics(p);
      const style = [`text-align:${p.align}`, p.bold ? "font-weight:700" : "", p.italic ? "font-style:italic" : "", m.sizePt ? `font-size:${m.sizePt}pt` : "", "white-space:pre-wrap", `margin:${m.beforePt}pt 0 ${m.afterPt}pt`].filter(Boolean).join(";");
      const inner = p.segments
        .map((s) => {
          if (s.field === "PAGE") return opts.fields === "chromium" ? '<span class="pageNumber"></span>' : String(opts.page ?? 1);
          if (s.field === "NUMPAGES") return opts.fields === "chromium" ? '<span class="totalPages"></span>' : String(opts.total ?? 1);
          return escHtml(s.text ?? "");
        })
        .join("");
      return `<div style="${style}">${inner || "&#8203;"}</div>`;
    })
    .join("");
}

/** Chuỗi chữ của phần (trường hiển thị bằng mã giữ chỗ) — dùng cho ô soạn trong hộp thoại. */
export const FIELD_TOKENS = { PAGE: "{Trang}", NUMPAGES: "{Tổng số trang}" } as const;

export function partToText(part: HFPart | undefined): string {
  if (!part) return "";
  return part.paragraphs.map((p) => p.segments.map((s) => (s.field ? FIELD_TOKENS[s.field] : s.text ?? "")).join("")).join("\n");
}

/** Chữ của một đoạn (ngắt dòng trong đoạn là "\n"; trường là mã giữ chỗ). */
export function paragraphText(p: HFParagraph): string {
  return p.segments.map((s) => (s.field ? FIELD_TOKENS[s.field] : (s.text ?? ""))).join("");
}

/** Dựng một đoạn từ chữ: "\n" trong đoạn thành ngắt dòng (w:br); giữ pPr/rPr gốc của đoạn. */
export function paragraphFromText(text: string, fmt: { align: HFAlign; bold: boolean; italic: boolean; sizePt?: number }, base?: HFParagraph): HFParagraph {
  const re = /\{Trang\}|\{Tổng số trang\}/g;
  const segments: HFSegment[] = [];
  let last = 0;
  for (const m of text.matchAll(re)) {
    if (m.index! > last) segments.push({ text: text.slice(last, m.index) });
    segments.push({ field: m[0] === FIELD_TOKENS.PAGE ? "PAGE" : "NUMPAGES" });
    last = m.index! + m[0].length;
  }
  if (last < text.length) segments.push({ text: text.slice(last) });
  return { ...fmt, segments, basePPr: base?.basePPr, baseRPr: base?.baseRPr };
}

/** Dựng lại đoạn từ chữ (mỗi dòng một đoạn), giữ pPr/rPr gốc của đoạn đầu. */
export function textToParagraphs(text: string, fmt: { align: HFAlign; bold: boolean; italic: boolean; sizePt?: number }, base?: HFParagraph): HFParagraph[] {
  const re = /\{Trang\}|\{Tổng số trang\}/g;
  return text.split("\n").map((line) => {
    const segments: HFSegment[] = [];
    let last = 0;
    for (const m of line.matchAll(re)) {
      if (m.index! > last) segments.push({ text: line.slice(last, m.index) });
      segments.push({ field: m[0] === FIELD_TOKENS.PAGE ? "PAGE" : "NUMPAGES" });
      last = m.index! + m[0].length;
    }
    if (last < line.length) segments.push({ text: line.slice(last) });
    return { ...fmt, segments, basePPr: base?.basePPr, baseRPr: base?.baseRPr };
  });
}
