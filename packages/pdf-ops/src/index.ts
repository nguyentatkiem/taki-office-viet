import {
  PDFArray,
  PDFDict,
  PDFDocument,
  PDFHexString,
  PDFName,
  PDFNumber,
  PDFRef,
  PDFString,
  degrees,
  type PDFPage,
} from "pdf-lib";
import { TakiError } from "@taki/core";

/** Thao tác PDF thuần (Node + trình duyệt) dựa trên pdf-lib. Mọi hàm trả bản PDF mới, không sửa đầu vào. */

export type PdfWarning = "signatureInvalidated" | "formMayBeLost" | "outlineMayBeLost" | "linksRemoved";

export interface PdfPageInfo {
  index: number;
  width: number;
  height: number;
  rotation: number;
}

export interface PdfInfo {
  pageCount: number;
  pages: PdfPageInfo[];
  hasForm: boolean;
  hasSignature: boolean;
  hasOutline: boolean;
  title?: string;
}

export interface PdfOpResult {
  bytes: Uint8Array;
  warnings: PdfWarning[];
}

async function load(bytes: Uint8Array): Promise<PDFDocument> {
  let doc: PDFDocument;
  try {
    doc = await PDFDocument.load(bytes.slice(), { ignoreEncryption: true, updateMetadata: false });
  } catch (e) {
    throw new TakiError("INVALID_FILE", "pdf", { cause: e });
  }
  if (doc.isEncrypted) throw new TakiError("PASSWORD_REQUIRED");
  return doc;
}

function features(doc: PDFDocument) {
  const catalog = doc.catalog;
  const acro = catalog.lookupMaybe(PDFName.of("AcroForm"), PDFDict);
  const fields = acro?.lookupMaybe(PDFName.of("Fields"), PDFArray);
  let hasSignature = false;
  if (fields) {
    const walk = (arr: PDFArray) => {
      for (let i = 0; i < arr.size(); i++) {
        const f = arr.lookup(i);
        if (!(f instanceof PDFDict)) continue;
        const ft = f.lookupMaybe(PDFName.of("FT"), PDFName);
        if (ft?.asString() === "/Sig") hasSignature = true;
        const kids = f.lookupMaybe(PDFName.of("Kids"), PDFArray);
        if (kids) walk(kids);
      }
    };
    walk(fields);
  }
  const hasForm = !!fields && fields.size() > 0;
  const hasOutline = !!catalog.lookupMaybe(PDFName.of("Outlines"), PDFDict);
  return { hasForm, hasSignature, hasOutline };
}

function warningsFor(doc: PDFDocument, kind: "mutate" | "restructure"): PdfWarning[] {
  const f = features(doc);
  const w: PdfWarning[] = [];
  if (f.hasSignature) w.push("signatureInvalidated");
  if (kind === "restructure") {
    if (f.hasForm) w.push("formMayBeLost");
    if (f.hasOutline) w.push("outlineMayBeLost");
  }
  return w;
}

export async function pdfInfo(bytes: Uint8Array): Promise<PdfInfo> {
  const doc = await load(bytes);
  const pages = doc.getPages().map((p, index) => {
    const { width, height } = p.getSize();
    return { index, width, height, rotation: p.getRotation().angle };
  });
  return { pageCount: pages.length, pages, ...features(doc), title: doc.getTitle() };
}

function checkIdx(doc: PDFDocument, idx: number[]) {
  const n = doc.getPageCount();
  for (const i of idx) if (!Number.isInteger(i) || i < 0 || i >= n) throw new TakiError("INVALID_FILE", `pageIndex:${i}`);
}

async function save(doc: PDFDocument): Promise<Uint8Array> {
  return doc.save({ useObjectStreams: false });
}

export async function rotatePages(bytes: Uint8Array, pageIdx: number[], deg: number): Promise<PdfOpResult> {
  if (deg % 90 !== 0) throw new TakiError("INVALID_FILE", "rotation");
  const doc = await load(bytes);
  checkIdx(doc, pageIdx);
  const pages = doc.getPages();
  for (const i of new Set(pageIdx)) {
    const p = pages[i];
    p.setRotation(degrees((((p.getRotation().angle + deg) % 360) + 360) % 360));
  }
  return { bytes: await save(doc), warnings: warningsFor(doc, "mutate") };
}

export async function deletePages(bytes: Uint8Array, pageIdx: number[]): Promise<PdfOpResult> {
  const doc = await load(bytes);
  checkIdx(doc, pageIdx);
  const uniq = [...new Set(pageIdx)].sort((a, b) => b - a);
  if (uniq.length >= doc.getPageCount()) throw new TakiError("INVALID_FILE", "cannotDeleteAllPages");
  const warnings = warningsFor(doc, "restructure");
  for (const i of uniq) doc.removePage(i);
  return { bytes: await save(doc), warnings };
}

/** newOrder[i] = chỉ số trang cũ đặt ở vị trí i. Phải là hoán vị đầy đủ. */
export async function reorderPages(bytes: Uint8Array, newOrder: number[]): Promise<PdfOpResult> {
  const doc = await load(bytes);
  const n = doc.getPageCount();
  if (newOrder.length !== n || new Set(newOrder).size !== n) throw new TakiError("INVALID_FILE", "order");
  checkIdx(doc, newOrder);
  // Đổi thứ tự ngay trong cây trang của tài liệu: tham chiếu trang giữ nguyên nên liên kết nội bộ,
  // mục lục và biểu mẫu vẫn trỏ đúng trang (không sao chép sang tài liệu mới).
  const warnings = warningsFor(doc, "mutate");
  const pages = doc.getPages();
  for (let i = n - 1; i >= 0; i--) doc.removePage(i);
  newOrder.forEach((oldIdx, i) => doc.insertPage(i, pages[oldIdx]));
  return { bytes: await save(doc), warnings };
}

const MARK = "TakiSrcPage";

/** Trước khi copyPages: thay trang đích của liên kết nội bộ bằng dấu chỉ số trang nguồn. */
function markLinkTargets(doc: PDFDocument, tag: number) {
  const refToIdx = new Map<string, number>();
  doc.getPages().forEach((p, i) => refToIdx.set(p.ref.toString(), i));
  const markDest = (arr: PDFArray | undefined) => {
    if (!arr || arr.size() === 0) return;
    const first = arr.get(0);
    if (first instanceof PDFRef && refToIdx.has(first.toString())) arr.set(0, doc.context.obj({ [MARK]: refToIdx.get(first.toString())!, TakiDoc: tag }));
  };
  for (const page of doc.getPages()) {
    const annots = page.node.lookupMaybe(PDFName.of("Annots"), PDFArray);
    if (!annots) continue;
    for (let i = 0; i < annots.size(); i++) {
      const a = annots.lookup(i);
      if (!(a instanceof PDFDict)) continue;
      a.delete(PDFName.of("P")); // tham chiếu trang cha sẽ đặt lại sau khi sao chép
      markDest(a.lookupMaybe(PDFName.of("Dest"), PDFArray));
      const act = a.lookupMaybe(PDFName.of("A"), PDFDict);
      if (act?.lookupMaybe(PDFName.of("S"), PDFName)?.asString() === "/GoTo") markDest(act.lookupMaybe(PDFName.of("D"), PDFArray));
    }
  }
}

/**
 * Sau khi copyPages: nối dấu chỉ số trang về trang mới tương ứng; liên kết trỏ tới trang không được giữ bị gỡ.
 * `map` khóa "tag:chỉ_số_nguồn" → trang mới.
 */
function resolveLinkTargets(out: PDFDocument, map: Map<string, PDFPage>): boolean {
  let removed = false;
  const fix = (arr: PDFArray | undefined): "ok" | "drop" | "none" => {
    if (!arr || arr.size() === 0) return "none";
    const first = arr.lookup(0);
    if (!(first instanceof PDFDict) || !first.has(PDFName.of(MARK))) return "none";
    const idx = first.lookup(PDFName.of(MARK), PDFNumber).asNumber();
    const tag = first.lookup(PDFName.of("TakiDoc"), PDFNumber).asNumber();
    const target = map.get(`${tag}:${idx}`);
    if (!target) return "drop";
    arr.set(0, target.ref);
    return "ok";
  };
  for (const page of out.getPages()) {
    const annots = page.node.lookupMaybe(PDFName.of("Annots"), PDFArray);
    if (!annots) continue;
    for (let i = annots.size() - 1; i >= 0; i--) {
      const a = annots.lookup(i);
      if (!(a instanceof PDFDict)) continue;
      a.set(PDFName.of("P"), page.ref);
      const act = a.lookupMaybe(PDFName.of("A"), PDFDict);
      const r1 = fix(a.lookupMaybe(PDFName.of("Dest"), PDFArray));
      const r2 = act?.lookupMaybe(PDFName.of("S"), PDFName)?.asString() === "/GoTo" ? fix(act.lookupMaybe(PDFName.of("D"), PDFArray)) : "none";
      if (r1 === "drop" || r2 === "drop") {
        annots.remove(i);
        removed = true;
      }
    }
  }
  return removed;
}

/** Sao chép trang có giữ liên kết nội bộ giữa các trang được sao chép. */
async function copyWithLinks(out: PDFDocument, sources: { doc: PDFDocument; idx: number[] }[]): Promise<boolean> {
  const map = new Map<string, PDFPage>();
  for (const [tag, src] of sources.entries()) {
    markLinkTargets(src.doc, tag);
    const copied = await out.copyPages(src.doc, src.idx);
    copied.forEach((p, k) => {
      out.addPage(p);
      if (!map.has(`${tag}:${src.idx[k]}`)) map.set(`${tag}:${src.idx[k]}`, p);
    });
  }
  return resolveLinkTargets(out, map);
}

function copyInfo(src: PDFDocument, dst: PDFDocument) {
  const t = src.getTitle();
  if (t) dst.setTitle(t);
  const a = src.getAuthor();
  if (a) dst.setAuthor(a);
  dst.setProducer("TAKI Office Việt");
}

export async function extractPages(bytes: Uint8Array, pageIdx: number[]): Promise<PdfOpResult> {
  const doc = await load(bytes);
  if (!pageIdx.length) throw new TakiError("INVALID_FILE", "noPages");
  checkIdx(doc, pageIdx);
  const warnings = warningsFor(doc, "restructure").filter((w) => w !== "signatureInvalidated");
  const out = await PDFDocument.create();
  copyInfo(doc, out);
  if (await copyWithLinks(out, [{ doc, idx: pageIdx }])) warnings.push("linksRemoved");
  return { bytes: await save(out), warnings };
}

export async function mergePdfs(list: Uint8Array[]): Promise<PdfOpResult> {
  if (!list.length) throw new TakiError("INVALID_FILE", "noInput");
  const out = await PDFDocument.create();
  const warnings = new Set<PdfWarning>();
  const sources: { doc: PDFDocument; idx: number[] }[] = [];
  for (const b of list) {
    const doc = await load(b);
    if (!sources.length) copyInfo(doc, out);
    warningsFor(doc, "restructure").forEach((w) => warnings.add(w));
    sources.push({ doc, idx: doc.getPageIndices() });
  }
  if (await copyWithLinks(out, sources)) warnings.add("linksRemoved");
  return { bytes: await save(out), warnings: [...warnings] };
}

/* ---------------- Chú thích (annotation thật trong PDF) ---------------- */

/** Màu RGB 0..1. */
export type Rgb = [number, number, number];

/** Toạ độ PDF (gốc dưới-trái, đơn vị point) trên trang chưa xoay. */
export interface Rect {
  x: number;
  y: number;
  width: number;
  height: number;
}

interface AnnotBase {
  page: number;
  color?: Rgb;
  opacity?: number;
  contents?: string;
  author?: string;
}

export type Annotation =
  | (AnnotBase & { type: "highlight" | "underline" | "strikeout"; rects: Rect[] })
  | (AnnotBase & { type: "note"; x: number; y: number; contents: string })
  | (AnnotBase & { type: "square" | "circle"; rect: Rect; borderWidth?: number })
  | (AnnotBase & { type: "ink"; strokes: { x: number; y: number }[][]; borderWidth?: number });

export interface ExistingAnnotation {
  page: number;
  index: number;
  subtype: string;
  contents?: string;
  rect: [number, number, number, number];
}

const SUBTYPE: Record<Annotation["type"], string> = {
  highlight: "Highlight",
  underline: "Underline",
  strikeout: "StrikeOut",
  note: "Text",
  square: "Square",
  circle: "Circle",
  ink: "Ink",
};

function bbox(points: { x: number; y: number }[], pad = 0): [number, number, number, number] {
  const xs = points.map((p) => p.x);
  const ys = points.map((p) => p.y);
  return [Math.min(...xs) - pad, Math.min(...ys) - pad, Math.max(...xs) + pad, Math.max(...ys) + pad];
}

function pdfDate(d = new Date()): string {
  const p = (n: number) => String(n).padStart(2, "0");
  return `D:${d.getUTCFullYear()}${p(d.getUTCMonth() + 1)}${p(d.getUTCDate())}${p(d.getUTCHours())}${p(d.getUTCMinutes())}${p(d.getUTCSeconds())}Z`;
}

function fmt(n: number) {
  return Number(n.toFixed(3)).toString();
}

/** Appearance stream để trình đọc không tự sinh AP vẫn hiển thị. */
function appearance(doc: PDFDocument, a: Annotation, rect: [number, number, number, number]): PDFRef | null {
  const [x0, y0, x1, y1] = rect;
  const c = a.color ?? defaultColor(a.type);
  const rgb = c.map(fmt).join(" ");
  let ops = "";
  const gs = a.opacity !== undefined && a.opacity < 1;
  if (gs) ops += "/GS0 gs\n";
  switch (a.type) {
    case "highlight":
      ops += `${rgb} rg\n`;
      for (const r of a.rects) ops += `${fmt(r.x)} ${fmt(r.y)} ${fmt(r.width)} ${fmt(r.height)} re f\n`;
      break;
    case "underline":
    case "strikeout":
      ops += `${rgb} RG 1 w\n`;
      for (const r of a.rects) {
        const y = a.type === "underline" ? r.y + 1 : r.y + r.height / 2;
        ops += `${fmt(r.x)} ${fmt(y)} m ${fmt(r.x + r.width)} ${fmt(y)} l S\n`;
      }
      break;
    case "square":
      ops += `${rgb} RG ${fmt(a.borderWidth ?? 2)} w ${fmt(a.rect.x)} ${fmt(a.rect.y)} ${fmt(a.rect.width)} ${fmt(a.rect.height)} re S\n`;
      break;
    case "circle": {
      const { x, y, width: w, height: h } = a.rect;
      const k = 0.5523;
      const cx = x + w / 2, cy = y + h / 2, rx = w / 2, ry = h / 2;
      ops += `${rgb} RG ${fmt(a.borderWidth ?? 2)} w ${fmt(cx + rx)} ${fmt(cy)} m `;
      ops += `${fmt(cx + rx)} ${fmt(cy + k * ry)} ${fmt(cx + k * rx)} ${fmt(cy + ry)} ${fmt(cx)} ${fmt(cy + ry)} c `;
      ops += `${fmt(cx - k * rx)} ${fmt(cy + ry)} ${fmt(cx - rx)} ${fmt(cy + k * ry)} ${fmt(cx - rx)} ${fmt(cy)} c `;
      ops += `${fmt(cx - rx)} ${fmt(cy - k * ry)} ${fmt(cx - k * rx)} ${fmt(cy - ry)} ${fmt(cx)} ${fmt(cy - ry)} c `;
      ops += `${fmt(cx + k * rx)} ${fmt(cy - ry)} ${fmt(cx + rx)} ${fmt(cy - k * ry)} ${fmt(cx + rx)} ${fmt(cy)} c S\n`;
      break;
    }
    case "ink":
      ops += `${rgb} RG ${fmt(a.borderWidth ?? 2)} w 1 J 1 j\n`;
      for (const s of a.strokes) {
        if (!s.length) continue;
        ops += `${fmt(s[0].x)} ${fmt(s[0].y)} m ` + s.slice(1).map((p) => `${fmt(p.x)} ${fmt(p.y)} l`).join(" ") + " S\n";
      }
      break;
    case "note":
      ops += `${rgb} rg 0 0 0 RG 0.5 w ${fmt(x0)} ${fmt(y0)} ${fmt(x1 - x0)} ${fmt(y1 - y0)} re B\n`;
      break;
  }
  const resources: Record<string, unknown> = {};
  if (gs) {
    resources.ExtGState = doc.context.obj({ GS0: doc.context.obj({ Type: "ExtGState", ca: a.opacity!, CA: a.opacity! }) });
  }
  const stream = doc.context.stream(ops, {
    Type: "XObject",
    Subtype: "Form",
    BBox: doc.context.obj([x0, y0, x1, y1]),
    Resources: doc.context.obj(resources as never),
  });
  return doc.context.register(stream);
}

function defaultColor(t: Annotation["type"]): Rgb {
  switch (t) {
    case "highlight":
      return [1, 0.9, 0.2];
    case "note":
      return [1, 0.85, 0.3];
    case "underline":
      return [0.1, 0.5, 0.2];
    case "strikeout":
      return [0.8, 0.1, 0.1];
    default:
      return [0.85, 0.15, 0.15];
  }
}

function buildAnnot(doc: PDFDocument, page: PDFPage, a: Annotation): PDFRef {
  const ctx = doc.context;
  let rect: [number, number, number, number];
  const extra: Record<string, unknown> = {};
  switch (a.type) {
    case "highlight":
    case "underline":
    case "strikeout": {
      if (!a.rects.length) throw new TakiError("INVALID_FILE", "emptyRects");
      const pts = a.rects.flatMap((r) => [
        { x: r.x, y: r.y },
        { x: r.x + r.width, y: r.y + r.height },
      ]);
      rect = bbox(pts, 1);
      // QuadPoints theo thứ tự UL, UR, LL, LR (thực tế phổ biến của Acrobat).
      extra.QuadPoints = ctx.obj(a.rects.flatMap((r) => [r.x, r.y + r.height, r.x + r.width, r.y + r.height, r.x, r.y, r.x + r.width, r.y]));
      break;
    }
    case "note":
      rect = [a.x, a.y - 20, a.x + 20, a.y];
      extra.Name = PDFName.of("Comment");
      extra.Open = false;
      break;
    case "square":
    case "circle":
      rect = [a.rect.x, a.rect.y, a.rect.x + a.rect.width, a.rect.y + a.rect.height];
      extra.BS = ctx.obj({ W: a.borderWidth ?? 2, S: "S" });
      break;
    case "ink": {
      const all = a.strokes.flat();
      if (!all.length) throw new TakiError("INVALID_FILE", "emptyInk");
      rect = bbox(all, (a.borderWidth ?? 2) + 1);
      extra.InkList = ctx.obj(a.strokes.map((s) => ctx.obj(s.flatMap((p) => [p.x, p.y]))));
      extra.BS = ctx.obj({ W: a.borderWidth ?? 2, S: "S" });
      break;
    }
  }
  const color = a.color ?? defaultColor(a.type);
  const dict = ctx.obj({
    Type: "Annot",
    Subtype: SUBTYPE[a.type],
    Rect: rect,
    C: color,
    F: 4,
    M: PDFString.of(pdfDate()),
    P: page.ref,
  }) as PDFDict;
  for (const [k, v] of Object.entries(extra)) dict.set(PDFName.of(k), ctx.obj(v as never));
  if (a.opacity !== undefined) dict.set(PDFName.of("CA"), PDFNumber.of(a.opacity));
  if (a.contents) dict.set(PDFName.of("Contents"), PDFHexString.fromText(a.contents));
  if (a.author) dict.set(PDFName.of("T"), PDFHexString.fromText(a.author));
  const ap = appearance(doc, a, rect);
  if (ap) dict.set(PDFName.of("AP"), ctx.obj({ N: ap }));
  return ctx.register(dict);
}

export async function addAnnotations(bytes: Uint8Array, annots: Annotation[]): Promise<PdfOpResult> {
  const doc = await load(bytes);
  const pages = doc.getPages();
  for (const a of annots) {
    const page = pages[a.page];
    if (!page) throw new TakiError("INVALID_FILE", `pageIndex:${a.page}`);
    page.node.addAnnot(buildAnnot(doc, page, a));
  }
  return { bytes: await save(doc), warnings: warningsFor(doc, "mutate") };
}

function decodeText(v: unknown): string | undefined {
  if (v instanceof PDFHexString || v instanceof PDFString) return v.decodeText();
  return undefined;
}

export async function listAnnotations(bytes: Uint8Array): Promise<ExistingAnnotation[]> {
  const doc = await load(bytes);
  const out: ExistingAnnotation[] = [];
  doc.getPages().forEach((p, pi) => {
    const annots = p.node.Annots();
    if (!annots) return;
    for (let i = 0; i < annots.size(); i++) {
      const d = annots.lookup(i);
      if (!(d instanceof PDFDict)) continue;
      const st = d.lookupMaybe(PDFName.of("Subtype"), PDFName)?.asString().slice(1) ?? "?";
      const r = d.lookupMaybe(PDFName.of("Rect"), PDFArray);
      const rect = (r ? r.asArray().map((x) => (x instanceof PDFNumber ? x.asNumber() : 0)) : [0, 0, 0, 0]) as [number, number, number, number];
      out.push({ page: pi, index: i, subtype: st, contents: decodeText(d.lookup(PDFName.of("Contents"))), rect });
    }
  });
  return out;
}

/** Xóa annotation đánh dấu (không xóa widget form/link). */
export async function removeAnnotations(bytes: Uint8Array, targets: { page: number; index: number }[]): Promise<PdfOpResult> {
  const doc = await load(bytes);
  const pages = doc.getPages();
  const byPage = new Map<number, number[]>();
  for (const t of targets) byPage.set(t.page, [...(byPage.get(t.page) ?? []), t.index]);
  for (const [pi, idx] of byPage) {
    const annots = pages[pi]?.node.Annots();
    if (!annots) continue;
    // Gom phần tử cần xóa (kèm Popup đi theo ghi chú) rồi lọc theo danh tính — không lệch chỉ số.
    const drop = new Set<string>();
    const keyOf = (v: unknown) => (v instanceof PDFRef ? v.toString() : v);
    const dropObj = new Set<unknown>();
    for (const i of new Set(idx)) {
      if (i < 0 || i >= annots.size()) continue;
      const d = annots.lookup(i);
      const st = d instanceof PDFDict ? d.lookupMaybe(PDFName.of("Subtype"), PDFName)?.asString() : undefined;
      if (st === "/Widget" || st === "/Link") continue;
      const raw = annots.get(i);
      if (raw instanceof PDFRef) drop.add(raw.toString());
      else dropObj.add(raw);
      const popup = d instanceof PDFDict ? d.get(PDFName.of("Popup")) : undefined;
      if (popup instanceof PDFRef) drop.add(popup.toString());
    }
    for (let i = annots.size() - 1; i >= 0; i--) {
      const raw = annots.get(i);
      const k = keyOf(raw);
      if ((typeof k === "string" && drop.has(k)) || dropObj.has(raw)) annots.remove(i);
    }
  }
  return { bytes: await save(doc), warnings: warningsFor(doc, "mutate") };
}

/** Thao tác trang chờ áp dụng, dùng chung UI và CLI. */
export type PageOp =
  | { kind: "rotate"; pages: number[]; deg: number }
  | { kind: "delete"; pages: number[] }
  | { kind: "reorder"; order: number[] }
  | { kind: "append"; bytes: Uint8Array };

export async function applyPageOps(bytes: Uint8Array, ops: PageOp[]): Promise<PdfOpResult> {
  let cur = bytes;
  const warnings = new Set<PdfWarning>();
  for (const op of ops) {
    let r: PdfOpResult;
    if (op.kind === "rotate") r = await rotatePages(cur, op.pages, op.deg);
    else if (op.kind === "delete") r = await deletePages(cur, op.pages);
    else if (op.kind === "reorder") r = await reorderPages(cur, op.order);
    else r = await mergePdfs([cur, op.bytes]);
    cur = r.bytes;
    r.warnings.forEach((w) => warnings.add(w));
  }
  return { bytes: cur, warnings: [...warnings] };
}

export * from "./forms";
export * from "./redact";
export * from "./image";
export * from "./textlayout";
export * from "./ocr-result";
export * from "./ocr-layer";
export * from "./images";
export * from "./ocr-orient";
export * from "./content";
export * from "./edit";
export * from "./deskew";
export * from "./tiff";
