import { PDFArray, PDFDict, PDFDocument, PDFName, PDFRef, PDFStream, degrees } from "pdf-lib";
import { TakiError } from "@taki/core";
import type { PdfOpResult, PdfWarning } from "./index";

/**
 * Che dữ liệu thật (PDF-06): trang có vùng che được thay bằng ẢNH đã tô đen (do renderer dựng bằng pdf.js ở ~200 dpi).
 * Kết quả: chữ, vector và ảnh gốc của trang đó không còn trong tệp; trang không còn chọn/tìm được chữ.
 * Không bao giờ chỉ thêm chú thích màu đen. Chú thích, liên kết và trường biểu mẫu nằm trên trang bị thay cũng bị bỏ.
 */
export interface RasterPage {
  /** Chỉ số trang (0-based) trong tài liệu gốc. */
  index: number;
  /** PNG hoặc JPEG đã tô đen vùng che, dựng theo hướng HIỂN THỊ (đã áp /Rotate). */
  image: Uint8Array;
  mime: "image/png" | "image/jpeg";
}

async function loadDoc(bytes: Uint8Array): Promise<PDFDocument> {
  let doc: PDFDocument;
  try {
    doc = await PDFDocument.load(bytes.slice(), { ignoreEncryption: true, updateMetadata: false });
  } catch (e) {
    throw new TakiError("INVALID_FILE", "pdf", { cause: e });
  }
  if (doc.isEncrypted) throw new TakiError("PASSWORD_REQUIRED");
  return doc;
}

/** Kích thước hiển thị của trang (đã tính /Rotate). */
export function displaySize(width: number, height: number, rotation: number): { width: number; height: number } {
  return rotation % 180 === 0 ? { width, height } : { width: height, height: width };
}

/** Liên kết nội bộ (Dest hoặc hành động không phải URI) có thể kéo theo trang khác khi sao chép. */
function isInternalOrActiveLink(a: PDFDict): boolean {
  if (a.get(PDFName.of("Dest"))) return true;
  const act = a.lookupMaybe(PDFName.of("A"), PDFDict);
  if (!act) return false;
  const s = act.lookupMaybe(PDFName.of("S"), PDFName)?.asString();
  return s !== "/URI";
}

/**
 * Làm sạch một trang được GIỮ trước khi sao chép sang tài liệu mới, để copyPages không kéo theo đối tượng
 * của trang bị che (qua /P, /IRT, /Popup, /Parent của widget → trường → widget khác → trang gốc, /Dest…).
 */
function sanitizeKeptPage(page: PDFDict, warnings: PdfWarning[]): void {
  // Các khóa trang có thể trỏ sang trang/cấu trúc khác.
  for (const k of ["B", "StructParents", "PieceInfo", "AA", "Thumb"]) page.delete(PDFName.of(k));
  const annots = page.lookupMaybe(PDFName.of("Annots"), PDFArray);
  if (!annots) return;
  const keepRefs = new Set<string>();
  const items: { ref: unknown; dict: PDFDict }[] = [];
  for (let j = 0; j < annots.size(); j++) {
    const raw = annots.get(j);
    const a = annots.lookup(j);
    if (a instanceof PDFDict) items.push({ ref: raw, dict: a });
  }
  const kept: unknown[] = [];
  for (const { ref, dict } of items) {
    const sub = dict.lookupMaybe(PDFName.of("Subtype"), PDFName)?.asString();
    if (sub === "/Widget") {
      if (!warnings.includes("formMayBeLost")) warnings.push("formMayBeLost");
      continue; // gỡ toàn bộ widget: trường biểu mẫu có thể nối tới widget trên trang bị che
    }
    if (sub === "/Link" && isInternalOrActiveLink(dict)) {
      if (!warnings.includes("linksRemoved")) warnings.push("linksRemoved");
      continue;
    }
    kept.push(ref);
    keepRefs.add(String(ref));
  }
  for (const { ref, dict } of items) {
    if (!keepRefs.has(String(ref))) continue;
    dict.delete(PDFName.of("P"));
    dict.delete(PDFName.of("AA"));
    dict.delete(PDFName.of("StructParent"));
    for (const k of ["IRT", "Popup", "Parent"]) {
      const v = dict.get(PDFName.of(k));
      if (v && !keepRefs.has(String(v))) dict.delete(PDFName.of(k));
    }
    // Hành động không phải URI (GoTo, Launch, JavaScript…) bị bỏ; URI giữ nguyên.
    const act = dict.lookupMaybe(PDFName.of("A"), PDFDict);
    if (act && act.lookupMaybe(PDFName.of("S"), PDFName)?.asString() !== "/URI") dict.delete(PDFName.of("A"));
  }
  page.set(PDFName.of("Annots"), page.context.obj(kept as never));
}

/** Xóa mọi đối tượng gián tiếp không còn được tham chiếu từ trailer (pdf-lib ghi cả đối tượng mồ côi). */
function collectGarbage(doc: PDFDocument): void {
  const ctx = doc.context;
  const seen = new Set<string>();
  const stack: unknown[] = [ctx.trailerInfo.Root, ctx.trailerInfo.Info].filter(Boolean);
  while (stack.length) {
    const o = stack.pop();
    if (o instanceof PDFRef) {
      const key = o.toString();
      if (seen.has(key)) continue;
      seen.add(key);
      stack.push(ctx.lookup(o));
    } else if (o instanceof PDFDict) {
      for (const [, v] of o.entries()) stack.push(v);
    } else if (o instanceof PDFArray) {
      for (let i = 0; i < o.size(); i++) stack.push(o.get(i));
    } else if (o instanceof PDFStream) {
      for (const [, v] of o.dict.entries()) stack.push(v);
    }
  }
  for (const [ref] of ctx.enumerateIndirectObjects()) if (!seen.has(ref.toString())) ctx.delete(ref);
}

/** Đảm bảo tệp ra không chứa trang nào ngoài cây trang (dấu hiệu rò rỉ trang bị che). */
function assertNoOrphanPages(doc: PDFDocument): void {
  const inTree = new Set(doc.getPages().map((p) => p.ref.toString()));
  for (const [ref, obj] of doc.context.enumerateIndirectObjects()) {
    if (obj instanceof PDFDict && obj.lookupMaybe(PDFName.of("Type"), PDFName)?.asString() === "/Page" && !inTree.has(ref.toString())) {
      throw new TakiError("PROCESS_FAILED", "redactOrphanPage");
    }
  }
}

export async function replacePagesWithImages(bytes: Uint8Array, pages: RasterPage[]): Promise<PdfOpResult> {
  const src = await loadDoc(bytes);
  const out = await PDFDocument.create();
  out.setProducer("TAKI Office Việt");
  // Không chép tiêu đề, tác giả, XMP: có thể chứa chính nội dung bị che.
  const map = new Map(pages.map((p) => [p.index, p]));
  const n = src.getPageCount();
  for (const p of pages) if (!Number.isInteger(p.index) || p.index < 0 || p.index >= n) throw new TakiError("INVALID_FILE", `pageIndex:${p.index}`);
  const warnings: PdfWarning[] = [];
  const acro = src.catalog.lookupMaybe(PDFName.of("AcroForm"), PDFDict);
  const fields = acro?.lookupMaybe(PDFName.of("Fields"), PDFArray);
  if (fields && fields.size() && !warnings.includes("formMayBeLost")) warnings.push("formMayBeLost");
  if (src.catalog.lookupMaybe(PDFName.of("Outlines"), PDFDict)) warnings.push("outlineMayBeLost");
  const keep = [...Array(n).keys()].filter((i) => !map.has(i));
  for (const i of keep) sanitizeKeptPage(src.getPage(i).node, warnings);
  const copied = keep.length ? await out.copyPages(src, keep) : [];
  let k = 0;
  for (let i = 0; i < n; i++) {
    const r = map.get(i);
    if (!r) {
      out.addPage(copied[k++]);
      continue;
    }
    const sp = src.getPage(i);
    // pdf.js dựng theo CropBox → trang ảnh dùng đúng kích thước CropBox (không phải MediaBox).
    const crop = sp.getCropBox();
    const disp = displaySize(crop.width, crop.height, sp.getRotation().angle);
    const img = r.mime === "image/png" ? await out.embedPng(r.image) : await out.embedJpg(r.image);
    const np = out.addPage([disp.width, disp.height]);
    np.drawImage(img, { x: 0, y: 0, width: disp.width, height: disp.height });
    np.setRotation(degrees(0));
  }
  collectGarbage(out);
  assertNoOrphanPages(out);
  return { bytes: await out.save({ useObjectStreams: false }), warnings };
}

/** Kiểm tra chữ còn trong trang (dùng cho test/kiểm tra sau che): trả các chuỗi thô trong content stream đã giải nén. */
export async function pageHasImageOnly(bytes: Uint8Array, index: number): Promise<boolean> {
  const doc = await loadDoc(bytes);
  const page = doc.getPage(index);
  const res = page.node.Resources();
  const fonts = res?.lookupMaybe(PDFName.of("Font"), PDFDict);
  return !fonts || fonts.keys().length === 0;
}
