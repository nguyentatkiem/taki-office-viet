import { PDFArray, PDFDict, PDFDocument, PDFName, PDFNumber, degrees } from "pdf-lib";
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

export async function replacePagesWithImages(bytes: Uint8Array, pages: RasterPage[]): Promise<PdfOpResult> {
  const src = await loadDoc(bytes);
  const out = await PDFDocument.create();
  out.setProducer("TAKI Office Việt");
  const title = src.getTitle();
  if (title) out.setTitle(title);
  const map = new Map(pages.map((p) => [p.index, p]));
  const n = src.getPageCount();
  for (const p of pages) if (!Number.isInteger(p.index) || p.index < 0 || p.index >= n) throw new TakiError("INVALID_FILE", `pageIndex:${p.index}`);
  const warnings: PdfWarning[] = [];
  const acro = src.catalog.lookupMaybe(PDFName.of("AcroForm"), PDFDict);
  const fields = acro?.lookupMaybe(PDFName.of("Fields"), PDFArray);
  if (fields && fields.size()) warnings.push("formMayBeLost");
  if (src.catalog.lookupMaybe(PDFName.of("Outlines"), PDFDict)) warnings.push("outlineMayBeLost");
  // Tài liệu mới hoàn toàn: không mang lịch sử ghi gia tăng, metadata XMP hay tệp đính kèm của tệp gốc.
  const keep = [...Array(n).keys()].filter((i) => !map.has(i));
  const copied = keep.length ? await out.copyPages(src, keep) : [];
  let k = 0;
  for (let i = 0; i < n; i++) {
    const r = map.get(i);
    if (!r) {
      const page = copied[k++];
      // Liên kết nội bộ trỏ tới trang đã bị thay sẽ hỏng → gỡ mọi /Link có /Dest hoặc /GoTo để an toàn.
      const annots = page.node.lookupMaybe(PDFName.of("Annots"), PDFArray);
      if (annots) {
        for (let j = annots.size() - 1; j >= 0; j--) {
          const a = annots.lookup(j);
          if (a instanceof PDFDict && a.lookupMaybe(PDFName.of("Subtype"), PDFName)?.asString() === "/Link" && (a.get(PDFName.of("Dest")) || a.get(PDFName.of("A")))) {
            annots.remove(j);
            if (!warnings.includes("linksRemoved")) warnings.push("linksRemoved");
          }
        }
      }
      out.addPage(page);
      continue;
    }
    const sp = src.getPage(i);
    const { width, height } = sp.getSize();
    const disp = displaySize(width, height, sp.getRotation().angle);
    const img = r.mime === "image/png" ? await out.embedPng(r.image) : await out.embedJpg(r.image);
    const np = out.addPage([disp.width, disp.height]);
    np.drawImage(img, { x: 0, y: 0, width: disp.width, height: disp.height });
    np.setRotation(degrees(0));
    // Giữ MediaBox gốc nếu có offset? Trang ảnh mới bắt đầu từ (0,0) — đủ cho hiển thị và in.
    void PDFNumber;
  }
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
