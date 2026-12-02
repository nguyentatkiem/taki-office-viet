import { PDFArray, PDFDict, PDFDocument, PDFName, concatTransformationMatrix, degrees, drawObject, popGraphicsState, pushGraphicsState } from "pdf-lib";
import { TakiError } from "@taki/core";
import type { PdfOpResult, PdfWarning } from "./index";
import { embedImageSafely, sniffImage } from "./images";

/**
 * Đặt ảnh lên trang (chữ ký ảnh, con dấu ảnh). Đây KHÔNG phải chữ ký số: không có chứng thư, không xác thực người ký.
 * rect theo tọa độ PDF của trang (gốc dưới-trái, chưa xoay).
 */
export async function placeImage(
  bytes: Uint8Array,
  page: number,
  rect: { x: number; y: number; width: number; height: number },
  image: Uint8Array,
  mime: "image/png" | "image/jpeg",
): Promise<PdfOpResult> {
  let doc: PDFDocument;
  try {
    doc = await PDFDocument.load(bytes.slice(), { ignoreEncryption: true, updateMetadata: false });
  } catch (e) {
    throw new TakiError("INVALID_FILE", "pdf", { cause: e });
  }
  if (doc.isEncrypted) throw new TakiError("PASSWORD_REQUIRED");
  if (!Number.isInteger(page) || page < 0 || page >= doc.getPageCount()) throw new TakiError("INVALID_FILE", `pageIndex:${page}`);
  // Cùng lớp kiểm như ảnh → PDF: cấu trúc chặt, giới hạn điểm ảnh, xác thực dữ liệu nén, đối chiếu kích thước.
  if (sniffImage(image) !== (mime === "image/png" ? "png" : "jpeg")) throw new TakiError("INVALID_FILE", "image.mime");
  const emb = await embedImageSafely(doc, image, { decodedBudget: 50_000_000 });
  const img = { ref: emb.ref, width: emb.width, height: emb.height };
  const draw = (p: ReturnType<PDFDocument["getPage"]>, o: { x: number; y: number; width: number; height: number; rotate?: ReturnType<typeof degrees> }) => {
    const name = p.node.newXObject("Sig", img.ref);
    const r = ((o.rotate?.angle ?? 0) * Math.PI) / 180;
    const cos = Math.cos(r), sin = Math.sin(r);
    p.pushOperators(pushGraphicsState(), concatTransformationMatrix(o.width * cos, o.width * sin, -o.height * sin, o.height * cos, o.x, o.y), drawObject(name), popGraphicsState());
  };
  const p = doc.getPage(page);
  const rot = p.getRotation().angle % 360;
  // Ảnh hiển thị thẳng đứng trên trang đã xoay: xoay ngược ảnh quanh góc rect.
  if (rot === 0) draw(p, rect);
  else if (rot === 90) draw(p, { x: rect.x + rect.width, y: rect.y, width: rect.height, height: rect.width, rotate: degrees(90) });
  else if (rot === 180) draw(p, { x: rect.x + rect.width, y: rect.y + rect.height, width: rect.width, height: rect.height, rotate: degrees(180) });
  else draw(p, { x: rect.x, y: rect.y + rect.height, width: rect.height, height: rect.width, rotate: degrees(270) });
  const warnings: PdfWarning[] = [];
  const acro = doc.catalog.lookupMaybe(PDFName.of("AcroForm"), PDFDict);
  if (acro && /\/FT\s*\/Sig/.test(String(acro.lookupMaybe(PDFName.of("Fields"), PDFArray) ? fieldsText(acro) : ""))) warnings.push("signatureInvalidated");
  return { bytes: await doc.save({ useObjectStreams: false }), warnings };
}

function fieldsText(acro: PDFDict): string {
  const out: string[] = [];
  const seen = new Set<PDFDict>();
  const walk = (arr: PDFArray | undefined, depth = 0) => {
    if (!arr || depth > 64) return;
    for (let i = 0; i < arr.size(); i++) {
      const f = arr.lookup(i);
      if (!(f instanceof PDFDict) || seen.has(f)) continue;
      seen.add(f);
      const ft = f.lookupMaybe(PDFName.of("FT"), PDFName);
      if (ft) out.push(`/FT ${ft.asString()}`);
      walk(f.lookupMaybe(PDFName.of("Kids"), PDFArray), depth + 1);
    }
  };
  walk(acro.lookupMaybe(PDFName.of("Fields"), PDFArray));
  return out.join(" ");
}
