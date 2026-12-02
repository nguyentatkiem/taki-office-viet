import { PDFArray, PDFDict, PDFDocument, PDFName, degrees } from "pdf-lib";
import { TakiError } from "@taki/core";
import type { PdfOpResult, PdfWarning } from "./index";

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
  const img = mime === "image/png" ? await doc.embedPng(image) : await doc.embedJpg(image);
  const p = doc.getPage(page);
  const rot = p.getRotation().angle % 360;
  // Ảnh hiển thị thẳng đứng trên trang đã xoay: xoay ngược ảnh quanh góc rect.
  if (rot === 0) p.drawImage(img, rect);
  else if (rot === 90) p.drawImage(img, { x: rect.x + rect.width, y: rect.y, width: rect.height, height: rect.width, rotate: degrees(90) });
  else if (rot === 180) p.drawImage(img, { x: rect.x + rect.width, y: rect.y + rect.height, width: rect.width, height: rect.height, rotate: degrees(180) });
  else p.drawImage(img, { x: rect.x, y: rect.y + rect.height, width: rect.height, height: rect.width, rotate: degrees(270) });
  const warnings: PdfWarning[] = [];
  const acro = doc.catalog.lookupMaybe(PDFName.of("AcroForm"), PDFDict);
  if (acro && /\/FT\s*\/Sig/.test(String(acro.lookupMaybe(PDFName.of("Fields"), PDFArray) ? fieldsText(acro) : ""))) warnings.push("signatureInvalidated");
  return { bytes: await doc.save({ useObjectStreams: false }), warnings };
}

function fieldsText(acro: PDFDict): string {
  const out: string[] = [];
  const walk = (arr: PDFArray | undefined) => {
    if (!arr) return;
    for (let i = 0; i < arr.size(); i++) {
      const f = arr.lookup(i);
      if (!(f instanceof PDFDict)) continue;
      const ft = f.lookupMaybe(PDFName.of("FT"), PDFName);
      if (ft) out.push(`/FT ${ft.asString()}`);
      walk(f.lookupMaybe(PDFName.of("Kids"), PDFArray));
    }
  };
  walk(acro.lookupMaybe(PDFName.of("Fields"), PDFArray));
  return out.join(" ");
}
