/**
 * Chuẩn hóa kết quả OCR (PDF-05). Độ tin cậy lấy NGUYÊN từ engine (tesseract trả 0–100 cho từng từ);
 * không tự tính hay hiển thị phần trăm khi engine không trả.
 */
export interface OcrWord {
  text: string;
  /** Độ tin cậy do engine trả (0–100); undefined nếu engine không cung cấp. */
  confidence?: number;
  bbox?: { x0: number; y0: number; x1: number; y1: number };
}

export interface OcrPage {
  page: number;
  text: string;
  words: OcrWord[];
  /** Từ có độ tin cậy dưới ngưỡng — đánh dấu "cần kiểm tra". */
  lowConfidence: OcrWord[];
  /** Độ tin cậy trung bình do engine trả cho trang (undefined nếu không có). */
  meanConfidence?: number;
}

export const LOW_CONFIDENCE = 60;

interface TessLike {
  text?: string;
  confidence?: number;
  words?: { text: string; confidence?: number; bbox?: { x0: number; y0: number; x1: number; y1: number } }[];
  blocks?: { paragraphs?: { lines?: { words?: { text: string; confidence?: number; bbox?: { x0: number; y0: number; x1: number; y1: number } }[] }[] }[] }[] | null;
}

/** Nhận `data` từ tesseract.js recognize(); hỗ trợ cả dạng words phẳng (v4) và blocks lồng (v5). */
export function normalizeOcr(page: number, data: TessLike, threshold = LOW_CONFIDENCE): OcrPage {
  let words = data.words ?? [];
  if (!words.length && data.blocks) {
    words = data.blocks.flatMap((b) => (b.paragraphs ?? []).flatMap((p) => (p.lines ?? []).flatMap((l) => l.words ?? [])));
  }
  const ws: OcrWord[] = words
    .filter((w) => w.text && w.text.trim())
    .map((w) => ({ text: w.text.normalize("NFC"), confidence: typeof w.confidence === "number" ? w.confidence : undefined, bbox: w.bbox }));
  const text = (data.text ?? ws.map((w) => w.text).join(" ")).normalize("NFC").replace(/[ \t]+\n/g, "\n").trim();
  return {
    page,
    text,
    words: ws,
    lowConfidence: ws.filter((w) => w.confidence !== undefined && w.confidence < threshold),
    meanConfidence: typeof data.confidence === "number" ? data.confidence : undefined,
  };
}

/** Ngôn ngữ OCR có sẵn offline trong bản build. */
export const OCR_LANGS: { code: string; label: string }[] = [
  { code: "vie", label: "Tiếng Việt" },
  { code: "eng", label: "English" },
  { code: "vie+eng", label: "Việt + Anh" },
];
