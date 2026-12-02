import { useEffect, useMemo, useRef, useState } from "react";
import { TakiError, stripExt } from "@taki/core";
import { exportDocx } from "@taki/docx-engine";
import {
  addOcrTextLayer,
  bboxThrough,
  shouldDeskew,
  skewToOriginal,
  composeAffine,
  invertAffine,
  rotatedToOriginal,
  uprightLooksGood,
  type Orientation,
  ocrLayerPreflight,
  ocrLayerWords,
  MAX_WORDS_PER_PAGE,
  type Affine,
  type OcrLayerPage,
  groupLines,
  groupParagraphs,
  OCR_LANGS,
  paragraphsToHtml,
  paragraphsToMarkdown,
  plainTextToParagraphs,
  type OcrPage,
  type Paragraph,
  type TextItem,
} from "@taki/pdf-ops";
import { Banner, Button, Icon, ToolButton, escapeHtml, type EditorHost } from "@taki/ui";
import { OcrSession, detectOrientation, estimateSkewOf, ocrLayerFont, rotateArbitrary, rotateCanvas } from "./ocr";
import { rasterize, type PDFDocumentProxy, type PageSize, type PdfPermissions } from "./pdfjs";

type Mode = "ocr" | "convert";
type Range = "all" | "current" | "notext" | "custom";
type Out = "docx" | "md" | "txt" | "pdf";

const OCR_DPI = 200;
/** Ảnh OCR tối đa ~40 triệu điểm ảnh: trang khổ lớn (ảnh chụp, bản vẽ) được dựng ở dpi thấp hơn. */
const OCR_MAX_PIXELS = 40_000_000;
/** Ảnh trang làm thẳng → JPEG (chất lượng 0,9) để thay ảnh trong bản sao. */
function canvasToJpeg(c: HTMLCanvasElement): Promise<Uint8Array> {
  return new Promise((resolve, reject) =>
    c.toBlob((b) => (b ? b.arrayBuffer().then((ab) => resolve(new Uint8Array(ab)), reject) : reject(new Error("toBlob"))), "image/jpeg", 0.9),
  );
}

export function ocrDpi(size: { width: number; height: number } | undefined): number {
  if (!size || !(size.width > 0) || !(size.height > 0)) return OCR_DPI;
  const px = (size.width / 72) * (size.height / 72) * OCR_DPI * OCR_DPI;
  return px <= OCR_MAX_PIXELS ? OCR_DPI : Math.max(36, Math.floor(OCR_DPI * Math.sqrt(OCR_MAX_PIXELS / px)));
}

/** "1-3,5" → chỉ số 0-based, lỗi trả null. */
export function parseRange(spec: string, n: number): number[] | null {
  const out = new Set<number>();
  for (const part of spec.split(",").map((s) => s.trim()).filter(Boolean)) {
    const m = /^(\d+)(?:\s*-\s*(\d+))?$/.exec(part);
    if (!m) return null;
    const a = Number(m[1]);
    const b = m[2] ? Number(m[2]) : a;
    for (let i = Math.min(a, b); i <= Math.max(a, b); i++) {
      if (i < 1 || i > n) return null;
      out.add(i - 1);
    }
  }
  return out.size ? [...out].sort((x, y) => x - y) : null;
}

function u8(text: string): Uint8Array {
  return new TextEncoder().encode(text);
}

/** UI-14 · OCR và chuyển đổi PDF. Không sửa tệp PDF; kết quả luôn là tệp mới qua hộp thoại Lưu. */
export function OcrView({ pdf, sizes, current, fileName, noTextPages, perms, host, onClose, initialMode, getBytes, encrypted }: {
  initialMode?: Mode;
  /** Bytes PDF hiện tại (để ghép lớp chữ OCR thành bản sao tìm kiếm được). */
  getBytes?: () => Uint8Array | null;
  encrypted?: boolean;
  pdf: PDFDocumentProxy;
  sizes: PageSize[];
  current: number;
  fileName: string;
  noTextPages: Set<number>;
  perms: PdfPermissions;
  host: EditorHost;
  onClose: () => void;
}) {
  const n = sizes.length;
  const [mode, setMode] = useState<Mode>(initialMode ?? (noTextPages.size ? "ocr" : "convert"));
  const [lang, setLang] = useState("vie");
  const [range, setRange] = useState<Range>(noTextPages.size ? "notext" : "all");
  const [custom, setCustom] = useState("");
  const [out, setOut] = useState<Out>("docx");
  const [running, setRunning] = useState(false);
  const [progress, setProgress] = useState<{ label: string; value: number } | null>(null);
  const [results, setResults] = useState<OcrPage[]>([]);
  /** Ma trận ảnh OCR → không gian PDF của từng trang (nghịch đảo viewport của pdf.js lúc dựng ảnh). */
  const xforms = useRef<Record<number, Affine>>({});
  /** Hướng chữ đã dò của từng trang (góc xoay ảnh theo chiều kim đồng hồ) và kích thước ảnh OCR gốc. */
  const orient = useRef<
    Record<
      number,
      {
        deg: Orientation;
        w: number;
        h: number;
        dpi: number;
        /** Góc chỉnh nghiêng (độ, chiều kim đồng hồ) đã áp lên ảnh trước OCR; 0 = không chỉnh. */
        skew: number;
        /** Ảnh đã đưa vào OCR → ảnh trang như hiển thị (điểm ảnh). */
        toOrig: Affine;
        /** Ảnh trang (điểm ảnh) → không gian PDF. */
        pxToPdf: Affine;
        /** Kích thước ảnh sau xoay 90° (trước chỉnh nghiêng) và ảnh đã chỉnh nghiêng (mở rộng khung). */
        baseW: number;
        baseH: number;
        imgW: number;
        imgH: number;
      }
    >
  >({});
  const [deskew, setDeskew] = useState(true);
  const [straightenSaved, setStraightenSaved] = useState(false);
  const [deskewedCount, setDeskewedCount] = useState(0);
  const [autoOrient, setAutoOrient] = useState(true);
  const [rotateSaved, setRotateSaved] = useState(false);
  const [rotatedCount, setRotatedCount] = useState(0);
  const [reocrText, setReocrText] = useState(false);
  const [saving, setSaving] = useState(false);
  const [stale, setStale] = useState(false);
  const [edited, setEdited] = useState<Record<number, string>>({});
  const [converted, setConverted] = useState<{ page: number; paras: Paragraph[]; empty: boolean }[]>([]);
  const [view, setView] = useState(0);
  const [zoom, setZoom] = useState(0.6);
  const [error, setError] = useState<string | null>(null);
  const session = useRef<OcrSession | null>(null);
  const preview = useRef<HTMLCanvasElement>(null);
  const [previewBox, setPreviewBox] = useState<{ w: number; h: number }>({ w: 0, h: 0 });

  const pages = useMemo(() => {
    if (range === "all") return [...Array(n).keys()];
    if (range === "current") return [current];
    if (range === "notext") return [...noTextPages].sort((a, b) => a - b);
    return parseRange(custom, n) ?? [];
  }, [range, custom, n, current, noTextPages]);

  useEffect(() => () => session.current?.cancel(), []);
  // Tài liệu đổi (Hoàn tác/Làm lại, thao tác khác) khi đang mở OCR: kết quả cũ không còn khớp trang → bỏ.
  const firstPdf = useRef(pdf);
  useEffect(() => {
    if (firstPdf.current === pdf) return;
    firstPdf.current = pdf;
    session.current?.cancel();
    setResults([]);
    setEdited({});
    setConverted([]);
    xforms.current = {};
    orient.current = {};
    setRotatedCount(0);
    setDeskewedCount(0);
    setStale(true);
  }, [pdf]);
  useEffect(() => {
    host.setStatus(running ? progress?.label ?? "Đang xử lý…" : mode === "ocr" ? `OCR · ${results.length} trang đã nhận dạng` : `PDF sang Word · ${converted.length} trang`);
  }, [host, running, progress, mode, results.length, converted.length]);

  // Ảnh trang đang xem (bên trái) + khung các từ có độ tin cậy thấp.
  const shownPage = mode === "ocr" ? results[view]?.page ?? pages[0] ?? current : converted[view]?.page ?? pages[0] ?? current;
  useEffect(() => {
    let dead = false;
    (async () => {
      if (shownPage === undefined || !preview.current) return;
      const { canvas } = await rasterize(pdf, shownPage, 72 * zoom * 2);
      if (dead || !preview.current) return;
      const c = preview.current;
      c.width = canvas.width;
      c.height = canvas.height;
      c.style.width = `${canvas.width / 2}px`;
      c.style.height = `${canvas.height / 2}px`;
      c.getContext("2d")!.drawImage(canvas, 0, 0);
      setPreviewBox({ w: canvas.width / 2, h: canvas.height / 2 });
    })().catch(() => undefined);
    return () => {
      dead = true;
    };
  }, [pdf, shownPage, zoom]);

  const copyBlocked = !perms.copy ? "Tệp không cho phép sao chép nội dung (quyền của PDF) — không trích chữ/OCR để xuất." : undefined;

  const runOcr = async () => {
    if (!pages.length) return setError("Phạm vi trang không hợp lệ (ví dụ: 1-3, 5).");
    setError(null);
    setRunning(true);
    setResults([]);
    setEdited({});
    setStale(false);
    setView(0);
    setRotatedCount(0);
    setDeskewedCount(0);
    orient.current = {};
    let rotated = 0;
    let deskewed = 0;
    const s = new OcrSession(lang, (p) => setProgress((cur) => ({ label: cur?.label.startsWith("Trang") ? cur.label : statusLabel(p.status), value: p.progress })));
    session.current = s;
    const done: OcrPage[] = [];
    try {
      setProgress({ label: "Đang nạp bộ nhận dạng…", value: 0 });
      await s.start();
      for (let k = 0; k < pages.length; k++) {
        if (s.isCancelled) throw new TakiError("CANCELED");
        setProgress({ label: `Trang ${pages[k] + 1} (${k + 1}/${pages.length})`, value: k / pages.length });
        // Dựng ảnh không kèm chú thích/giá trị biểu mẫu: chỉ nội dung trang được nhận dạng vào lớp chữ.
        const dpi = ocrDpi(sizes[pages[k]]);
        const { canvas, viewport } = await rasterize(pdf, pages[k], dpi, { annotations: false });
        // Chỉnh nghiêng nhỏ (±15°, ước lượng trong Web Worker) TRƯỚC khi nhận dạng — chữ nghiêng làm OCR đọc kém.
        const straighten = async (base: HTMLCanvasElement): Promise<{ img: HTMLCanvasElement; skew: number }> => {
          if (!deskew) return { img: base, skew: 0 };
          setProgress({ label: `Trang ${pages[k] + 1}: đang dò độ nghiêng…`, value: k / pages.length });
          const e = await estimateSkewOf(base);
          if (s.isCancelled) throw new TakiError("CANCELED");
          return shouldDeskew(e) ? { img: rotateArbitrary(base, e.angle), skew: e.angle } : { img: base, skew: 0 };
        };
        let base = canvas;
        let { img, skew } = await straighten(base);
        // recognize() tự ném CANCELED nếu đã hủy trong lúc dựng ảnh trang.
        let r = await s.recognize(pages[k], img);
        let deg: Orientation = 0;
        // Trang scan nằm ngang/ngược (không có /Rotate): kết quả 0° kém → dò hướng trên ảnh thu nhỏ rồi nhận dạng lại.
        if (autoOrient && !uprightLooksGood(r)) {
          setProgress({ label: `Trang ${pages[k] + 1}: đang dò hướng chữ…`, value: k / pages.length });
          deg = (await detectOrientation(s, pages[k], canvas, r)).deg;
          if (deg) {
            base = rotateCanvas(canvas, deg);
            ({ img, skew } = await straighten(base));
            setProgress({ label: `Trang ${pages[k] + 1}: nhận dạng lại sau khi xoay ${deg}°`, value: k / pages.length });
            r = await s.recognize(pages[k], img);
            rotated++;
          }
        }
        if (skew) deskewed++;
        // Ảnh đã chỉnh nghiêng → ảnh đã xoay 90° → ảnh gốc → không gian PDF: lớp chữ khớp trang đúng như đang hiển thị.
        const toBase: Affine = skew ? skewToOriginal(skew, base.width, base.height, img.width, img.height) : [1, 0, 0, 1, 0, 0];
        const toOrig = composeAffine(rotatedToOriginal(deg, canvas.width, canvas.height), toBase);
        const pxToPdf = invertAffine(viewport.transform as Affine);
        xforms.current[pages[k]] = composeAffine(pxToPdf, toOrig);
        orient.current[pages[k]] = { deg, w: canvas.width, h: canvas.height, dpi, skew, toOrig, pxToPdf, baseW: base.width, baseH: base.height, imgW: img.width, imgH: img.height };
        done.push(r);
        setResults([...done]);
      }
      setRotatedCount(rotated);
      setDeskewedCount(deskewed);
      const notes = [rotated ? `${rotated} trang nằm ngang/ngược đã được tự xoay để đọc` : "", deskewed ? `${deskewed} trang nghiêng đã được chỉnh thẳng trước khi nhận dạng` : ""].filter(Boolean);
      host.notify(`Đã nhận dạng ${done.length} trang${notes.length ? ` (${notes.join("; ")})` : ""}. Hãy kiểm tra các từ được đánh dấu trước khi lưu.`, "success");
    } catch (e) {
      const code = s.isCancelled ? "CANCELED" : (e as { code?: string }).code;
      if (code === "CANCELED") {
        setResults([]);
        setEdited({});
        host.notify("Đã dừng OCR. Không có tệp nào được tạo.", "info");
      } else if (code === "OCR_UNAVAILABLE") setError("Không chạy được bộ nhận dạng OCR trên máy này (thiếu hoặc hỏng tài nguyên OCR đi kèm). PDF vẫn xem và trích trang bình thường.");
      else setError(`OCR thất bại: ${(e as Error).message}`);
    } finally {
      s.dispose();
      session.current = null;
      setRunning(false);
      setProgress(null);
    }
  };

  const runConvert = async () => {
    if (!pages.length) return setError("Phạm vi trang không hợp lệ (ví dụ: 1-3, 5).");
    setError(null);
    setRunning(true);
    try {
      const res: { page: number; paras: Paragraph[]; empty: boolean }[] = [];
      for (const i of pages) {
        setProgress({ label: `Đọc lớp chữ trang ${i + 1}`, value: res.length / pages.length });
        const page = await pdf.getPage(i + 1);
        const tc = await page.getTextContent();
        const styles = tc.styles as Record<string, { fontFamily?: string }>;
        const items: TextItem[] = [];
        for (const it of tc.items) {
          if (!("str" in it) || !it.str) continue;
          const [a, b, , d, e, f] = it.transform as number[];
          const h = Math.hypot(b, d) || Math.abs(d) || it.height || 10;
          const fam = `${it.fontName} ${styles[it.fontName]?.fontFamily ?? ""}`;
          items.push({ str: it.str, x: e, y: f, width: it.width || Math.abs(a) * it.str.length * 0.5, height: h, bold: /bold|black|heavy/i.test(fam) });
        }
        const paras = groupParagraphs(groupLines(items));
        res.push({ page: i, paras, empty: paras.length === 0 });
      }
      setConverted(res);
      setView(0);
    } catch (e) {
      setError(`Không đọc được lớp chữ: ${(e as Error).message}`);
    } finally {
      setRunning(false);
      setProgress(null);
    }
  };

  const ocrParas = (): Paragraph[][] => results.map((r) => plainTextToParagraphs(edited[r.page] ?? r.text));
  const outParas = (): Paragraph[][] => (mode === "ocr" ? ocrParas() : converted.map((c) => c.paras));
  useEffect(() => {
    if (mode === "convert" && out === "pdf") setOut("docx");
  }, [mode, out]);
  const hasOutput = mode === "ocr" ? results.length > 0 : converted.some((c) => !c.empty);

  const pdfBlocked = encrypted ? "PDF có mật khẩu — chưa hỗ trợ ghép lớp chữ OCR vào tệp mã hóa." : !getBytes ? "Không có dữ liệu PDF để ghép lớp chữ." : undefined;

  const saveSearchable = async () => {
    const src = getBytes?.();
    if (!src) return host.notify("PDF chưa sẵn sàng.", "error");
    // Kiểm lớp chữ trực tiếp trên từng trang: `noTextPages` chỉ biết các trang đã được dựng trên màn hình.
    const hasText = async (i: number) => {
      if (noTextPages.has(i)) return false;
      const tc = await (await pdf.getPage(i + 1)).getTextContent();
      return tc.items.some((it) => "str" in it && it.str.trim().length > 0);
    };
    const chosen: OcrPage[] = [];
    for (const r of results) if (reocrText || !(await hasText(r.page))) chosen.push(r);
    const skipped = results.length - chosen.length;
    if (!chosen.length) return host.notify("Các trang đã nhận dạng đều có sẵn lớp chữ. Đánh dấu “OCR lại cả trang đã có lớp chữ” nếu vẫn muốn thêm.", "info");
    const pre = await ocrLayerPreflight(src);
    if (pre.encrypted) return host.notify(pdfBlocked ?? "PDF có mật khẩu — chưa hỗ trợ.", "error");
    if (pre.signed && !(await host.confirm("Tệp có chữ ký số. Thêm lớp chữ sẽ làm chữ ký không còn hợp lệ trên bản sao (tệp gốc giữ nguyên). Tiếp tục?", { title: "PDF có chữ ký số", okLabel: "Tạo bản sao", danger: true }))) return;
    let partial = 0;
    let kept = 0;
    const layer: OcrLayerPage[] = [];
    for (const r of chosen) {
      const m = xforms.current[r.page];
      if (!m) continue;
      const lw = ocrLayerWords(r, edited[r.page]);
      if (lw.editIgnored) partial++;
      kept += lw.kept;
      const o = orient.current[r.page];
      const deg = o?.deg ?? 0;
      if (straightenSaved && o && o.skew) {
        // Bản sao làm thẳng: dựng lại ảnh trang, chỉnh nghiêng (giữ khung), xoay về hướng hiển thị → thay ảnh trang.
        setProgress({ label: `Trang ${r.page + 1}: đang làm thẳng ảnh…`, value: 0.3 });
        const { canvas } = await rasterize(pdf, r.page, o.dpi, { annotations: false });
        const base = deg ? rotateCanvas(canvas, deg) : canvas;
        const flat = rotateArbitrary(base, o.skew, false);
        const shown = deg ? rotateCanvas(flat, ((360 - deg) % 360) as Orientation) : flat;
        const jpeg = await canvasToJpeg(shown);
        // Ảnh OCR (khung mở rộng) → ảnh làm thẳng (khung gốc): chỉ tịnh tiến.
        const shift: Affine = [1, 0, 0, 1, -(o.imgW - o.baseW) / 2, -(o.imgH - o.baseH) / 2];
        const imageToPdf = composeAffine(o.pxToPdf, composeAffine(rotatedToOriginal(deg, o.w, o.h), shift));
        layer.push({ page: r.page, words: lw.words, imageToPdf, rotateBy: rotateSaved ? deg : 0, replaceImage: { bytes: jpeg, pixelToPdf: o.pxToPdf } });
        continue;
      }
      layer.push({ page: r.page, words: lw.words, imageToPdf: m, rotateBy: rotateSaved ? deg : 0 });
    }
    setProgress({ label: "Đang tạo PDF tìm kiếm được…", value: 0.5 });
    const res = await addOcrTextLayer(src, layer, await ocrLayerFont());
    setProgress(null);
    if (res.wordsWritten === 0) {
      return host.notify("Không có chữ nào để thêm vào PDF (trang trống, hoặc các trang đã có lớp chữ OCR). Không tạo tệp.", "info");
    }
    const ok = await host.saveOutput("pdf", res.bytes, `${stripExt(fileName)}-tim-kiem-duoc.pdf`);
    if (!ok) return;
    const warn: string[] = [];
    if (skipped) warn.push(`${skipped} trang đã có lớp chữ được giữ nguyên.`);
    if (res.alreadyLayered.length) warn.push(`${res.alreadyLayered.length} trang đã có lớp OCR của TAKI — không thêm lần hai.`);
    if (partial) warn.push(`${partial} trang có phần sửa thêm/bớt từ không ghép được với vị trí chữ — ${kept} từ giữ chữ nhận dạng gốc.`);
    if (res.truncatedPages.length) warn.push(`Trang ${res.truncatedPages.map((i) => i + 1).join(", ")} có quá nhiều từ — chỉ ${MAX_WORDS_PER_PAGE.toLocaleString("vi-VN")} từ đầu được thêm.`);
    const turned = res.rotatedPages.length;
    if (turned) warn.push(`${turned} trang được xoay lại cho thẳng chữ trên bản sao.`);
    if (res.straightenedPages.length) warn.push(`${res.straightenedPages.length} trang scan được làm thẳng ảnh trên bản sao.`);
    if (res.straightenSkipped.length) warn.push(`Trang ${res.straightenSkipped.map((i) => i + 1).join(", ")} không phải ảnh scan thuần (có chữ/hình vẽ) — giữ nguyên ảnh, chỉ thêm lớp chữ.`);
    if (res.droppedChars.length) warn.push(`Bỏ ${res.droppedChars.length} loại ký tự phông không hỗ trợ (${res.droppedChars.slice(0, 5).join(" ")}).`);
    host.notify(`Đã thêm lớp chữ cho ${res.pagesWritten} trang (${res.wordsWritten} từ).${warn.length ? " " + warn.join(" ") : ""}`, warn.length ? "warning" : "success");
  };

  const save = async () => {
    if (out === "pdf") {
      if (saving) return;
      setSaving(true);
      try {
        await saveSearchable();
      } catch (e) {
        const code = (e as { code?: string }).code;
        host.notify(
          code === "INVALID_FILE"
            ? "Không tạo được PDF tìm kiếm được: cấu trúc tệp PDF không hỗ trợ thêm lớp chữ. Tệp gốc không bị thay đổi."
            : `Không tạo được PDF tìm kiếm được: ${(e as Error).message}`,
          "error",
        );
      } finally {
        setSaving(false);
        setProgress(null);
      }
      return;
    }
    const paras = outParas();
    const base = `${stripExt(fileName)}${mode === "ocr" ? "-ocr" : ""}`;
    try {
      if (out === "docx") {
        const bytes = await exportDocx(paragraphsToHtml(paras, { pageBreaks: true }), { title: stripExt(fileName) });
        await host.saveOutput("docx", bytes, `${base}.docx`);
      } else if (out === "md") await host.saveOutput("md", u8(paragraphsToMarkdown(paras) + "\n"), `${base}.md`);
      else await host.saveOutput("txt", u8(paras.map((p) => p.map((x) => x.text).join("\n\n")).join("\n\n\f\n\n") + "\n"), `${base}.txt`);
    } catch (e) {
      host.notify(`Không tạo được tệp: ${(e as Error).message}`, "error");
    }
  };

  const total = mode === "ocr" ? results.length : converted.length;
  const cur = mode === "ocr" ? results[view] : null;
  const conv = mode === "convert" ? converted[view] : null;
  const lowSet = useMemo(() => new Set((cur?.lowConfidence ?? []).map((w) => w.text)), [cur]);

  return (
    <div className="pf-ocr">
      <div className="pf-ocr-head">
        <div>
          <h2>OCR và chuyển đổi PDF</h2>
          <p className="pf-muted">Tệp PDF gốc không bị thay đổi — kết quả được lưu thành tệp mới.</p>
        </div>
        <div className="pf-ocr-tabs" role="tablist" aria-label="Chế độ">
          <button type="button" role="tab" aria-selected={mode === "ocr"} className={mode === "ocr" ? "is-on" : ""} onClick={() => setMode("ocr")}>
            <Icon name="eye" size={16} /> Nhận dạng (OCR)
          </button>
          <button type="button" role="tab" aria-selected={mode === "convert"} className={mode === "convert" ? "is-on" : ""} onClick={() => setMode("convert")}>
            <Icon name="doc" size={16} /> PDF sang Word (lớp chữ có sẵn)
          </button>
        </div>
        <ToolButton icon="close" label="Đóng OCR và chuyển đổi" onClick={() => { session.current?.cancel(); onClose(); }} />
      </div>
      <div className="pf-ocr-controls">
        {mode === "ocr" && (
          <label>
            Ngôn ngữ nhận dạng
            <select className="tk-select" value={lang} onChange={(e) => setLang(e.target.value)} disabled={running}>
              {OCR_LANGS.map((l) => (
                <option key={l.code} value={l.code}>{l.label}</option>
              ))}
            </select>
          </label>
        )}
        {mode === "ocr" && (
          <label className="pf-ocr-check" title="Trang scan bị nghiêng nhẹ (đến ±15°) được dò góc và xoay thẳng trước khi nhận dạng — đọc chính xác hơn.">
            <input type="checkbox" checked={deskew} onChange={(e) => setDeskew(e.target.checked)} disabled={running} />
            Chỉnh nghiêng{deskewedCount ? ` (${deskewedCount} trang)` : ""}
          </label>
        )}
        {mode === "ocr" && (
          <label className="pf-ocr-check" title="Trang scan nằm ngang hoặc lộn ngược (không có thông tin xoay) được dò hướng chữ và xoay trước khi nhận dạng.">
            <input type="checkbox" checked={autoOrient} onChange={(e) => setAutoOrient(e.target.checked)} disabled={running} />
            Tự nhận hướng trang
          </label>
        )}
        <label>
          Phạm vi trang
          <select className="tk-select" value={range} onChange={(e) => setRange(e.target.value as Range)} disabled={running}>
            <option value="all">Tất cả trang ({n} trang)</option>
            <option value="current">Trang hiện tại ({current + 1})</option>
            {noTextPages.size > 0 && <option value="notext">Trang không có lớp chữ ({noTextPages.size})</option>}
            <option value="custom">Tùy chọn…</option>
          </select>
        </label>
        {range === "custom" && <input className="tk-input pf-ocr-range" placeholder="1-3, 5" aria-label="Danh sách trang" value={custom} onChange={(e) => setCustom(e.target.value)} disabled={running} />}
        <label>
          Định dạng đầu ra
          <select className="tk-select" value={out} onChange={(e) => setOut(e.target.value as Out)} disabled={running}>
            <option value="docx">DOCX</option>
            <option value="md">Markdown</option>
            <option value="txt">Văn bản thuần (TXT)</option>
            {mode === "ocr" && (
              <option value="pdf" disabled={!!pdfBlocked} title={pdfBlocked}>
                PDF tìm kiếm được (bản sao)
              </option>
            )}
          </select>
        </label>
        {mode === "ocr" && out === "pdf" && (
          <label className="pf-ocr-check">
            <input type="checkbox" checked={reocrText} onChange={(e) => setReocrText(e.target.checked)} disabled={running} />
            OCR lại cả trang đã có lớp chữ
          </label>
        )}
        {mode === "ocr" && out === "pdf" && (
          <label className="pf-ocr-check" title="Đặt lại hướng hiển thị của trang trên bản sao để chữ đứng thẳng (tệp gốc không đổi).">
            <input type="checkbox" checked={rotateSaved} onChange={(e) => setRotateSaved(e.target.checked)} disabled={running} />
            Tự xoay trang theo chữ{rotatedCount ? ` (${rotatedCount} trang)` : ""}
          </label>
        )}
        {mode === "ocr" && out === "pdf" && (
          <label className="pf-ocr-check" title="Thay ảnh của trang scan nghiêng bằng ảnh đã làm thẳng trên bản sao (chỉ trang là ảnh scan thuần; tệp gốc không đổi).">
            <input type="checkbox" checked={straightenSaved} onChange={(e) => setStraightenSaved(e.target.checked)} disabled={running || !deskew} />
            Làm thẳng trang trong bản sao
          </label>
        )}
        <span className="pf-spacer" />
        {running ? (
          <Button icon="close" onClick={() => session.current?.cancel()} disabled={mode !== "ocr"}>
            Dừng
          </Button>
        ) : (
          <Button variant="primary" icon={mode === "ocr" ? "eye" : "doc"} onClick={() => void (mode === "ocr" ? runOcr() : runConvert())} disabled={!!copyBlocked || !pages.length} title={copyBlocked}>
            {mode === "ocr" ? "Nhận dạng (OCR)" : "Trích lớp chữ"}
          </Button>
        )}
      </div>
      {copyBlocked && <Banner kind="warning">{copyBlocked}</Banner>}
      {mode === "ocr" && <Banner kind="warning">Kết quả nhận dạng có thể chưa hoàn toàn chính xác, vui lòng kiểm tra và chỉnh sửa lại trước khi lưu. Từ được đánh dấu là từ bộ nhận dạng báo độ tin cậy thấp (&lt; 60).</Banner>}
      {mode === "convert" && <Banner kind="info">Chuyển từ lớp chữ có sẵn: giữ đoạn, đề mục và gạch đầu dòng; bố cục chỉ gần đúng, bảng và cột không được dựng lại. Trang scan không có lớp chữ cần dùng OCR.</Banner>}
      {error && <Banner kind="error">{error}</Banner>}
      {stale && !results.length && !running && <Banner kind="info">Tài liệu vừa thay đổi nên kết quả nhận dạng cũ đã được bỏ — hãy chạy lại.</Banner>}
      {progress && (
        <div className="pf-ocr-progress" role="progressbar" aria-valuemin={0} aria-valuemax={100} aria-valuenow={Math.round(progress.value * 100)} aria-label="Tiến độ">
          <span>{progress.label}</span>
          <div className="pf-ocr-bar">
            <div style={{ width: `${Math.round(progress.value * 100)}%` }} />
          </div>
        </div>
      )}
      <div className="pf-ocr-body">
        <section className="pf-ocr-left" aria-label="Ảnh trang">
          <header>
            <strong>Trang {shownPage + 1}</strong>
            <span className="pf-spacer" />
            <ToolButton icon="chevronLeft" label="Trang trước" disabled={view <= 0} onClick={() => setView((v) => v - 1)} />
            <span className="pf-muted">{total ? `${view + 1} / ${total}` : "—"}</span>
            <ToolButton icon="chevronRight" label="Trang sau" disabled={view >= total - 1} onClick={() => setView((v) => v + 1)} />
            <ToolButton icon="minus" label="Thu nhỏ" onClick={() => setZoom((z) => Math.max(0.3, z - 0.15))} />
            <span className="pf-muted">{Math.round(zoom * 100)}%</span>
            <ToolButton icon="plus" label="Phóng to" onClick={() => setZoom((z) => Math.min(2, z + 0.15))} />
          </header>
          <div className="pf-ocr-img">
            <div className="pf-ocr-imgwrap" style={{ width: previewBox.w, height: previewBox.h }}>
              <canvas ref={preview} aria-hidden="true" />
              {cur &&
                cur.lowConfidence.map((w0, i) => {
                  const o = orient.current[cur.page];
                  const w = o && w0.bbox ? { ...w0, bbox: bboxThrough(o.toOrig, w0.bbox) } : w0;
                  const k = (o?.dpi ?? OCR_DPI) / 72;
                  return w.bbox ? (
                    <div
                      key={i}
                      className="pf-ocr-low"
                      title={`Cần kiểm tra: “${w.text}” (độ tin cậy ${Math.round(w.confidence ?? 0)})`}
                      style={{
                        left: (w.bbox.x0 / k) * zoom,
                        top: (w.bbox.y0 / k) * zoom,
                        width: ((w.bbox.x1 - w.bbox.x0) / k) * zoom,
                        height: ((w.bbox.y1 - w.bbox.y0) / k) * zoom,
                      }}
                    />
                  ) : null;
                })}
            </div>
          </div>
        </section>
        <section className="pf-ocr-right" aria-label="Văn bản nhận dạng">
          <header>
            <strong>{mode === "ocr" ? "Văn bản nhận dạng (có thể chỉnh sửa)" : "Xem trước văn bản"}</strong>
            {cur?.meanConfidence !== undefined && <span className="pf-muted"> · độ tin cậy trung bình do engine báo: {Math.round(cur.meanConfidence)}</span>}
          </header>
          {mode === "ocr" &&
            (cur ? (
              <>
                <textarea
                  className="pf-ocr-text"
                  aria-label={`Văn bản trang ${cur.page + 1}`}
                  value={edited[cur.page] ?? cur.text}
                  onChange={(e) => setEdited((m) => ({ ...m, [cur.page]: e.target.value }))}
                />
                {cur.lowConfidence.length > 0 ? (
                  <div className="pf-ocr-low-list">
                    <span>Cần kiểm tra ({cur.lowConfidence.length}):</span>
                    {[...lowSet].slice(0, 40).map((t) => (
                      <mark key={t}>{t}</mark>
                    ))}
                  </div>
                ) : (
                  <p className="pf-muted">Không có từ nào bị bộ nhận dạng báo độ tin cậy thấp.</p>
                )}
                {!cur.text.trim() && <p className="pf-muted">Chưa nhận dạng được chữ trên trang này.</p>}
              </>
            ) : (
              <p className="tk-empty">{running ? "Đang nhận dạng…" : "Chọn phạm vi trang và bấm “Nhận dạng (OCR)”. OCR chạy hoàn toàn trên máy."}</p>
            ))}
          {mode === "convert" &&
            (conv ? (
              conv.empty ? (
                <p className="tk-empty">Trang {conv.page + 1} không có lớp chữ (có thể là bản scan) — dùng thẻ “Nhận dạng (OCR)”.</p>
              ) : (
                <div className="pf-ocr-html" dangerouslySetInnerHTML={{ __html: paragraphsToHtml([conv.paras]).replace(/<(?!\/?(h[1-3]|p|ul|li)\b)[^>]*>/g, (m) => escapeHtml(m)) }} />
              )
            ) : (
              <p className="tk-empty">Bấm “Trích lớp chữ” để xem trước nội dung sẽ chuyển sang Word.</p>
            ))}
        </section>
      </div>
      <footer className="pf-ocr-foot">
        <Button onClick={() => { session.current?.cancel(); onClose(); }}>Hủy</Button>
        <Button variant="primary" icon="save" disabled={!hasOutput || running || saving || !!copyBlocked} onClick={() => void save()}>
          {out === "pdf" ? "Lưu PDF tìm kiếm được…" : `Lưu thành ${out === "docx" ? "DOCX" : out === "md" ? "Markdown" : "TXT"}…`}
        </Button>
      </footer>
    </div>
  );
}

function statusLabel(s: string): string {
  if (/load/i.test(s) && /lang/i.test(s)) return "Đang nạp dữ liệu ngôn ngữ…";
  if (/initializ/i.test(s)) return "Đang khởi tạo bộ nhận dạng…";
  if (/recogniz/i.test(s)) return "Đang nhận dạng…";
  if (/core|tesseract/i.test(s)) return "Đang nạp bộ nhận dạng…";
  return "Đang xử lý…";
}
