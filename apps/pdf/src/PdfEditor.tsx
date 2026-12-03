import { forwardRef, useCallback, useEffect, useImperativeHandle, useMemo, useRef, useState } from "react";
import { PDFDocument, PageSizes } from "pdf-lib";
import { Banner, FindBar, Icon, orgOff, ToolButton, Toolbar, Sep, type EditorHandle, type EditorProps } from "@taki/ui";
import { vnFindAll } from "@taki/vn-tools";
import { stripExt } from "@taki/core";
import {
  fillForm,
  listFormFields,
  type Box,
  type PageObjects,
  type PdfEdit,
  placeImage,
  replacePagesWithImages,
  type FormField,
  addAnnotations,
  deletePages,
  extractPages,
  listAnnotations,
  mergePdfs,
  pdfInfo,
  removeAnnotations,
  reorderPages,
  rotatePages,
  type Annotation,
  type ExistingAnnotation,
  type PdfInfo,
  type PdfOpResult,
  type PdfWarning,
} from "@taki/pdf-ops";
import { canvasToPng, loadPdf, pageSizes, passwordError, rasterize, readPermissions, type PDFDocumentProxy, type PageSize, type PdfPermissions } from "./pdfjs";
import { OcrView } from "./OcrView";
import { PageView, Thumb } from "./PageView";
import { applyEditsOffThread, editFallbackFont, editMonoFont, listObjectsOffThread, type EditSel } from "./EditLayer";
import { Organizer } from "./Organizer";
import { ANNOT_COLORS, LISTED_SUBTYPES, SUBTYPE_LABEL, type Tool } from "./model";

const WARN_TEXT: Record<PdfWarning, string> = {
  signatureInvalidated: "chữ ký số sẽ mất hiệu lực",
  formMayBeLost: "biểu mẫu có thể bị mất",
  outlineMayBeLost: "dấu trang (mục lục) có thể bị mất",
  linksRemoved: "liên kết tới trang không còn trong tệp đã được gỡ",
};

const ZOOMS = [0.5, 0.75, 1, 1.25, 1.5, 2, 3];
type Panel = "thumbs" | "outline" | "annots" | "forms" | null;
type Rect = { x: number; y: number; width: number; height: number };
const ALL_PERMS: PdfPermissions = { print: true, copy: true, modify: true, annotate: true, fillForms: true };
const REDACT_DPI = 200;

interface OutlineNode {
  title: string;
  dest: unknown;
  items: OutlineNode[];
}

async function blankPdf(): Promise<Uint8Array> {
  const d = await PDFDocument.create();
  d.addPage(PageSizes.A4);
  return d.save();
}

function LTool({ icon, label, active, onClick, disabled, title }: { icon: string; label: string; active?: boolean; onClick?: () => void; disabled?: boolean; title?: string }) {
  return (
    <button type="button" className={`pf-ltool ${active ? "is-active" : ""}`} aria-pressed={active === undefined ? undefined : active} onClick={onClick} disabled={disabled} title={title ?? label}>
      <Icon name={icon} size={16} />
      <span>{label}</span>
    </button>
  );
}

export const PdfEditor = forwardRef<EditorHandle, EditorProps>(function PdfEditor({ doc, host, active }, ref) {
  const [, setBytes] = useState<Uint8Array | null>(null);
  /** Bytes hiện hành (luôn mới nhất, không phụ thuộc lần render). */
  const bytesRef = useRef<Uint8Array | null>(null);
  /** Hàng đợi tuần tự: thao tác thứ hai bắt đầu từ kết quả của thao tác thứ nhất (không mất chỉnh sửa khi bấm nhanh). */
  const queue = useRef<Promise<unknown>>(Promise.resolve());
  const enqueue = useCallback(<T,>(job: () => Promise<T>): Promise<T> => {
    const run = queue.current.then(job, job);
    queue.current = run.catch(() => undefined);
    return run;
  }, []);
  const [pdf, setPdf] = useState<PDFDocumentProxy | null>(null);
  const [sizes, setSizes] = useState<PageSize[]>([]);
  const [version, setVersion] = useState(0);
  const [info, setInfo] = useState<PdfInfo | null>(null);
  const [annots, setAnnots] = useState<ExistingAnnotation[]>([]);
  const [loadError, setLoadError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  const history = useRef<{ past: Uint8Array[]; future: Uint8Array[] }>({ past: [], future: [] });
  const [histTick, setHistTick] = useState(0);
  const [mode, setMode] = useState<"view" | "organize" | "ocr">("view");
  const [ocrInitial, setOcrInitial] = useState<"ocr" | "convert">("ocr");
  const [needPassword, setNeedPassword] = useState<"need" | "incorrect" | null>(null);
  const [pwInput, setPwInput] = useState("");
  /** Mật khẩu chỉ ở bộ nhớ của tab — không ghi log, cài đặt hay bản nháp phục hồi. */
  const passwordRef = useRef<string | undefined>(undefined);
  const [encrypted, setEncrypted] = useState(false);
  const [perms, setPerms] = useState<PdfPermissions>(ALL_PERMS);
  const [fields, setFields] = useState<FormField[]>([]);
  const [formValues, setFormValues] = useState<Record<string, string | boolean | string[]>>({});
  const [flatten, setFlatten] = useState(false);
  const [redBoxes, setRedBoxes] = useState<Map<number, Rect[]>>(new Map());
  const [signImg, setSignImg] = useState<{ bytes: Uint8Array; mime: "image/png" | "image/jpeg"; ratio: number; name: string } | null>(null);
  const signInput = useRef<HTMLInputElement>(null);
  /** PDF-04: đối tượng (chữ/ảnh) của trang hiện tại khi đang ở công cụ “Sửa nội dung”. */
  const [editObjs, setEditObjs] = useState<{ page: number; version: number; objs: PageObjects } | null>(null);
  const [editSel, setEditSel] = useState<EditSel>(null);
  const editImgInput = useRef<HTMLInputElement>(null);
  const editImgTarget = useRef<number | null>(null);
  /** Thêm nội dung mới: chờ bấm vào trang để đặt khung chữ/ảnh. */
  const [editAdd, setEditAdd] = useState<"text" | "image" | null>(null);
  const addImgInput = useRef<HTMLInputElement>(null);
  const addImgAt = useRef<Box | null>(null);
  const [tool, setTool] = useState<Tool>("select");
  const [markKind, setMarkKind] = useState<"highlight" | "underline">("highlight");
  const [colorIdx, setColorIdx] = useState(0);
  const [markMenu, setMarkMenu] = useState(false);
  const [panel, setPanel] = useState<Panel>("thumbs");
  const [scale, setScale] = useState(1.25);
  const [fit, setFit] = useState<"none" | "width" | "page">("none");
  const [current, setCurrent] = useState(0);
  const [pageInput, setPageInput] = useState("1");
  const [outline, setOutline] = useState<OutlineNode[] | null>(null);
  const [noTextPages, setNoTextPages] = useState<Set<number>>(new Set());
  const [findOpen, setFindOpen] = useState(false);
  const [query, setQuery] = useState("");
  const [hits, setHits] = useState<{ page: number; n: number }[]>([]);
  const [hitIdx, setHitIdx] = useState(0);
  const [orgStatus, setOrgStatus] = useState("");
  const confirmedRisk = useRef(false);
  const scroller = useRef<HTMLDivElement>(null);
  const pageEls = useRef(new Map<number, HTMLDivElement>());
  const textCache = useRef(new Map<string, string[][]>());
  const panState = useRef<{ x: number; y: number; sl: number; st: number } | null>(null);

  /** Nạp bytes vào pdf.js + đọc metadata bằng pdf-lib. */
  const applyBytes = useCallback(async (b: Uint8Array) => {
    const proxy = await loadPdf(b, passwordRef.current);
    const sz = await pageSizes(proxy);
    let inf: PdfInfo | null = null;
    let list: ExistingAnnotation[] = [];
    let enc = false;
    let ff: FormField[] = [];
    try {
      inf = await pdfInfo(b);
      list = await listAnnotations(b);
      ff = await listFormFields(b).catch(() => []);
    } catch (e) {
      /* pdf-lib không đọc được một số PDF đặc biệt: vẫn xem được bằng pdf.js */
      enc = (e as { code?: string }).code === "PASSWORD_REQUIRED";
    }
    setEncrypted(enc);
    setPerms(await readPermissions(proxy));
    setFields(ff);
    setFormValues(Object.fromEntries(ff.filter((f) => f.type !== "signature" && f.type !== "button").map((f) => [f.name, initialFormValue(f)])));
    setPdf(proxy);
    setSizes(sz);
    setInfo(inf);
    setAnnots(list.filter((a) => LISTED_SUBTYPES.has(a.subtype)));
    setVersion((v) => v + 1);
    bytesRef.current = b;
    setBytes(b);
    proxy.getOutline().then((o) => setOutline((o as OutlineNode[] | null) ?? []), () => setOutline([]));
  }, []);

  useEffect(() => {
    let dead = false;
    (async () => {
      try {
        const b = doc.bytes ?? (await blankPdf());
        if (!dead) await applyBytes(b);
      } catch (e) {
        const pw = passwordError(e);
        if (!dead && pw) setNeedPassword(pw);
        else if (!dead) setLoadError(String((e as Error)?.message ?? e));
      }
    })();
    return () => {
      dead = true;
    };
  }, [doc.bytes, applyBytes]);

  useEffect(() => () => void pdf?.destroy(), [pdf]);

  /** Lý do không sửa được (chỉ xem): tệp chỉ đọc, PDF mã hóa, hoặc tệp cấm sửa. */
  const editBlocked = doc.readOnly
    ? "Tệp chỉ đọc (không có quyền ghi) — dùng Lưu bản sao."
    : encrypted
      ? "PDF được mã hóa: xem, tìm, OCR/chuyển đổi (nếu tệp cho phép sao chép) được; chưa hỗ trợ sửa hoặc lưu bỏ mật khẩu (pdf-lib không mã hóa lại được)."
      : !perms.modify
        ? "Tệp không cho phép sửa nội dung (quyền của PDF)."
        : undefined;
  const ro = !!editBlocked;
  const annotBlocked = editBlocked ?? (!perms.annotate ? "Tệp không cho phép thêm chú thích (quyền của PDF)." : undefined);
  const roAnnot = !!annotBlocked;
  const n = sizes.length;

  /** Áp một thao tác thật lên bytes (không lớp phủ giả), lưu lịch sử hoàn tác. */
  const mutate = useCallback(
    async (fn: (b: Uint8Array) => Promise<PdfOpResult>, okMsg?: string) => {
      if (!bytesRef.current || ro) return false;
      const risky = info?.hasSignature || info?.hasForm || doc.warnings.includes("signature") || doc.warnings.includes("form");
      if (risky && !confirmedRisk.current) {
        const parts = [info?.hasSignature || doc.warnings.includes("signature") ? "Tệp có chữ ký số: mọi thay đổi sẽ làm chữ ký mất hiệu lực." : "", info?.hasForm || doc.warnings.includes("form") ? "Tệp có biểu mẫu: một số thao tác trang có thể làm mất biểu mẫu." : ""].filter(Boolean);
        const ok = await host.confirm(`${parts.join(" ")} Bạn nên dùng “Lưu bản sao” để giữ tệp gốc. Tiếp tục?`, { title: "Cảnh báo thay đổi PDF", okLabel: "Tiếp tục", danger: true });
        if (!ok) return false;
        confirmedRisk.current = true;
      }
      return enqueue(async () => {
      const base = bytesRef.current;
      if (!base) return false;
      setBusy(true);
      try {
        const r = await fn(base);
        history.current.past.push(base);
        if (history.current.past.length > 40) history.current.past.shift();
        history.current.future = [];
        setHistTick((t) => t + 1);
        await applyBytes(r.bytes);
        host.changed();
        const w = r.warnings.filter((x) => x !== "signatureInvalidated" || !confirmedRisk.current);
        if (w.length) host.notify(`Lưu ý: ${w.map((x) => WARN_TEXT[x]).join("; ")}.`, "warning");
        else if (okMsg) host.notify(okMsg, "success");
        return true;
      } catch (e) {
        host.notify(`Không thực hiện được: ${(e as Error)?.message ?? e}. Tài liệu không bị thay đổi.`, "error");
        return false;
      } finally {
        setBusy(false);
      }
      });
    },
    [ro, info, doc.warnings, host, applyBytes, enqueue],
  );

  const undo = useCallback(
    () =>
      enqueue(async () => {
        const h = history.current;
        const cur = bytesRef.current;
        if (!h.past.length || !cur) return;
        h.future.push(cur);
        const prev = h.past.pop()!;
        setHistTick((t) => t + 1);
        await applyBytes(prev);
        host.changed();
      }),
    [applyBytes, host, enqueue],
  );
  const redo = useCallback(
    () =>
      enqueue(async () => {
        const h = history.current;
        const cur = bytesRef.current;
        if (!h.future.length || !cur) return;
        h.past.push(cur);
        const next = h.future.pop()!;
        setHistTick((t) => t + 1);
        await applyBytes(next);
        host.changed();
      }),
    [applyBytes, host, enqueue],
  );

  const addAnnots = useCallback((a: Annotation[]) => void mutate((b) => addAnnotations(b, a)), [mutate]);
  const erase = useCallback((a: ExistingAnnotation) => void mutate((b) => removeAnnotations(b, [{ page: a.page, index: a.index }])), [mutate]);

  // PDF-04: đọc đối tượng của trang hiện tại (đọc lại sau mỗi thay đổi — id gắn với luồng nội dung hiện hành).
  useEffect(() => {
    if (tool !== "edit" || mode !== "view") return;
    const b = bytesRef.current;
    if (!b) return;
    let dead = false;
    listObjectsOffThread(b, current).then(
      (objs) => !dead && setEditObjs({ page: current, version, objs }),
      (e) => {
        if (dead) return;
        setEditObjs(null);
        host.notify(`Không đọc được đối tượng trang ${current + 1}: ${editErrText(e)}.`, "error");
      },
    );
    return () => {
      dead = true;
    };
  }, [tool, mode, current, version, host]);
  useEffect(() => setEditSel(null), [current, version]);
  useEffect(() => {
    if (tool !== "edit" || mode !== "view") setEditAdd(null);
  }, [tool, mode]);

  const applyEdit = useCallback(
    (edit: PdfEdit, okMsg: string) => {
      const target = editObjs;
      if (!target) return;
      let substituted = 0;
      void mutate(async (b) => {
        try {
          // Chữ đơn cách: cả khi chỉ kéo/đổi khung (bản vá không mang phông) — lấy phông đã lưu của khung.
          const font = edit.kind === "addText" ? edit.font : edit.kind === "editAdded" ? (edit.font ?? target.objs.added.find((a) => a.id === edit.id)?.font) : undefined;
          const needMono = font === "mono";
          const r = await applyEditsOffThread(b, target.page, [edit], target.objs.contentHash, await editFallbackFont(), needMono ? await editMonoFont() : undefined);
          substituted = r.substituted;
          return r;
        } catch (e) {
          throw new Error(editErrText(e));
        }
      }).then((ok) => {
        if (!ok) return;
        setEditSel(null);
        if (edit.kind === "addText" || edit.kind === "addImage") setEditAdd(null);
        host.notify(
          substituted
            ? `${okMsg} Phông gốc không có đủ ký tự cho chữ mới nên đoạn này được viết lại bằng phông thay thế (Liberation Sans), cùng vị trí và cỡ chữ.`
            : okMsg,
          substituted ? "warning" : "success",
        );
      });
    },
    [editObjs, mutate, host],
  );

  // Fit width / page
  const computeFit = useCallback(() => {
    const el = scroller.current;
    if (!el || !sizes.length || fit === "none") return;
    const maxW = Math.max(...sizes.map((s) => s.width));
    const s0 = sizes[current] ?? sizes[0];
    const byW = (el.clientWidth - 56) / maxW;
    const byH = (el.clientHeight - 40) / s0.height;
    setScale(Math.max(0.25, Math.min(4, fit === "width" ? byW : Math.min(byW, byH))));
  }, [fit, sizes, current]);
  useEffect(() => {
    computeFit();
    const el = scroller.current;
    if (!el) return;
    const ro2 = new ResizeObserver(() => computeFit());
    ro2.observe(el);
    return () => ro2.disconnect();
  }, [computeFit]);

  const zoomBy = (dir: 1 | -1 | 0) => {
    setFit("none");
    if (dir === 0) return setScale(1);
    setScale((s) => {
      const next = dir > 0 ? ZOOMS.find((z) => z > s + 0.01) : [...ZOOMS].reverse().find((z) => z < s - 0.01);
      return next ?? s;
    });
  };

  const goto = (i: number) => {
    const idx = Math.max(0, Math.min(n - 1, i));
    const el = pageEls.current.get(idx);
    if (el && scroller.current) scroller.current.scrollTo({ top: el.offsetTop - 12 });
    setCurrent(idx);
    setPageInput(String(idx + 1));
  };

  const onScroll = () => {
    const sc = scroller.current;
    if (!sc) return;
    const mid = sc.scrollTop + sc.clientHeight / 3;
    let best = 0;
    for (const [i, el] of pageEls.current) if (el.offsetTop <= mid && i > best) best = i;
    if (best !== current) {
      setCurrent(best);
      setPageInput(String(best + 1));
    }
  };

  const registerEl = useCallback((i: number, el: HTMLDivElement | null) => {
    if (el) pageEls.current.set(i, el);
    else pageEls.current.delete(i);
  }, []);
  const onNoText = useCallback((i: number, no: boolean) => {
    setNoTextPages((s) => {
      if (s.has(i) === no) return s;
      const x = new Set(s);
      if (no) x.add(i);
      else x.delete(i);
      return x;
    });
  }, []);

  // Tìm kiếm trên lớp chữ mọi trang (không dấu/có dấu).
  const runSearch = useCallback(
    async (q: string, dir: 1 | -1) => {
      if (!pdf) return;
      if (q !== query) {
        setQuery(q);
        if (!q.trim()) {
          setHits([]);
          return;
        }
        const key = String(version);
        let texts = textCache.current.get(key);
        if (!texts) {
          texts = [];
          for (let i = 1; i <= pdf.numPages; i++) {
            const tc = await (await pdf.getPage(i)).getTextContent();
            texts.push(tc.items.map((it) => ("str" in it ? it.str : "")).filter((s) => s !== undefined));
          }
          textCache.current.clear();
          textCache.current.set(key, texts);
        }
        const out: { page: number; n: number }[] = [];
        texts.forEach((items, page) => {
          let k = 0;
          for (const s of items) {
            const c = vnFindAll(s, q).length;
            for (let j = 0; j < c; j++) out.push({ page, n: k++ });
          }
        });
        setHits(out);
        const first = out.findIndex((h) => h.page >= current);
        const idx = first < 0 ? 0 : first;
        setHitIdx(idx);
        if (out[idx]) goto(out[idx].page);
        return;
      }
      if (!hits.length) return;
      const idx = (hitIdx + dir + hits.length) % hits.length;
      setHitIdx(idx);
      if (hits[idx].page !== current) goto(hits[idx].page);
    },
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [pdf, query, version, hits, hitIdx, current],
  );

  const curHit = hits[hitIdx];
  const noTextNotice = useMemo(() => {
    if (!query || !noTextPages.size) return null;
    const list = [...noTextPages].sort((a, b) => a - b).map((i) => i + 1);
    return `Không tìm được trong trang ${list.join(", ")} vì trang không có lớp chữ (bản scan). Dùng “OCR” để nhận dạng chữ.`;
  }, [query, noTextPages]);

  useEffect(() => {
    if (!active) return;
    if (mode === "ocr") return;
    host.setStatus(mode === "organize" ? orgStatus : `${n} trang · Trang ${current + 1}/${n} · ${Math.round(scale * 100)}%${encrypted ? " · Có mật khẩu (chỉ xem)" : ""}`);
  }, [active, host, mode, orgStatus, n, current, scale, encrypted]);

  // ---------- Che dữ liệu thật (PDF-06) ----------
  const redCount = [...redBoxes.values()].reduce((a, b) => a + b.length, 0);
  const applyRedaction = async () => {
    if (!pdf || !redCount) return;
    const pages = [...redBoxes.keys()].sort((a, b) => a - b);
    const ok = await host.confirm(
      `Che ${redCount} vùng trên ${pages.length} trang (${pages.map((p) => p + 1).join(", ")}). Các trang này sẽ được chuyển thành ẢNH ${REDACT_DPI} dpi đã tô đen: chữ trên các trang đó không còn chọn/tìm được; chú thích, liên kết và trường biểu mẫu trên các trang đó bị bỏ. Kết quả lưu thành tệp MỚI — tệp gốc không đổi. Tiếp tục?`,
      { title: "Che dữ liệu", okLabel: "Che và lưu bản sao", danger: true },
    );
    if (!ok) return;
    setBusy(true);
    try {
      await queue.current;
      const cur = bytesRef.current!;
      const raster: { index: number; image: Uint8Array; mime: "image/png" }[] = [];
      for (const i of pages) {
        const { canvas, viewport } = await rasterize(pdf, i, REDACT_DPI);
        const ctx = canvas.getContext("2d")!;
        ctx.fillStyle = "#000";
        for (const r of redBoxes.get(i) ?? []) {
          const [x1, y1, x2, y2] = viewport.convertToViewportRectangle([r.x, r.y, r.x + r.width, r.y + r.height]) as number[];
          ctx.fillRect(Math.min(x1, x2) - 1, Math.min(y1, y2) - 1, Math.abs(x2 - x1) + 2, Math.abs(y2 - y1) + 2);
        }
        raster.push({ index: i, image: await canvasToPng(canvas), mime: "image/png" });
      }
      const r = await replacePagesWithImages(cur, raster);
      // Kiểm tra lại: các trang đã che không còn lớp chữ.
      const check = await loadPdf(r.bytes);
      for (const i of pages) {
        const tc = await (await check.getPage(i + 1)).getTextContent();
        if (tc.items.some((it) => "str" in it && it.str.trim())) throw new Error(`trang ${i + 1} vẫn còn chữ`);
      }
      void check.destroy();
      const saved = await host.saveOutput("pdf", r.bytes, `${stripExt(doc.displayName)}-da-che.pdf`);
      if (saved) {
        setRedBoxes(new Map());
        setTool("select");
        const w = r.warnings.length ? ` Lưu ý: ${r.warnings.map((x) => WARN_TEXT[x]).join("; ")}.` : "";
        host.notify(`Đã che ${redCount} vùng và lưu bản sao. Tệp đang mở không đổi.${w}`, "success");
      }
    } catch (e) {
      host.notify(`Không che được: ${(e as Error).message}. Không có tệp nào được tạo.`, "error");
    } finally {
      setBusy(false);
    }
  };

  // ---------- Chữ ký ảnh ----------
  const pickSignImage = async (file: File) => {
    const mime = file.type === "image/png" ? "image/png" : file.type === "image/jpeg" ? "image/jpeg" : null;
    if (!mime) return host.notify("Chỉ hỗ trợ ảnh PNG hoặc JPG.", "warning");
    if (file.size > 5 * 1024 * 1024) return host.notify("Ảnh quá lớn (tối đa 5 MB).", "warning");
    const bytes = new Uint8Array(await file.arrayBuffer());
    const bmp = await createImageBitmap(new Blob([bytes], { type: mime })).catch(() => null);
    if (!bmp) return host.notify("Không đọc được ảnh.", "error");
    setSignImg({ bytes, mime, ratio: bmp.height / bmp.width || 0.4, name: file.name });
    bmp.close();
    setMode("view");
    setTool("sign");
  };
  const placeSign = (page: number, pt: { x: number; y: number }) => {
    if (!signImg) return;
    // Kích thước HIỂN THỊ (rộng 150pt). Trên trang xoay 90/270°, tọa độ PDF chưa xoay đảo rộng/cao.
    const dispW = 150;
    const dispH = dispW * signImg.ratio;
    const rot = (((info?.pages[page]?.rotation ?? 0) % 360) + 360) % 360;
    const swap = rot === 90 || rot === 270;
    const width = swap ? dispH : dispW;
    const height = swap ? dispW : dispH;
    void mutate((b) => placeImage(b, page, { x: pt.x - width / 2, y: pt.y - height / 2, width, height }, signImg.bytes, signImg.mime), "Đã đặt chữ ký ảnh (không phải chữ ký số).");
  };

  // ---------- Biểu mẫu ----------
  const applyForm = async () => {
    const changed: Record<string, string | boolean | string[]> = {};
    for (const f of fields) {
      if (!(f.name in formValues) || f.readOnly) continue;
      const orig = initialFormValue(f);
      if (JSON.stringify(formValues[f.name]) !== JSON.stringify(orig) || flatten) changed[f.name] = formValues[f.name];
    }
    if (!Object.keys(changed).length && !flatten) return host.notify("Chưa có thay đổi trong biểu mẫu.", "info");
    let needAp = false;
    const ok = await mutate(async (b) => {
      const r = await fillForm(b, changed, { flatten });
      needAp = r.needAppearances;
      return r;
    }, flatten ? "Đã điền và làm phẳng biểu mẫu." : "Đã điền biểu mẫu.");
    if (ok && needAp) host.notify("Giá trị tiếng Việt được lưu trong trường; trình đọc PDF sẽ tự hiển thị lại (NeedAppearances). Chưa làm phẳng được chữ tiếng Việt trong bản này.", "info");
  };

  const saveCopy = () => host.command("save-copy");

  const extract = async (pages: number[]) => {
    await queue.current;
    const cur = bytesRef.current;
    if (!cur) return;
    try {
      const r = await extractPages(cur, pages);
      const label = pages.length === 1 ? `trang-${pages[0] + 1}` : `trang-${pages.map((p) => p + 1).join("-")}`.slice(0, 60);
      const ok = await host.saveOutput("pdf", r.bytes, `${stripExt(doc.displayName)}-${label}.pdf`);
      if (ok) host.notify(`Đã trích ${pages.length} trang thành tệp mới. Tệp hiện tại không đổi.`, "success");
    } catch (e) {
      host.notify(`Không trích được trang: ${(e as Error).message}`, "error");
    }
  };
  const split = async (at: number) => {
    await queue.current;
    const cur = bytesRef.current;
    if (!cur) return;
    try {
      const a = await extractPages(cur, Array.from({ length: at }, (_, k) => k));
      const b = await extractPages(cur, Array.from({ length: n - at }, (_, k) => at + k));
      const base = stripExt(doc.displayName);
      const ok1 = await host.saveOutput("pdf", a.bytes, `${base}-phan-1.pdf`);
      if (!ok1) return;
      const ok2 = await host.saveOutput("pdf", b.bytes, `${base}-phan-2.pdf`);
      if (ok2) host.notify(`Đã tách thành 2 tệp (trang 1–${at} và ${at + 1}–${n}).`, "success");
    } catch (e) {
      host.notify(`Không tách được: ${(e as Error).message}`, "error");
    }
  };

  useImperativeHandle(ref, () => ({
    serialize: async () => {
      await queue.current; // chờ các thao tác đang chạy để không lưu bản cũ
      if (!bytesRef.current) throw new Error("PDF chưa sẵn sàng");
      return bytesRef.current;
    },
    exportAs: async () => ({}),
    undo: () => void undo(),
    redo: () => void redo(),
    find: () => {
      setMode("view");
      setFindOpen(true);
    },
    zoom: zoomBy,
    focus: () => scroller.current?.focus(),
  }));

  const pickTool = (t: Tool) => {
    setTool(t);
    setMarkMenu(false);
  };

  const onOutline = async (node: OutlineNode) => {
    if (!pdf) return;
    try {
      const dest = typeof node.dest === "string" ? await pdf.getDestination(node.dest) : (node.dest as unknown[] | null);
      if (!dest) return;
      const target = dest[0] as { num: number; gen: number } | number;
      const idx = typeof target === "number" ? target : await pdf.getPageIndex(target);
      goto(idx);
    } catch {
      host.notify("Không mở được mục này (đích không hợp lệ).", "warning");
    }
  };

  const renderOutline = (nodes: OutlineNode[], depth = 0) => (
    <ul className="pf-outline" style={{ paddingLeft: depth ? 12 : 0 }}>
      {nodes.map((o, i) => (
        <li key={i}>
          <button type="button" onClick={() => onOutline(o)} title={o.title}>{o.title}</button>
          {o.items?.length > 0 && renderOutline(o.items, depth + 1)}
        </li>
      ))}
    </ul>
  );

  if (needPassword && !pdf) {
    return (
      <div className="tk-editor pf-root">
        <form
          className="pf-password"
          onSubmit={async (e) => {
            e.preventDefault();
            passwordRef.current = pwInput;
            setPwInput("");
            try {
              await applyBytes(doc.bytes!);
              setNeedPassword(null);
            } catch (err) {
              passwordRef.current = undefined;
              const pw = passwordError(err);
              if (pw) setNeedPassword("incorrect");
              else setLoadError(String((err as Error)?.message ?? err));
            }
          }}
        >
          <Icon name="lock" size={28} />
          <h2>PDF được bảo vệ bằng mật khẩu</h2>
          <p className="pf-muted">“{doc.displayName}” cần mật khẩu để mở. Mật khẩu chỉ dùng trong phiên này, không được lưu.</p>
          {needPassword === "incorrect" && <p className="pf-pw-error" role="alert">Mật khẩu không đúng. Hãy thử lại.</p>}
          <input className="tk-input" type="password" autoFocus autoComplete="off" aria-label="Mật khẩu PDF" value={pwInput} onChange={(e) => setPwInput(e.target.value)} />
          <div className="pf-pw-actions">
            <button type="submit" className="tk-btn tk-btn-primary" disabled={!pwInput}>Mở</button>
          </div>
        </form>
      </div>
    );
  }

  if (loadError) {
    return (
      <div className="tk-editor">
        <Banner kind="error">Không mở được PDF: {loadError}. Tệp gốc không bị thay đổi.</Banner>
      </div>
    );
  }

  const canUndo = history.current.past.length > 0;
  const canRedo = history.current.future.length > 0;
  void histTick;

  return (
    <div className="tk-editor pf-root">
      <Toolbar label="Công cụ PDF">
        <LTool icon="save" label="Lưu bản sao" title="Lưu bản sao (giữ nguyên tệp gốc)" onClick={saveCopy} />
        <LTool icon="print" label="In" disabled title="In PDF: hãy mở bằng trình đọc PDF của hệ thống (chưa hỗ trợ in trực tiếp)" onClick={() => undefined} />
        <Sep />
        <ToolButton icon="undo" label="Hoàn tác" shortcut="Ctrl+Z" onClick={() => void undo()} disabled={!canUndo || busy} />
        <ToolButton icon="redo" label="Làm lại" shortcut="Ctrl+Y" onClick={() => void redo()} disabled={!canRedo || busy} />
        <Sep />
        <LTool icon="layers" label="Di chuyển" active={mode === "view" && tool === "pan"} onClick={() => { setMode("view"); pickTool("pan"); }} />
        <LTool icon="text" label="Chọn" active={mode === "view" && tool === "select"} onClick={() => { setMode("view"); pickTool("select"); }} />
        <div className="pf-split-btn">
          <LTool icon="highlight" label={markKind === "highlight" ? "Bút đánh dấu" : "Gạch chân"} active={mode === "view" && (tool === "highlight" || tool === "underline")} disabled={roAnnot} onClick={() => { setMode("view"); pickTool(markKind); }} title="Chọn đoạn văn bản để tô sáng/gạch chân" />
          <button type="button" className="pf-caret" aria-label="Tùy chọn bút đánh dấu" aria-expanded={markMenu} disabled={roAnnot} onClick={() => setMarkMenu((m) => !m)}>
            ▾
          </button>
          {markMenu && (
            <div className="pf-menu" role="menu">
              <button type="button" role="menuitemradio" aria-checked={markKind === "highlight"} onClick={() => { setMarkKind("highlight"); pickTool("highlight"); }}>Tô sáng</button>
              <button type="button" role="menuitemradio" aria-checked={markKind === "underline"} onClick={() => { setMarkKind("underline"); pickTool("underline"); }}>Gạch chân</button>
              <div className="pf-swatches" role="group" aria-label="Màu">
                {ANNOT_COLORS.map((c, i) => (
                  <button key={c.label} type="button" className={`pf-swatch ${i === colorIdx ? "is-on" : ""}`} style={{ background: c.css }} aria-label={`Màu ${c.label}`} aria-pressed={i === colorIdx} onClick={() => setColorIdx(i)} />
                ))}
              </div>
            </div>
          )}
        </div>
        <LTool icon="note" label="Ghi chú" active={mode === "view" && tool === "note"} disabled={roAnnot} onClick={() => { setMode("view"); pickTool("note"); }} title="Bấm lên trang để đặt ghi chú" />
        <LTool icon="shape" label="Hình" active={mode === "view" && tool === "rect"} disabled={roAnnot} onClick={() => { setMode("view"); pickTool("rect"); }} title="Kéo để vẽ hình chữ nhật" />
        <LTool icon="pen" label="Bút" active={mode === "view" && tool === "ink"} disabled={roAnnot} onClick={() => { setMode("view"); pickTool("ink"); }} title="Vẽ tự do" />
        <LTool icon="trash" label="Xóa" active={mode === "view" && tool === "eraser"} disabled={roAnnot} onClick={() => { setMode("view"); pickTool("eraser"); }} title={annotBlocked ?? "Bấm vào chú thích để xóa"} />
        <LTool icon="shield" label="Che dữ liệu" active={mode === "view" && tool === "redact"} disabled={!!encrypted || !perms.copy || !!orgOff("PDF-06")} onClick={() => { setMode("view"); pickTool("redact"); }} title={orgOff("PDF-06") ?? (encrypted ? "PDF được mã hóa — chưa hỗ trợ" : "Kéo để chọn vùng cần che thật (xóa khỏi tệp), lưu thành bản sao")} />
        <LTool icon="pen" label="Chữ ký ảnh" active={mode === "view" && tool === "sign"} disabled={ro || !!orgOff("PDF-06")} onClick={() => signInput.current?.click()} title={orgOff("PDF-06") ?? editBlocked ?? "Đặt ảnh chữ ký/con dấu lên trang — đây KHÔNG phải chữ ký số"} />
        <input ref={signInput} type="file" accept="image/png,image/jpeg" hidden onChange={(e) => { const f = e.target.files?.[0]; e.target.value = ""; if (f) void pickSignImage(f); }} />
        <Sep />
        <LTool icon="template" label="Tổ chức trang" active={mode === "organize"} onClick={() => setMode((m) => (m === "organize" ? "view" : "organize"))} />
        <LTool icon="search" label="Tìm" onClick={() => { setMode("view"); setFindOpen(true); }} />
        <LTool icon="text" label="Sửa nội dung" active={mode === "view" && tool === "edit"} disabled={ro || !!orgOff("PDF-04")} onClick={() => { setMode("view"); pickTool("edit"); }} title={orgOff("PDF-04") ?? editBlocked ?? "Sửa chữ/ảnh có sẵn, thêm chữ/ảnh mới vào PDF (ghi thật vào nội dung trang, không lớp phủ) — nên Lưu bản sao"} />
        <input
          ref={editImgInput}
          type="file"
          accept="image/png,image/jpeg"
          hidden
          onChange={(e) => {
            const f = e.target.files?.[0];
            const id = editImgTarget.current;
            e.target.value = "";
            if (f && id !== null) void f.arrayBuffer().then((ab) => applyEdit({ kind: "replaceImage", id, bytes: new Uint8Array(ab) }, "Đã thay ảnh (giữ vị trí, vừa khung cũ)."));
          }}
        />
        <input
          ref={addImgInput}
          type="file"
          accept="image/png,image/jpeg"
          hidden
          aria-label="Chọn ảnh để thêm vào trang"
          onChange={(e) => {
            const f = e.target.files?.[0];
            const at = addImgAt.current;
            e.target.value = "";
            // Khung mặc định 160 pt theo hướng màn hình, góc trên-trái tại điểm bấm; ảnh giữ tỉ lệ, nằm gọn trong khung.
            if (f && at) void f.arrayBuffer().then((ab) => applyEdit({ kind: "addImage", box: at, bytes: new Uint8Array(ab) }, "Đã thêm ảnh vào trang."));
          }}
        />
        <LTool icon="eye" label="OCR" active={mode === "ocr" && ocrInitial === "ocr"} disabled={!!orgOff("PDF-05")} onClick={() => { setOcrInitial("ocr"); setMode("ocr"); }} title={orgOff("PDF-05") ?? "Nhận dạng chữ trang scan (chạy trên máy), lưu DOCX/MD/TXT"} />
        <LTool icon="export" label="PDF sang Word" active={mode === "ocr" && ocrInitial === "convert"} disabled={!!orgOff("PDF-05")} onClick={() => { setOcrInitial("convert"); setMode("ocr"); }} title={orgOff("PDF-05") ?? "Chuyển lớp chữ có sẵn sang DOCX (bố cục gần đúng)"} />
      </Toolbar>
      {(info?.hasSignature || doc.warnings.includes("signature")) && <Banner kind="warning">Tài liệu có chữ ký số — mọi thay đổi làm chữ ký mất hiệu lực. Ứng dụng không xác minh chữ ký; hãy dùng “Lưu bản sao” để giữ tệp gốc.</Banner>}
      {editBlocked && encrypted && <Banner kind="info">{editBlocked}</Banner>}
      {!encrypted && !doc.readOnly && !perms.modify && <Banner kind="info">{editBlocked}</Banner>}
      {mode === "view" && tool === "edit" && !ro && (
        <Banner kind="info">
          {editAdd === "text"
            ? "Thêm chữ: bấm vào vị trí trên trang để đặt khung chữ."
            : editAdd === "image"
              ? "Thêm ảnh: bấm vào vị trí trên trang rồi chọn tệp PNG/JPEG."
              : `Sửa nội dung trang ${current + 1}: bấm một đoạn chữ để sửa/xóa, bấm ảnh để thay, xóa, kéo di chuyển hoặc đổi kích thước.`}{" "}
          Thay đổi được ghi thật vào nội dung trang (không lớp phủ); nên dùng “Lưu bản sao” để giữ tệp gốc.
          {editObjs && editObjs.page === current && editObjs.objs.formXObjects > 0 ? ` Trang có ${editObjs.objs.formXObjects} nhóm đối tượng lồng sâu — chữ/ảnh bên trong chưa sửa được.` : ""}
          {!editAdd && editObjs && editObjs.page === current && !editObjs.objs.runs.length && !editObjs.objs.images.length && !editObjs.objs.added.length ? " Trang này không có chữ/ảnh sửa được — có thể thêm chữ/ảnh mới." : ""}{" "}
          <button type="button" className="tk-btn" aria-pressed={editAdd === "text"} disabled={busy} onClick={() => { setEditSel(null); setEditAdd((a) => (a === "text" ? null : "text")); }}>Thêm chữ</button>{" "}
          <button type="button" className="tk-btn" aria-pressed={editAdd === "image"} disabled={busy} onClick={() => { setEditSel(null); setEditAdd((a) => (a === "image" ? null : "image")); }}>Thêm ảnh</button>
        </Banner>
      )}
      {mode === "view" && tool === "redact" && (
        <Banner kind="warning">
          Che dữ liệu: kéo để chọn vùng cần che ({redCount} vùng đang chờ). Khi áp dụng, các trang có vùng che được chuyển thành ảnh đã tô đen — chữ gốc bị xóa khỏi tệp, không chỉ phủ màu.{" "}
          <button type="button" className="tk-btn tk-btn-primary" disabled={!redCount || busy} onClick={() => void applyRedaction()}>
            Che và lưu bản sao…
          </button>{" "}
          <button type="button" className="tk-btn" disabled={!redCount} onClick={() => setRedBoxes(new Map())}>
            Bỏ tất cả
          </button>
        </Banner>
      )}
      {mode === "view" && tool === "sign" && signImg && (
        <Banner kind="info">
          Bấm lên trang để đặt ảnh “{signImg.name}”. Đây là <strong>chữ ký ảnh</strong>, không phải chữ ký số: không có chứng thư và không xác thực người ký.
        </Banner>
      )}
      {mode === "view" && findOpen && (
        <FindBar onFind={(q, d) => void runSearch(q, d)} onClose={() => { setFindOpen(false); setQuery(""); setHits([]); }} count={hits.length} current={hitIdx} showReplace={false} />
      )}
      {mode === "view" && noTextNotice && findOpen && <Banner kind="info">{noTextNotice}</Banner>}
      {!pdf ? (
        <div className="pf-loading" role="status">Đang mở PDF…</div>
      ) : mode === "ocr" ? (
        <OcrView key={ocrInitial} initialMode={ocrInitial} pdf={pdf} sizes={sizes} current={current} fileName={doc.displayName} noTextPages={noTextPages} perms={perms} host={host} onClose={() => setMode("view")} getBytes={() => bytesRef.current} encrypted={encrypted} />
      ) : mode === "organize" ? (
        <Organizer
          pdf={pdf}
          version={version}
          sizes={sizes}
          fileName={doc.displayName}
          readOnly={ro}
          canUndo={canUndo}
          canRedo={canRedo}
          onUndo={() => void undo()}
          onRedo={() => void redo()}
          onRotate={(pages, deg) => void mutate((b) => rotatePages(b, pages, deg))}
          onDelete={(pages) => void mutate((b) => deletePages(b, pages), `Đã xóa ${pages.length} trang.`)}
          onReorder={(order) => void mutate((b) => reorderPages(b, order))}
          onExtract={(pages) => void extract(pages)}
          onSplit={(at) => void split(at)}
          onMerge={(extra, name) => void mutate((b) => mergePdfs([b, extra]), `Đã gộp “${name}” vào cuối tệp.`)}
          onSaveCopy={saveCopy}
          onStatus={setOrgStatus}
        />
      ) : (
        <div className="tk-editor-body pf-body">
          <div className="pf-rail" role="tablist" aria-label="Bảng bên" aria-orientation="vertical">
            {(
              [
                ["thumbs", "template", "Trang"],
                ["outline", "outline", "Dấu trang"],
                ["annots", "note", "Chú thích"],
                ...(fields.length ? ([["forms", "template", "Biểu mẫu"]] as const) : []),
              ] as const
            ).map(([id, icon, label]) => (
              <button key={id} type="button" role="tab" aria-selected={panel === id} className={`pf-rail-btn ${panel === id ? "is-on" : ""}`} title={label} aria-label={label} onClick={() => setPanel(panel === id ? null : id)}>
                <Icon name={icon} size={18} />
              </button>
            ))}
          </div>
          {panel && (
            <aside className="pf-panel" aria-label={panel === "thumbs" ? "Hình thu nhỏ" : panel === "outline" ? "Dấu trang" : panel === "forms" ? "Biểu mẫu" : "Chú thích"}>
              <header className="pf-panel-head">
                <span>{panel === "thumbs" ? "Hình thu nhỏ" : panel === "outline" ? "Dấu trang" : panel === "forms" ? `Biểu mẫu (${fields.length})` : `Chú thích (${annots.length})`}</span>
                <ToolButton icon="close" label="Đóng bảng" onClick={() => setPanel(null)} />
              </header>
              <div className="pf-panel-body">
                {panel === "thumbs" &&
                  sizes.map((s, i) => (
                    <button key={i} type="button" className={`pf-thumb ${i === current ? "is-current" : ""}`} onClick={() => goto(i)} aria-label={`Trang ${i + 1}`} aria-current={i === current ? "page" : undefined}>
                      <Thumb pdf={pdf} version={version} index={i} size={s} width={120} />
                      <span className="pf-thumb-no">{i + 1}</span>
                    </button>
                  ))}
                {panel === "outline" && (outline === null ? <p className="tk-empty">Đang đọc…</p> : outline.length ? renderOutline(outline) : <p className="tk-empty">Tệp không có dấu trang.</p>)}
                {panel === "forms" && (
                  <div className="pf-forms">
                    {fields.some((f) => f.type === "signature") && (
                      <div className="pf-sigs">
                        {fields
                          .filter((f) => f.type === "signature")
                          .map((f) => (
                            <p key={f.name}>
                              <Icon name="shield" size={14} /> <strong>{f.name}</strong>: {f.signed ? "chữ ký số (đã ký — ứng dụng không xác minh)" : "ô chữ ký số trống"}
                            </p>
                          ))}
                      </div>
                    )}
                    {fields
                      .filter((f) => f.type !== "signature" && f.type !== "button" && f.type !== "unknown")
                      .map((f) => {
                        const v = formValues[f.name];
                        const page = f.widgets[0]?.page ?? -1;
                        const dis = ro || f.readOnly || !perms.fillForms;
                        return (
                          <label key={f.name} className="pf-field">
                            <span>
                              {f.name}
                              {f.required && " *"}
                              {page >= 0 && (
                                <button type="button" className="pf-field-go" onClick={(e) => { e.preventDefault(); goto(page); }}>
                                  Trang {page + 1}
                                </button>
                              )}
                            </span>
                            {f.type === "checkbox" ? (
                              <input type="checkbox" checked={!!v} disabled={dis} onChange={(e) => setFormValues((m) => ({ ...m, [f.name]: e.target.checked }))} />
                            ) : f.type === "optionlist" && f.multiSelect ? (
                              <select
                                className="tk-select pf-multi"
                                multiple
                                size={Math.min(6, Math.max(2, f.options.length))}
                                value={Array.isArray(v) ? v : v ? [String(v)] : []}
                                disabled={dis}
                                onChange={(e) => {
                                  const sel = [...e.target.selectedOptions].map((o) => o.value);
                                  setFormValues((m) => ({ ...m, [f.name]: sel }));
                                }}
                              >
                                {f.options.map((o) => (
                                  <option key={o} value={o}>{o}</option>
                                ))}
                              </select>
                            ) : f.type === "radio" || f.type === "dropdown" || f.type === "optionlist" ? (
                              <select className="tk-select" value={Array.isArray(v) ? v[0] ?? "" : String(v ?? "")} disabled={dis} onChange={(e) => setFormValues((m) => ({ ...m, [f.name]: f.type === "optionlist" ? (e.target.value ? [e.target.value] : []) : e.target.value }))}>
                                <option value="">— (bỏ chọn)</option>
                                {f.options.map((o) => (
                                  <option key={o} value={o}>{o}</option>
                                ))}
                              </select>
                            ) : f.multiline ? (
                              <textarea className="tk-input" rows={3} value={String(v ?? "")} maxLength={f.maxLength} disabled={dis} onChange={(e) => setFormValues((m) => ({ ...m, [f.name]: e.target.value }))} />
                            ) : (
                              <input className="tk-input" value={String(v ?? "")} maxLength={f.maxLength} disabled={dis} onChange={(e) => setFormValues((m) => ({ ...m, [f.name]: e.target.value }))} />
                            )}
                          </label>
                        );
                      })}
                    <label className="pf-flatten">
                      <input type="checkbox" checked={flatten} disabled={ro} onChange={(e) => setFlatten(e.target.checked)} /> Làm phẳng biểu mẫu (không sửa được nữa)
                    </label>
                    <button type="button" className="tk-btn tk-btn-primary" disabled={ro || !perms.fillForms || busy} title={editBlocked ?? (!perms.fillForms ? "Tệp không cho phép điền biểu mẫu" : undefined)} onClick={() => void applyForm()}>
                      Áp dụng vào biểu mẫu
                    </button>
                  </div>
                )}
                {panel === "annots" &&
                  (annots.length ? (
                    <ul className="pf-annots">
                      {annots.map((a) => (
                        <li key={`${a.page}-${a.index}`}>
                          <button type="button" className="pf-annot-go" onClick={() => goto(a.page)}>
                            <strong>{SUBTYPE_LABEL[a.subtype] ?? a.subtype}</strong> · Trang {a.page + 1}
                            {a.contents && <span className="pf-annot-text">{a.contents}</span>}
                          </button>
                          {!ro && <ToolButton icon="trash" label="Xóa chú thích" onClick={() => erase(a)} />}
                        </li>
                      ))}
                    </ul>
                  ) : (
                    <p className="tk-empty">Chưa có chú thích. Dùng Bút đánh dấu, Ghi chú, Hình hoặc Bút để thêm.</p>
                  ))}
              </div>
            </aside>
          )}
          <div className="pf-main">
            <div className="pf-viewhead">
              <Icon name="pdf" size={16} className="pf-ico" />
              <span className="pf-fname" title={doc.displayName}>{doc.displayName}</span>
              <span className="pf-spacer" />
              <ToolButton icon="chevronLeft" label="Trang trước" disabled={current <= 0} onClick={() => goto(current - 1)} />
              <input
                className="tk-input pf-pageinput"
                aria-label="Số trang"
                value={pageInput}
                onChange={(e) => setPageInput(e.target.value.replace(/\D/g, ""))}
                onKeyDown={(e) => e.key === "Enter" && goto(Number(pageInput || 1) - 1)}
                onBlur={() => setPageInput(String(current + 1))}
              />
              <span className="pf-muted">/ {n}</span>
              <ToolButton icon="chevronRight" label="Trang sau" disabled={current >= n - 1} onClick={() => goto(current + 1)} />
              <Sep />
              <ToolButton icon="minus" label="Thu nhỏ" onClick={() => zoomBy(-1)} />
              <select
                className="tk-select pf-zoomsel"
                aria-label="Mức thu phóng"
                value={fit !== "none" ? fit : String(scale)}
                onChange={(e) => {
                  const v = e.target.value;
                  if (v === "width" || v === "page") setFit(v);
                  else {
                    setFit("none");
                    setScale(Number(v));
                  }
                }}
              >
                {fit === "none" && !ZOOMS.includes(scale) && <option value={String(scale)}>{Math.round(scale * 100)}%</option>}
                {ZOOMS.map((z) => (
                  <option key={z} value={String(z)}>{Math.round(z * 100)}%</option>
                ))}
                <option value="width">Vừa chiều rộng</option>
                <option value="page">Vừa trang</option>
              </select>
              <ToolButton icon="plus" label="Phóng to" onClick={() => zoomBy(1)} />
              <ToolButton icon="alignJustify" label="Vừa chiều rộng" active={fit === "width"} onClick={() => setFit("width")} />
              <ToolButton icon="freeze" label="Vừa trang" active={fit === "page"} onClick={() => setFit("page")} />
            </div>
            <div
              ref={scroller}
              className={`pf-scroll ${tool === "pan" ? "is-pan" : ""} ${busy ? "is-busy" : ""}`}
              tabIndex={0}
              aria-label="Trang PDF"
              onScroll={onScroll}
              onPointerDown={(e) => {
                if (tool !== "pan" || !scroller.current) return;
                panState.current = { x: e.clientX, y: e.clientY, sl: scroller.current.scrollLeft, st: scroller.current.scrollTop };
                (e.currentTarget as HTMLElement).setPointerCapture(e.pointerId);
              }}
              onPointerMove={(e) => {
                const s = panState.current;
                if (!s || !scroller.current) return;
                scroller.current.scrollLeft = s.sl - (e.clientX - s.x);
                scroller.current.scrollTop = s.st - (e.clientY - s.y);
              }}
              onPointerUp={() => (panState.current = null)}
            >
              {sizes.map((s, i) => (
                <PageView
                  key={i}
                  pdf={pdf}
                  version={version}
                  index={i}
                  size={s}
                  scale={scale}
                  tool={tool}
                  colorIdx={colorIdx}
                  readOnly={tool === "redact" ? !!encrypted : tool === "sign" ? ro : roAnnot}
                  query={query}
                  currentHit={curHit && curHit.page === i ? curHit.n : -1}
                  existing={annots.filter((a) => a.page === i)}
                  selected={i === current}
                  onAnnot={addAnnots}
                  onErase={erase}
                  onNoText={onNoText}
                  registerEl={registerEl}
                  boxes={redBoxes.get(i)}
                  fields={panel === "forms" ? fields.flatMap((f) => f.widgets.filter((w) => w.page === i).map((w) => ({ name: f.name, rect: w.rect }))) : undefined}
                  onRegion={(page, rect) => setRedBoxes((m) => new Map(m).set(page, [...(m.get(page) ?? []), rect]))}
                  onRemoveBox={(page, k) => setRedBoxes((m) => { const x = new Map(m); const arr = (x.get(page) ?? []).filter((_, j) => j !== k); if (arr.length) x.set(page, arr); else x.delete(page); return x; })}
                  onPoint={placeSign}
                  edit={
                    tool === "edit" && editObjs && editObjs.page === i && editObjs.version === version
                      ? {
                          objects: editObjs.objs,
                          selected: editSel,
                          readOnly: ro,
                          busy,
                          onSelect: setEditSel,
                          adding: editAdd,
                          onText: (id, text, force) => applyEdit({ kind: "text", id, text, ...(force ? { forceSubstitute: true } : {}) }, "Đã sửa chữ."),
                          onDeleteText: (id) => applyEdit({ kind: "deleteText", id }, "Đã xóa đoạn chữ."),
                          onDeleteImage: (id) => applyEdit({ kind: "deleteImage", id }, "Đã xóa ảnh."),
                          onReplaceImage: (id) => {
                            editImgTarget.current = id;
                            editImgInput.current?.click();
                          },
                          onMoveImage: (id, box) => applyEdit({ kind: "moveImage", id, box }, "Đã di chuyển/đổi kích thước ảnh."),
                          onAddText: (spec) => applyEdit({ kind: "addText", ...spec }, "Đã thêm chữ vào trang."),
                          onPlaceImage: (box) => {
                            addImgAt.current = box;
                            addImgInput.current?.click();
                          },
                          onEditAdded: (id, patch) => applyEdit({ kind: "editAdded", id, ...patch }, "Đã cập nhật nội dung đã thêm."),
                          onDeleteAdded: (id) => applyEdit({ kind: "deleteAdded", id }, "Đã xóa nội dung đã thêm."),
                          onCancelAdd: () => setEditAdd(null),
                        }
                      : undefined
                  }
                />
              ))}
            </div>
          </div>
        </div>
      )}
    </div>
  );
});

/** Lỗi sửa đối tượng PDF → câu tiếng Việt. */
function editErrText(e: unknown): string {
  const d = (e as { detail?: string }).detail;
  switch (d) {
    case "pdf.encrypted":
      return "PDF được mã hóa — chưa hỗ trợ sửa";
    case "pdf.pageChanged":
      return "trang đã thay đổi kể từ lúc chọn, hãy chọn lại";
    case "pdf.textRun":
    case "pdf.image":
      return "không còn tìm thấy đối tượng đã chọn, hãy chọn lại";
    case "pdf.imageBox":
      return "khung ảnh không hợp lệ";
    case "pdf.load":
      return "không đọc được cấu trúc PDF";
    case "pdf.type3":
      return "chữ dùng phông Type3 (glyph vẽ bằng lệnh) — chỉ sửa được khi đồng ý thay phông";
    case "pdf.addTooManyLines":
      return "chữ quá nhiều dòng (tối đa 2000 dòng một khung)";
    case "pdf.formConflict":
      return "hai chỗ đặt của cùng một nhóm đối tượng cùng sửa một đoạn — hãy sửa từng lần";
    case "pdf.added":
      return "không còn tìm thấy khung đã thêm, hãy chọn lại";
    case "pdf.addBox":
      return "khung đặt chữ/ảnh không hợp lệ";
    case "pdf.addSize":
      return "cỡ chữ không hợp lệ";
    case "pdf.addText":
      return "chữ trống hoặc quá dài (tối đa 5000 ký tự)";
    case "pdf.addFont":
    case "pdf.addColor":
    case "pdf.addAlign":
      return "định dạng chữ không hợp lệ";
    case "pdf.resources":
      return "tài nguyên trang không hợp lệ";
    case "pdf.contentFilter":
      return "luồng nội dung trang dùng bộ lọc nén không đọc được — không sửa để tránh mất nội dung";
    case "pdf.contentTooLarge":
      return "nội dung trang quá lớn (trên 64 MB sau giải nén)";
    case "pdf.timeout":
      return "xử lý trang quá lâu (trên 60 giây) — đã dừng";
    case "pdf.worker":
      return "tiến trình xử lý PDF gặp lỗi";
  }
  if (d?.startsWith("pdf.addGlyphs:")) return `phông chữ không có ký tự: ${[...d.slice("pdf.addGlyphs:".length)].map((c) => `“${c}”`).join(" ")} — hãy bỏ các ký tự này`;
  if (d?.startsWith("image.")) return "ảnh thay thế không đọc được hoặc quá lớn (chỉ PNG/JPEG)";
  return String((e as Error)?.message ?? e);
}

/** Giá trị ban đầu cho ô biểu mẫu: danh sách chọn nhiều giữ mảng, các loại khác là chuỗi/boolean. */
function initialFormValue(f: FormField): string | boolean | string[] {
  if (typeof f.value === "boolean") return f.value;
  if (f.type === "optionlist") return Array.isArray(f.value) ? f.value : f.value ? [f.value] : [];
  if (Array.isArray(f.value)) return f.value[0] ?? "";
  return f.value ?? "";
}
