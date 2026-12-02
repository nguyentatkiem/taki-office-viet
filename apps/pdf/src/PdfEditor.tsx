import { forwardRef, useCallback, useEffect, useImperativeHandle, useMemo, useRef, useState } from "react";
import { PDFDocument, PageSizes } from "pdf-lib";
import { Banner, FindBar, Icon, ToolButton, Toolbar, Sep, type EditorHandle, type EditorProps } from "@taki/ui";
import { vnFindAll } from "@taki/vn-tools";
import { stripExt } from "@taki/core";
import {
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
import { loadPdf, pageSizes, type PDFDocumentProxy, type PageSize } from "./pdfjs";
import { PageView, Thumb } from "./PageView";
import { Organizer } from "./Organizer";
import { ANNOT_COLORS, LISTED_SUBTYPES, SUBTYPE_LABEL, type Tool } from "./model";

const WARN_TEXT: Record<PdfWarning, string> = {
  signatureInvalidated: "chữ ký số sẽ mất hiệu lực",
  formMayBeLost: "biểu mẫu có thể bị mất",
  outlineMayBeLost: "dấu trang (mục lục) có thể bị mất",
  linksRemoved: "liên kết tới trang không còn trong tệp đã được gỡ",
};

const ZOOMS = [0.5, 0.75, 1, 1.25, 1.5, 2, 3];
type Panel = "thumbs" | "outline" | "annots" | null;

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
  const [mode, setMode] = useState<"view" | "organize">("view");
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
    const proxy = await loadPdf(b);
    const sz = await pageSizes(proxy);
    let inf: PdfInfo | null = null;
    let list: ExistingAnnotation[] = [];
    try {
      inf = await pdfInfo(b);
      list = await listAnnotations(b);
    } catch {
      /* pdf-lib không đọc được một số PDF đặc biệt: vẫn xem được bằng pdf.js */
    }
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
        if (!dead) setLoadError(String((e as Error)?.message ?? e));
      }
    })();
    return () => {
      dead = true;
    };
  }, [doc.bytes, applyBytes]);

  useEffect(() => () => void pdf?.destroy(), [pdf]);

  const ro = doc.readOnly;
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
    return `Không tìm được trong trang ${list.join(", ")} vì trang không có lớp chữ (bản scan). OCR thuộc bản nâng cao (P1).`;
  }, [query, noTextPages]);

  useEffect(() => {
    if (!active) return;
    host.setStatus(mode === "organize" ? orgStatus : `${n} trang · Trang ${current + 1}/${n} · ${Math.round(scale * 100)}%`);
  }, [active, host, mode, orgStatus, n, current, scale]);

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
        <LTool icon="print" label="In" onClick={() => host.command("print")} />
        <Sep />
        <ToolButton icon="undo" label="Hoàn tác" shortcut="Ctrl+Z" onClick={() => void undo()} disabled={!canUndo || busy} />
        <ToolButton icon="redo" label="Làm lại" shortcut="Ctrl+Y" onClick={() => void redo()} disabled={!canRedo || busy} />
        <Sep />
        <LTool icon="layers" label="Di chuyển" active={mode === "view" && tool === "pan"} onClick={() => { setMode("view"); pickTool("pan"); }} />
        <LTool icon="text" label="Chọn" active={mode === "view" && tool === "select"} onClick={() => { setMode("view"); pickTool("select"); }} />
        <div className="pf-split-btn">
          <LTool icon="highlight" label={markKind === "highlight" ? "Bút đánh dấu" : "Gạch chân"} active={mode === "view" && (tool === "highlight" || tool === "underline")} disabled={ro} onClick={() => { setMode("view"); pickTool(markKind); }} title="Chọn đoạn văn bản để tô sáng/gạch chân" />
          <button type="button" className="pf-caret" aria-label="Tùy chọn bút đánh dấu" aria-expanded={markMenu} disabled={ro} onClick={() => setMarkMenu((m) => !m)}>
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
        <LTool icon="note" label="Ghi chú" active={mode === "view" && tool === "note"} disabled={ro} onClick={() => { setMode("view"); pickTool("note"); }} title="Bấm lên trang để đặt ghi chú" />
        <LTool icon="shape" label="Hình" active={mode === "view" && tool === "rect"} disabled={ro} onClick={() => { setMode("view"); pickTool("rect"); }} title="Kéo để vẽ hình chữ nhật" />
        <LTool icon="pen" label="Bút" active={mode === "view" && tool === "ink"} disabled={ro} onClick={() => { setMode("view"); pickTool("ink"); }} title="Vẽ tự do" />
        <LTool icon="trash" label="Xóa" active={mode === "view" && tool === "eraser"} disabled={ro} onClick={() => { setMode("view"); pickTool("eraser"); }} title="Bấm vào chú thích để xóa" />
        <Sep />
        <LTool icon="template" label="Tổ chức trang" active={mode === "organize"} onClick={() => setMode((m) => (m === "organize" ? "view" : "organize"))} />
        <LTool icon="search" label="Tìm" onClick={() => { setMode("view"); setFindOpen(true); }} />
        <ToolButton icon="text" label="Sửa nội dung" disabled title="Sửa nội dung: chưa sửa trực tiếp chữ/ảnh trong PDF ở bản này (PDF-04). Ứng dụng không dùng lớp phủ để giả là đã sửa." />
        <ToolButton icon="eye" label="OCR" disabled title="OCR thuộc bản nâng cao (P1 · PDF-05) — chưa có trong bản này. Ứng dụng không tạo chữ dự đoán." />
        <ToolButton icon="export" label="Chuyển đổi" disabled title="Chuyển PDF sang DOCX/XLSX thuộc bản nâng cao (P1 · PDF-05)." />
      </Toolbar>
      {(info?.hasSignature || doc.warnings.includes("signature")) && <Banner kind="warning">PDF có chữ ký số. Mọi thay đổi sẽ làm chữ ký mất hiệu lực — hãy dùng “Lưu bản sao” để giữ tệp gốc.</Banner>}
      {mode === "view" && findOpen && (
        <FindBar onFind={(q, d) => void runSearch(q, d)} onClose={() => { setFindOpen(false); setQuery(""); setHits([]); }} count={hits.length} current={hitIdx} showReplace={false} />
      )}
      {mode === "view" && noTextNotice && findOpen && <Banner kind="info">{noTextNotice}</Banner>}
      {!pdf ? (
        <div className="pf-loading" role="status">Đang mở PDF…</div>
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
              ] as const
            ).map(([id, icon, label]) => (
              <button key={id} type="button" role="tab" aria-selected={panel === id} className={`pf-rail-btn ${panel === id ? "is-on" : ""}`} title={label} aria-label={label} onClick={() => setPanel(panel === id ? null : id)}>
                <Icon name={icon} size={18} />
              </button>
            ))}
          </div>
          {panel && (
            <aside className="pf-panel" aria-label={panel === "thumbs" ? "Hình thu nhỏ" : panel === "outline" ? "Dấu trang" : "Chú thích"}>
              <header className="pf-panel-head">
                <span>{panel === "thumbs" ? "Hình thu nhỏ" : panel === "outline" ? "Dấu trang" : `Chú thích (${annots.length})`}</span>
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
                  readOnly={ro}
                  query={query}
                  currentHit={curHit && curHit.page === i ? curHit.n : -1}
                  existing={annots.filter((a) => a.page === i)}
                  selected={i === current}
                  onAnnot={addAnnots}
                  onErase={erase}
                  onNoText={onNoText}
                  registerEl={registerEl}
                />
              ))}
            </div>
          </div>
        </div>
      )}
    </div>
  );
});
