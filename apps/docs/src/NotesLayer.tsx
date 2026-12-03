/**
 * Chú thích cuối trang trên màn hình soạn + hộp sửa chú thích / trường / công thức.
 * - Dàn trang và vị trí chú thích: pagination.ts (cùng logic với bản PDF).
 * - Bấm chú thích → nhảy tới tham chiếu; bấm tham chiếu → cuộn tới chú thích. Bấm đúp chú thích để sửa chữ
 *   (ghi lại vào word/footnotes.xml khi lưu, qua `footnoteEdits`).
 */
import { useCallback, useEffect, useRef, useState, type RefObject } from "react";
import type { Editor } from "@tiptap/react";
import katex from "katex";
import "katex/dist/katex.min.css";
import { Button, Field, Modal, escapeHtml } from "@taki/ui";
import { computeFieldResult, fieldEditProblem, formatNumber, latexToOmml, type InlineObjInfo, type NotePara, type PrintInfo } from "@taki/docx-engine";
import { computeLayout, newLayoutCache, pageLabels, paginationKey, sameSpacers, type Dims, type LayoutResult, type PageNotes } from "./pagination";
import { noteParasHtml } from "./NoteEditor";

/** HTML nội dung chú thích (nhãn ở chỗ `sup.tk-fnlabel` hoặc đầu đoạn đầu). */
export function footnoteBody(id: string, label: string, print: PrintInfo | undefined, edits: Record<string, NotePara[]>): string | null {
  const lab = `<sup class="dx-fnlab">${escapeHtml(label)}</sup>`;
  if (edits[id]) return noteParasHtml(edits[id], lab);
  const html = print?.footnotesHtml?.[id];
  if (html !== undefined) {
    let used = false;
    let h = html.replace(/<sup class="tk-fnlabel"><\/sup>/g, () => (used ? "" : ((used = true), lab)));
    if (!used) h = /^<div\b[^>]*>/.test(h) ? h.replace(/^<div\b[^>]*>/, (m) => `${m}${lab} `) : `${lab} ${h}`;
    return h;
  }
  const paras = print?.footnotes?.[id];
  return paras ? `${lab} ${paras.map((t) => escapeHtml(t)).join("<br>")}` : null;
}

/** Vị trí tham chiếu chú thích `fn:<id>` trong tài liệu. */
export function findNoteRef(editor: Editor, id: string): number | null {
  let found: number | null = null;
  editor.state.doc.descendants((n, pos) => {
    if (found !== null) return false;
    if (n.type.name === "noteRef" && n.attrs.key === `fn:${id}`) found = pos;
    return true;
  });
  return found;
}

const flash = (el: Element | null) => {
  if (!el) return;
  el.classList.remove("is-flash");
  void (el as HTMLElement).offsetWidth;
  el.classList.add("is-flash");
};

/**
 * Dàn trang + chú thích: đo sau khi gõ (trì hoãn 300 ms), khi khung trang đổi cỡ và khi thiết lập trang đổi.
 * Trả về kết quả dàn trang (null khi chưa đo) và hàm yêu cầu đo lại.
 */
export function usePageLayout(editor: Editor | null, pageRef: RefObject<HTMLDivElement | null>, measureRef: RefObject<HTMLDivElement | null>, dims: Dims, print: PrintInfo | undefined, noteEdits: Record<string, NotePara[]>) {
  const [layout, setLayout] = useState<LayoutResult | null>(null);
  const cache = useRef(new Map<string, { html: string; h: number }>());
  /** Số đo dòng/hàng theo nút (khối không sửa không đo lại). */
  const lineCache = useRef(newLayoutCache());
  const sepH = useRef(0);
  const passes = useRef(0);
  const timer = useRef<ReturnType<typeof setTimeout>>();
  const dimsKey = `${dims.w}x${dims.h}/${dims.mt}/${dims.mb}/${dims.ml}/${dims.mr}`;
  const state = useRef({ dims, print, noteEdits });
  state.current = { dims, print, noteEdits };

  const run = useCallback(() => {
    const page = pageRef.current;
    const host = measureRef.current;
    if (!editor || editor.isDestroyed || !page || !host) return;
    // Đang gõ bằng bộ gõ (IME): không đổi phần đệm giữa chừng — đo lại sau.
    if (editor.view.composing) {
      clearTimeout(timer.current);
      timer.current = setTimeout(run, 300);
      return;
    }
    const t0 = performance.now();
    const { dims: d, print: pi, noteEdits: ed } = state.current;
    if (!sepH.current) {
      host.innerHTML = '<div class="dx-fnsep"></div>';
      sepH.current = Math.max(1, (host.firstChild as HTMLElement).getBoundingClientRect().height / (page.getBoundingClientRect().height / page.offsetHeight || 1)) + 4;
      host.innerHTML = "";
    }
    const scale = page.offsetHeight ? page.getBoundingClientRect().height / page.offsetHeight : 1;
    // Đo một lượt mọi chú thích chưa có trong bộ nhớ đệm (một lần dàn trang cho cả lô, không đo xen kẽ).
    const ids = new Set<string>();
    editor.state.doc.descendants((n) => {
      if (n.type.name === "noteRef" && String(n.attrs.key).startsWith("fn:")) ids.add(String(n.attrs.key).slice(3));
      return true;
    });
    const miss: { id: string; html: string }[] = [];
    for (const id of ids) {
      const html = footnoteBody(id, "0", pi, ed);
      if (html !== null && cache.current.get(id)?.html !== html) miss.push({ id, html });
    }
    if (miss.length) {
      host.innerHTML = miss.map((m) => `<div class="dx-fnote">${m.html}</div>`).join("");
      const els = [...host.children] as HTMLElement[];
      const hs = els.map((el) => el.getBoundingClientRect().height / (scale || 1));
      miss.forEach((m, k) => cache.current.set(m.id, { html: m.html, h: hs[k] ?? 0 }));
      host.innerHTML = "";
    }
    const noteHeight = (id: string): number | null => {
      const html = footnoteBody(id, "0", pi, ed);
      if (html === null) return null;
      return cache.current.get(id)?.h ?? 0;
    };
    const res = computeLayout({ view: editor.view, page, dims: d, noteHeight, sepHeight: sepH.current, cache: lineCache.current });
    // Đánh số lại mỗi trang (footnotePr/numRestart = eachPage): nhãn theo trang của tham chiếu, như bản PDF.
    let labels: Record<string, string> = {};
    if (pi?.footnoteRestart === "eachPage") {
      labels = pageLabels(res.order, res.refPage, (n) => formatNumber(n, pi.footnoteFmt), pi.customMarks ?? {});
      for (const pn of res.notes) pn.items = pn.items.map((it) => (labels[it.id] !== undefined ? { ...it, label: labels[it.id] } : it));
    }
    const st = paginationKey.getState(editor.state);
    const cur = st?.spacers ?? [];
    const sameLabels = JSON.stringify(st?.labels ?? {}) === JSON.stringify(labels);
    if (!sameSpacers(cur, res.spacers) || !sameLabels) {
      if (passes.current++ < 4) {
        editor.view.dispatch(editor.state.tr.setMeta(paginationKey, { spacers: res.spacers, labels }).setMeta("addToHistory", false));
        // Lượt kiểm lại sau khi phần đệm mới đã vẽ (dàn trang hội tụ khi hai lượt liên tiếp cho cùng kết quả).
        clearTimeout(timer.current);
        timer.current = setTimeout(run, 60);
      }
    } else passes.current = 0;
    // Thời gian một lượt dàn trang (E2E đọc để kiểm hiệu năng).
    page.dataset.tkLayoutMs = String(Math.round(performance.now() - t0));
    page.dataset.tkSplits = `${res.splits.lines}/${res.splits.rows}`;
    setLayout((prev) => (prev && JSON.stringify(prev.notes) === JSON.stringify(res.notes) && prev.pages === res.pages && JSON.stringify(prev.refPage) === JSON.stringify(res.refPage) ? prev : res));
  }, [editor, pageRef, measureRef]);

  const schedule = useCallback(
    (delay = 300) => {
      clearTimeout(timer.current);
      timer.current = setTimeout(run, delay);
    },
    [run],
  );

  useEffect(() => {
    if (!editor) return;
    const onUpdate = () => {
      passes.current = 0;
      schedule(300);
    };
    editor.on("update", onUpdate);
    schedule(50);
    return () => {
      editor.off("update", onUpdate);
      clearTimeout(timer.current);
    };
  }, [editor, schedule]);

  useEffect(() => {
    passes.current = 0;
    cache.current.clear();
    lineCache.current = newLayoutCache();
    sepH.current = 0;
    schedule(30);
  }, [dimsKey, schedule]);

  useEffect(() => {
    passes.current = 0;
    schedule(30);
  }, [noteEdits, print, schedule]);

  useEffect(() => {
    const page = pageRef.current;
    if (!page) return;
    const ro = new ResizeObserver(() => schedule(200));
    ro.observe(page);
    void document.fonts?.ready.then(() => {
      cache.current.clear();
      lineCache.current = newLayoutCache();
      schedule(30);
    });
    return () => ro.disconnect();
  }, [pageRef, schedule]);

  return { layout, relayout: schedule };
}

/** Vùng chú thích cuối mỗi trang (đặt tuyệt đối trong khung trang). */
export function FootnoteAreas({ notes, dims, print, noteEdits, readOnly, onJump, onEdit }: { notes: PageNotes[]; dims: Dims; print: PrintInfo | undefined; noteEdits: Record<string, NotePara[]>; readOnly: boolean; onJump: (id: string) => void; onEdit: (id: string) => void }) {
  // Bấm một lần = nhảy tới tham chiếu (chờ ngắn để phân biệt với bấm đúp = sửa: không đưa tiêu điểm về trình soạn
  // ngay trước khi hộp sửa mở).
  const clickTimer = useRef<ReturnType<typeof setTimeout>>();
  useEffect(() => () => clearTimeout(clickTimer.current), []);
  return (
    <>
      {notes.map((pn) => (
        <div key={pn.page} className="dx-fnarea" data-page={pn.page + 1} style={{ top: (pn.page + 1) * dims.h - dims.mb - pn.height, left: dims.ml, width: dims.w - dims.ml - dims.mr }} role="note" aria-label={`Chú thích cuối trang ${pn.page + 1}`}>
          <div className={`dx-fnsep${pn.contSep ? " is-cont" : ""}`} />
          {pn.items.map((it) => (
            <div
              key={it.id}
              className="dx-fnote"
              data-fn={it.id}
              title={readOnly ? "Bấm để tới tham chiếu" : "Bấm để tới tham chiếu · bấm đúp để sửa chú thích"}
              onClick={(e) => {
                clearTimeout(clickTimer.current);
                if (e.detail > 1) return;
                clickTimer.current = setTimeout(() => onJump(it.id), readOnly ? 0 : 250);
              }}
              onDoubleClick={(e) => {
                e.preventDefault();
                clearTimeout(clickTimer.current);
                if (!readOnly) onEdit(it.id);
              }}
              dangerouslySetInnerHTML={{ __html: footnoteBody(it.id, it.label, print, noteEdits) ?? "" }}
            />
          ))}
        </div>
      ))}
    </>
  );
}

/** Cuộn tới chú thích của tham chiếu (bấm vào tham chiếu trong văn bản). */
export function revealNote(page: HTMLElement | null, id: string): boolean {
  const el = page?.querySelector(`.dx-fnote[data-fn="${CSS.escape(id)}"]`) ?? null;
  if (!el) return false;
  el.scrollIntoView({ block: "center", behavior: "smooth" });
  flash(el);
  return true;
}

/** Nhảy tới tham chiếu của chú thích. */
export function revealRef(editor: Editor, id: string): void {
  const pos = findNoteRef(editor, id);
  if (pos === null) return;
  editor.chain().focus().setNodeSelection(pos).scrollIntoView().run();
  flash(editor.view.nodeDOM(pos) as Element | null);
}

export { NoteEditDialog } from "./NoteEditor";

export interface ObjEdit {
  kind: "field" | "equation";
  code: string;
  result: string | null;
  omml?: string;
}

/** Xem trước công thức bằng KaTeX (lỗi → thông báo). */
export function katexHtml(latex: string, display = false): string {
  return katex.renderToString(latex, { throwOnError: false, displayMode: display, output: "html", strict: "ignore", trust: false, maxSize: 20, maxExpand: 200 });
}

/** Công thức dạng MathML (Chromium vẽ sẵn, không cần phông KaTeX) — dùng cho PDF/In. */
export function katexMathMl(latex: string, display = false): string {
  return katex.renderToString(latex, { throwOnError: false, displayMode: display, output: "mathml", strict: "ignore", trust: false, maxSize: 20, maxExpand: 200 });
}

/** Hộp sửa ô trường / công thức. */
export function ObjectEditDialog({ info, label, ctx, onSave, onClose, insert }: { info: InlineObjInfo; label: string; ctx: { page: number; pages: number }; onSave: (e: ObjEdit) => void; onClose: () => void; insert?: boolean }) {
  const [code, setCode] = useState(info.code);
  const isEq = info.kind === "equation";
  // Chèn mới (Chèn → Công thức): mở với mã và nhãn trống.
  const inserting = insert ?? (!info.code && !label);
  let err = "";
  let omml = "";
  if (isEq) {
    try {
      omml = latexToOmml(code, info.display);
    } catch (e) {
      err = (e as Error).message;
    }
  }
  const result = isEq ? null : computeFieldResult(code, { page: ctx.page, pages: ctx.pages });
  if (!isEq && code.trim()) err = fieldEditProblem(code) ?? "";
  return (
    <Modal
      title={isEq ? (inserting ? "Chèn công thức" : "Sửa công thức") : inserting ? "Chèn trường" : "Sửa mã trường"}
      onClose={onClose}
      footer={
        <>
          <Button onClick={onClose}>Hủy</Button>
          <Button variant="primary" disabled={!!err || !code.trim()} onClick={() => onSave(isEq ? { kind: "equation", code, result: null, omml } : { kind: "field", code: code.trim(), result })}>
            Áp dụng
          </Button>
        </>
      }
    >
      {isEq ? (
        <>
          <Field label="Công thức (LaTeX)" hint="Hỗ trợ \\frac{a}{b}, x^2, x_i, \\sqrt[n]{x}, \\sum_{i=1}^{n}, \\int, \\begin{pmatrix}…\\end{pmatrix}, \\left( … \\right), chữ Hy Lạp, \\le \\ge \\ne \\pm…">
            <textarea className="tk-input dx-eq-edit" rows={3} value={code} onChange={(e) => setCode(e.target.value)} spellCheck={false} aria-label="Mã LaTeX của công thức" />
          </Field>
          {info.lossy && <p className="dx-eq-warn">Công thức gốc có thành phần chưa chuyển được sang LaTeX (dấu, khung…) — nếu áp dụng, các thành phần này được thay bằng chữ thường.</p>}
          <div className="dx-eq-preview" aria-live="polite">{err ? <span className="dx-eq-err">{err}</span> : <span dangerouslySetInnerHTML={{ __html: katexHtml(code, true) }} />}</div>
        </>
      ) : (
        <>
          <Field label="Mã trường" hint='Ví dụ: DATE \@ "dd/MM/yyyy" · TIME \@ "HH:mm" · PAGE · NUMPAGES · MERGEFIELD HoTen · REF TenDauTrang \h · SEQ Bang'>
            <input className="tk-input dx-field-edit" value={code} onChange={(e) => setCode(e.target.value)} spellCheck={false} aria-label="Mã trường" />
          </Field>
          {err && <p className="dx-eq-err" role="alert">{err}</p>}
          <p className="dx-field-result">
            Kết quả hiển thị: <b>{result ?? label}</b>
            {result === null && " (Word sẽ tính lại khi mở tệp)"}
          </p>
        </>
      )}
    </Modal>
  );
}
