import { forwardRef, useCallback, useEffect, useImperativeHandle, useMemo, useRef, useState } from "react";
import { markdown as mdLang } from "@codemirror/lang-markdown";
import { AiBatchPanel, AiPanel, orgOff, Icon, ToolButton, Toolbar, ToolGroup, Sep, type EditorHandle, type EditorProps } from "@taki/ui";
import { markdownOutline, renderMarkdown, wordCount, type OutlineItem } from "@taki/markup";
import { exportDocx } from "@taki/docx-engine";
import { formatBytes } from "@taki/i18n";
import { SourcePane, type SourcePaneHandle } from "../../html/src/source-pane";
import { decodeSource, encodeSource, textSaveWarnings } from "../../html/src/text-codec";
import { LabeledTool } from "../../html/src/HtmlEditor";
import { buildPreview } from "./preview";
import { richPreview, richPrintHtml, richStandaloneHtml } from "./rich";
import { applyBlocks, applyRange, captureBlocks, captureRange, rangeIsStale, type AiBlock, type AiRange } from "../../html/src/ai-range";
import { currentHeading, insertBlock, setHeading, TABLE_TEMPLATE, toggleLinePrefix, wrap } from "./commands";

export const NEW_MARKDOWN = "# Ghi chú mới\n\nNội dung ghi chú. Dùng **đậm**, *nghiêng*, `mã` và [liên kết](https://example.com).\n\n## Việc cần làm\n\n- [ ] Việc thứ nhất\n- [x] Việc đã xong\n";

interface TreeNode {
  item: OutlineItem;
  children: TreeNode[];
}

function buildTree(items: OutlineItem[]): TreeNode[] {
  const roots: TreeNode[] = [];
  const stack: TreeNode[] = [];
  for (const item of items) {
    const node = { item, children: [] };
    while (stack.length && stack[stack.length - 1].item.level >= item.level) stack.pop();
    (stack.length ? stack[stack.length - 1].children : roots).push(node);
    stack.push(node);
  }
  return roots;
}

function OutlineTree({ nodes, onPick, collapsed, toggle }: { nodes: TreeNode[]; onPick: (i: OutlineItem) => void; collapsed: Set<string>; toggle: (id: string) => void }) {
  return (
    <ul className="mx-tree" role="group">
      {nodes.map((n) => {
        const key = `${n.item.id}@${n.item.line}`;
        const closed = collapsed.has(key);
        return (
          <li key={key} role="treeitem" aria-expanded={n.children.length ? !closed : undefined}>
            <div className={`mx-tree-row mx-lv${n.item.level}`}>
              {n.children.length ? (
                <button type="button" className="mx-twisty" aria-label={closed ? "Mở rộng" : "Thu gọn"} onClick={() => toggle(key)}>
                  {closed ? "▸" : "▾"}
                </button>
              ) : (
                <span className="mx-twisty" />
              )}
              <button type="button" className="mx-tree-link" onClick={() => onPick(n.item)} title={n.item.text}>
                {n.item.text || "(trống)"}
              </button>
            </div>
            {!closed && n.children.length > 0 && <OutlineTree nodes={n.children} onPick={onPick} collapsed={collapsed} toggle={toggle} />}
          </li>
        );
      })}
    </ul>
  );
}

export const MarkdownEditor = forwardRef<EditorHandle, EditorProps>(function MarkdownEditor({ doc, host, active }, ref) {
  const initial = useMemo(() => (doc.bytes ? decodeSource(doc.bytes) : { text: NEW_MARKDOWN, meta: { bom: false, eol: "\n" as const, encoding: "utf-8" as const } }), [doc.bytes]);
  const src = useRef(initial.text);
  const pane = useRef<SourcePaneHandle>(null);
  const frame = useRef<HTMLIFrameElement>(null);
  const [showPreview, setShowPreview] = useState(true);
  const [split, setSplit] = useState(true);
  const [outlineOpen, setOutlineOpen] = useState(true);
  const [syncScroll, setSyncScroll] = useState(true);
  const [preview, setPreview] = useState(() => buildPreview(initial.text));
  const [outline, setOutline] = useState(() => markdownOutline(initial.text));
  const [collapsed, setCollapsed] = useState<Set<string>>(new Set());
  const [cursor, setCursor] = useState({ line: 1, col: 1 });
  const [heading, setHeadingState] = useState(0);
  const [stats, setStats] = useState(() => ({ words: wordCount(initial.text), bytes: new TextEncoder().encode(initial.text).length }));
  const [fontSize, setFontSize] = useState(13.5);
  const timer = useRef<ReturnType<typeof setTimeout>>();
  const pendingScroll = useRef<number | null>(null);
  const gen = useRef(0);
  const [aiRange, setAiRange] = useState<AiRange | null>(null);
  const [aiBatch, setAiBatch] = useState<{ blocks: AiBlock[]; scope: string } | null>(null);

  /** Xem trước có công thức (KaTeX) và sơ đồ (Mermaid) — dựng bất đồng bộ, chỉ nhận kết quả mới nhất. */
  const renderPreview = useCallback((text: string) => {
    const g = ++gen.current;
    void richPreview(text).then(
      (h) => g === gen.current && setPreview(h),
      () => undefined,
    );
  }, []);
  useEffect(() => renderPreview(initial.text), [initial.text, renderPreview]);

  const refresh = useCallback(() => {
    pendingScroll.current = pendingScroll.current ?? (pane.current?.view ? pane.current.view.state.doc.lineAt(pane.current.view.lineBlockAtHeight(pane.current.view.scrollDOM.scrollTop).from).number - 1 : 0);
    renderPreview(src.current);
    setOutline(markdownOutline(src.current));
    setStats({ words: wordCount(src.current), bytes: new TextEncoder().encode(src.current).length });
  }, []);

  const onChange = useCallback(
    (text: string) => {
      src.current = text;
      host.changed();
      clearTimeout(timer.current);
      timer.current = setTimeout(refresh, 300);
    },
    [host, refresh],
  );
  useEffect(() => () => clearTimeout(timer.current), []);

  useEffect(() => {
    if (active) host.setStatus(`Markdown · ${formatBytes(stats.bytes)} · ${stats.words} từ · Dòng ${cursor.line}, Cột ${cursor.col} · UTF-8${initial.meta.bom ? " BOM" : ""} · ${initial.meta.eol === "\r\n" ? "CRLF" : "LF"}`);
  }, [active, host, stats, cursor, initial.meta]);

  /** Cuộn preview tới khối có data-line gần nhất ≤ line (iframe allow-same-origin, không cho script). */
  const scrollPreviewTo = useCallback((line: number, smooth = false) => {
    const d = frame.current?.contentDocument;
    if (!d) return;
    const els = [...d.querySelectorAll<HTMLElement>("[data-line]")];
    let best: HTMLElement | null = null;
    for (const el of els) {
      if (Number(el.dataset.line) <= line) best = el;
      else break;
    }
    if (best) d.defaultView?.scrollTo({ top: best.offsetTop - 12, behavior: smooth ? "smooth" : "auto" });
    else d.defaultView?.scrollTo({ top: 0 });
  }, []);

  const onScrollLine = useCallback(
    (line: number) => {
      if (syncScroll) scrollPreviewTo(line);
    },
    [syncScroll, scrollPreviewTo],
  );

  const onFrameLoad = () => {
    const l = pendingScroll.current;
    pendingScroll.current = null;
    if (l !== null && syncScroll) scrollPreviewTo(l);
  };

  const pickOutline = (item: OutlineItem) => {
    pane.current?.scrollToLine(item.line);
    const d = frame.current?.contentDocument;
    const el = d?.getElementById(item.id);
    if (el) d!.defaultView?.scrollTo({ top: el.offsetTop - 12, behavior: "smooth" });
  };

  useImperativeHandle(ref, () => ({
    serialize: async () => encodeSource(pane.current?.getText() ?? src.current, initial.meta),
    saveWarnings: () => textSaveWarnings(initial.meta),
    exportAs: async (format) => {
      const text = pane.current?.getText() ?? src.current;
      if (format === "html") return { bytes: new TextEncoder().encode(await richStandaloneHtml(text, doc.displayName)) };
      // DOCX: công thức và sơ đồ giữ dạng mã nguồn (Word không hiển thị được HTML KaTeX/SVG Mermaid).
      if (format === "docx") return { bytes: await exportDocx(renderMarkdown(text, { plainMath: true })) };
      if (format === "pdf") return { printHtml: await richPrintHtml(text, doc.displayName) };
      if (format === "md") return { bytes: encodeSource(text, initial.meta) };
      return {};
    },
    undo: () => pane.current?.undo(),
    redo: () => pane.current?.redo(),
    find: () => pane.current?.find(),
    zoom: (dir) => setFontSize((s) => (dir === 0 ? 13.5 : Math.min(28, Math.max(9, s + dir * 1.5)))),
    focus: () => pane.current?.focus(),
  }));

  const v = () => pane.current?.view ?? null;
  const ro = doc.readOnly;
  const tree = useMemo(() => buildTree(outline), [outline]);
  const sourceVisible = !showPreview || split;
  const previewVisible = showPreview;

  return (
    <div className="tk-editor mx-root" style={{ ["--src-font" as string]: `${fontSize}px` }}>
      <Toolbar label="Công cụ Markdown">
        <ToolGroup>
          <LabeledTool icon="save" label="Lưu" title="Lưu (Ctrl+S)" onClick={() => host.command("save")} />
        </ToolGroup>
        <Sep />
        <ToolGroup>
          <ToolButton icon="undo" label="Hoàn tác" shortcut="Ctrl+Z" onClick={() => pane.current?.undo()} disabled={ro} />
          <ToolButton icon="redo" label="Làm lại" shortcut="Ctrl+Y" onClick={() => pane.current?.redo()} disabled={ro} />
        </ToolGroup>
        <Sep />
        <ToolGroup>
          <select className="tk-select mx-hsel" aria-label="Kiểu đoạn" disabled={ro} value={heading} onChange={(e) => { const view = v(); if (view) { setHeading(view, Number(e.target.value)); setHeadingState(Number(e.target.value)); } }}>
            <option value={0}>Đoạn văn</option>
            {[1, 2, 3, 4, 5, 6].map((n) => (
              <option key={n} value={n}>H{n}</option>
            ))}
          </select>
          <ToolButton icon="bold" label="Đậm" shortcut="Ctrl+B" disabled={ro} onClick={() => v() && wrap(v()!, "**", "**", "chữ đậm")} />
          <ToolButton icon="italic" label="Nghiêng" shortcut="Ctrl+I" disabled={ro} onClick={() => v() && wrap(v()!, "*", "*", "chữ nghiêng")} />
          <ToolButton icon="code" label="Mã" disabled={ro} onClick={() => {
            const view = v();
            if (!view) return;
            const sel = view.state.selection.main;
            if (view.state.sliceDoc(sel.from, sel.to).includes("\n")) wrap(view, "```\n", "\n```", "");
            else if (sel.empty && view.state.doc.lineAt(sel.head).text.trim() === "") insertBlock(view, "```\nmã nguồn\n```", 4, 8);
            else wrap(view, "`", "`", "mã");
          }} />
          <ToolButton icon="link" label="Liên kết" shortcut="Ctrl+K" disabled={ro} onClick={() => v() && wrap(v()!, "[", "](https://)", "liên kết")} />
          <ToolButton icon="check" label="Danh sách việc" disabled={ro} onClick={() => v() && toggleLinePrefix(v()!, "- [ ] ", /^\s*[-*+]\s+\[[ xX]\]\s+/)} />
          <ToolButton icon="image" label="Chèn ảnh (đường dẫn tương đối)" disabled={ro} onClick={() => v() && wrap(v()!, "![", "](anh/ten-anh.png)", "mô tả ảnh")} />
          <ToolButton icon="table" label="Chèn bảng" disabled={ro} onClick={() => v() && insertBlock(v()!, TABLE_TEMPLATE, 2, 5)} />
        </ToolGroup>
        <Sep />
        <ToolGroup>
          <ToolButton icon="listBullet" label="Danh sách dấu chấm" disabled={ro} onClick={() => v() && toggleLinePrefix(v()!, "- ", /^\s*[-*+]\s+(?!\[[ xX]\])/)} />
          <ToolButton icon="listNumber" label="Danh sách đánh số" disabled={ro} onClick={() => v() && toggleLinePrefix(v()!, "1. ", /^\s*\d+[.)]\s+/)} />
          <ToolButton icon="quote" label="Trích dẫn" disabled={ro} onClick={() => v() && toggleLinePrefix(v()!, "> ", /^\s*>\s?/)} />
          <ToolButton icon="sum" label="Chèn công thức" disabled={ro} onClick={() => { const view = v(); if (!view) return; if (view.state.selection.main.empty && view.state.doc.lineAt(view.state.selection.main.head).text.trim() === "") insertBlock(view, "$$\nE = mc^2\n$$", 3, 11); else wrap(view, "$", "$", "x^2"); }} />
          <ToolButton icon="layers" label="Chèn sơ đồ Mermaid" disabled={ro} onClick={() => v() && insertBlock(v()!, "```mermaid\ngraph TD\n  A[Bắt đầu] --> B[Kết thúc]\n```", 11, 47)} />
        </ToolGroup>
        <Sep />
        <ToolGroup>
          <LabeledTool
            icon="spark"
            label="Trợ lý AI"
            active={!!aiRange}
            disabled={ro || !host.ai || !!orgOff("AG-05")}
            title={orgOff("AG-05") ?? (!host.ai ? "Trợ lý AI chưa được bật (Cài đặt → Trợ lý AI)" : "Gửi vùng chọn (hoặc đoạn hiện tại) cho Trợ lý AI — xem trước phạm vi, duyệt thay đổi trước khi áp dụng")}
            onClick={() => {
              if (aiRange) return setAiRange(null);
              const view = v();
              const r = view && captureRange(view);
              if (!r) return host.notify("Hãy chọn đoạn văn hoặc đặt con trỏ trong một đoạn có nội dung.", "info");
              setAiBatch(null);
              setAiRange(r);
            }}
          />
          <LabeledTool
            icon="spark"
            label="AI hàng loạt"
            active={!!aiBatch}
            disabled={ro || !host.ai || !!orgOff("AG-07")}
            title={orgOff("AG-07") ?? (!host.ai ? "Trợ lý AI chưa được bật (Cài đặt → Trợ lý AI)" : "Chạy một lệnh AI cho từng đoạn trong vùng chọn hoặc cả tài liệu (bỏ qua khối mã) — duyệt từng đoạn")}
            onClick={() => {
              if (aiBatch) return setAiBatch(null);
              const view = v();
              if (!view) return;
              const { blocks, whole } = captureBlocks(view, { skipFences: true });
              if (!blocks.length) return host.notify("Không có đoạn nào để gửi.", "info");
              setAiRange(null);
              setAiBatch({ blocks, scope: `${whole ? "Toàn bộ tài liệu" : "Vùng chọn"} · ${blocks.length} đoạn` });
            }}
          />
        </ToolGroup>
        <Sep />
        <ToolGroup>
          <LabeledTool icon="eye" label="Xem trước" active={showPreview} onClick={() => setShowPreview((s) => !s)} />
          <LabeledTool icon="split" label="Chia đôi" active={showPreview && split} onClick={() => { setShowPreview(true); setSplit((s) => !(showPreview && s)); }} />
          <ToolButton icon="link" label={syncScroll ? "Tắt cuộn đồng bộ" : "Bật cuộn đồng bộ"} active={syncScroll} onClick={() => setSyncScroll((s) => !s)} />
        </ToolGroup>
        <Sep />
        <ToolGroup>
          <select className="tk-select" aria-label="Xuất" value="" onChange={(e) => { const val = e.target.value; e.target.value = ""; if (val) host.command(val as "export-pdf"); }}>
            <option value="">Xuất…</option>
            <option value="export-html">HTML</option>
            <option value="export-docx">DOCX</option>
            <option value="export-pdf">PDF</option>
          </select>
        </ToolGroup>
      </Toolbar>
      <div className="tk-editor-body mx-body">
        {outlineOpen ? (
          <nav className="tk-sidepanel mx-outline" aria-label="Dàn ý">
            <div className="mx-outline-head">
              <span>Dàn ý</span>
              <ToolButton icon="chevronLeft" label="Thu gọn dàn ý" onClick={() => setOutlineOpen(false)} />
            </div>
            {tree.length ? (
              <div role="tree" aria-label="Các tiêu đề">
                <OutlineTree nodes={tree} onPick={pickOutline} collapsed={collapsed} toggle={(id) => setCollapsed((s) => { const n = new Set(s); if (n.has(id)) n.delete(id); else n.add(id); return n; })} />
              </div>
            ) : (
              <p className="tk-empty">Chưa có tiêu đề. Dòng bắt đầu bằng # sẽ hiện ở đây.</p>
            )}
          </nav>
        ) : (
          <div className="mx-outline-rail">
            <ToolButton icon="outline" label="Mở dàn ý" onClick={() => setOutlineOpen(true)} />
          </div>
        )}
        <section className="mx-pane" hidden={!sourceVisible} aria-label="Nguồn Markdown">
          <header className="hx-panehead">
            <span className="hx-filetab"><Icon name="md" size={14} /> {doc.displayName}</span>
          </header>
          <SourcePane
            ref={pane}
            initial={initial.text}
            language={mdLang()}
            readOnly={ro}
            onChange={onChange}
            onScrollLine={onScrollLine}
            onCursor={(line, col) => {
              setCursor({ line, col });
              setHeadingState(currentHeading(pane.current?.view ?? null));
            }}
            label="Nguồn Markdown"
          />
        </section>
        <section className="mx-pane mx-pane-preview" hidden={!previewVisible} aria-label="Xem trước">
          <header className="hx-panehead">
            <span>Xem trước</span>
            <ToolButton icon="rotate" label="Làm mới xem trước" onClick={refresh} />
          </header>
          {/* allow-same-origin để cuộn đồng bộ; KHÔNG có allow-scripts nên nội dung không thể chạy script. CSP chặn mạng. */}
          <iframe ref={frame} className="mx-frame" title="Xem trước Markdown" sandbox="allow-same-origin" srcDoc={preview} onLoad={onFrameLoad} />
        </section>
        {aiBatch && host.ai && (
          <AiBatchPanel
            ai={host.ai}
            kind="markdown"
            mode="lines"
            scopeLabel={aiBatch.scope}
            items={aiBatch.blocks}
            onApply={(acc) => {
              const view = v();
              return view ? applyBlocks(view, aiBatch.blocks, acc) : { skipped: acc.length };
            }}
            onClose={() => setAiBatch(null)}
          />
        )}
        {aiRange && host.ai && (
          <AiPanel
            key={`${aiRange.from}-${aiRange.to}`}
            ai={host.ai}
            kind="markdown"
            mode="lines"
            scopeLabel={aiRange.label}
            context={outline.filter((o) => o.line <= (pane.current?.view?.state.doc.lineAt(aiRange.from).number ?? 1) - 1).pop()?.text}
            original={aiRange.text}
            isStale={() => rangeIsStale(v() ?? null, aiRange)}
            onApply={(text) => {
              const view = v();
              if (view && applyRange(view, aiRange, text)) setAiRange(null);
              else host.notify("Đoạn này đã thay đổi trong lúc chờ AI — hãy gửi lại.", "warning");
            }}
            onClose={() => setAiRange(null)}
          />
        )}
      </div>
    </div>
  );
});
