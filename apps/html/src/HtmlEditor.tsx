import { forwardRef, useCallback, useEffect, useImperativeHandle, useMemo, useRef, useState } from "react";
import { html as htmlLang } from "@codemirror/lang-html";
import { AiBatchPanel, AiPanel, orgOff, Banner, Icon, ToolButton, Toolbar, ToolGroup, Sep, type EditorHandle, type EditorProps } from "@taki/ui";
import { bodyOf, findExternalRefs, HEAD_OPEN, previewDocument, sanitizeHtml } from "@taki/markup";
import { exportDocx } from "@taki/docx-engine";
import { SourcePane, type SourcePaneHandle } from "./source-pane";
import { decodeSource, encodeSource, textSaveWarnings } from "./text-codec";
import { formatHtml } from "./format";
import { applyBlocks, applyRange, captureBlocks, captureRange, rangeIsStale, type AiBlock, type AiRange } from "./ai-range";
import { ResourcesPanel } from "./ResourcesPanel";

export type ViewMode = "source" | "split" | "preview";

export const NEW_HTML = `<!doctype html>
<html lang="vi">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Trang mới</title>
  <style>
    body { font-family: system-ui, "Segoe UI", sans-serif; max-width: 760px; margin: 40px auto; padding: 0 16px; line-height: 1.6; }
  </style>
</head>
<body>
  <h1>Tiêu đề trang</h1>
  <p>Nội dung tiếng Việt của bạn ở đây.</p>
</body>
</html>
`;

const VIEWPORTS = [
  { id: "desktop", label: "Máy tính để bàn", width: 1024 },
  { id: "tablet", label: "Máy tính bảng", width: 768 },
  { id: "phone", label: "Điện thoại", width: 375 },
] as const;

/** Nút công cụ có icon + nhãn (theo mockup UI-15/16). */
export function LabeledTool({ icon, label, onClick, active, disabled, title }: { icon: string; label: string; onClick?: () => void; active?: boolean; disabled?: boolean; title?: string }) {
  return (
    <button type="button" className={`hx-ltool ${active ? "is-active" : ""}`} onClick={onClick} disabled={disabled} aria-pressed={active === undefined ? undefined : active} title={title ?? label}>
      <Icon name={icon} size={16} />
      <span>{label}</span>
    </button>
  );
}

export const HtmlEditor = forwardRef<EditorHandle, EditorProps>(function HtmlEditor({ doc, host, active }, ref) {
  const initial = useMemo(() => {
    if (!doc.bytes) return { text: NEW_HTML, meta: { bom: false, eol: "\n" as const } };
    return decodeSource(doc.bytes);
  }, [doc.bytes]);
  const src = useRef(initial.text);
  const pane = useRef<SourcePaneHandle>(null);
  const [mode, setMode] = useState<ViewMode>("split");
  const [preview, setPreview] = useState(() => previewDocument(initial.text));
  const [blocked, setBlocked] = useState<string[]>(() => findExternalRefs(initial.text));
  const [previewError, setPreviewError] = useState<string | null>(null);
  const [showBlocked, setShowBlocked] = useState(true);
  const [fontSize, setFontSize] = useState(13.5);
  const [viewport, setViewport] = useState<(typeof VIEWPORTS)[number]["id"]>("desktop");
  const [cursor, setCursor] = useState({ line: 1, col: 1 });
  const timer = useRef<ReturnType<typeof setTimeout>>();
  const [aiRange, setAiRange] = useState<AiRange | null>(null);
  const [aiBatch, setAiBatch] = useState<{ blocks: AiBlock[]; scope: string } | null>(null);
  const [resOpen, setResOpen] = useState(false);
  const [resHtml, setResHtml] = useState(initial.text);

  const refresh = useCallback(() => {
    try {
      setPreview(previewDocument(src.current));
      setBlocked(findExternalRefs(src.current));
      setResHtml(src.current);
      setPreviewError(null);
    } catch (e) {
      // Lỗi parse không thay đổi nguồn — chỉ báo.
      setPreviewError(String((e as Error)?.message ?? e));
    }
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
    if (active) host.setStatus(`HTML · UTF-8${initial.meta.bom ? " BOM" : ""} · ${initial.meta.eol === "\r\n" ? "CRLF" : "LF"} · Dòng ${cursor.line}, Cột ${cursor.col}`);
  }, [active, host, cursor, initial.meta]);

  useImperativeHandle(ref, () => ({
    serialize: async () => encodeSource(pane.current?.getText() ?? src.current, initial.meta),
    saveWarnings: () => textSaveWarnings(initial.meta),
    exportAs: async (format) => {
      const text = pane.current?.getText() ?? src.current;
      if (format === "pdf") {
        const clean = sanitizeHtml(text);
        const page = `<style>@page{size:A4;margin:1.5cm}</style>`;
        const out = HEAD_OPEN.test(clean) ? clean.replace(HEAD_OPEN, (m) => `${m}<meta charset="utf-8">${page}`) : `<!doctype html><html lang="vi"><head><meta charset="utf-8">${page}</head><body>${clean}</body></html>`;
        return { printHtml: out };
      }
      if (format === "docx") return { bytes: await exportDocx(bodyOf(sanitizeHtml(text))) };
      if (format === "html") return { bytes: encodeSource(text, initial.meta) };
      return {};
    },
    undo: () => pane.current?.undo(),
    redo: () => pane.current?.redo(),
    find: () => {
      if (mode === "preview") setMode("split");
      setTimeout(() => pane.current?.find(), 0);
    },
    zoom: (dir) => setFontSize((s) => (dir === 0 ? 13.5 : Math.min(28, Math.max(9, s + dir * 1.5)))),
    focus: () => pane.current?.focus(),
  }));

  const doFormat = () => {
    const text = pane.current?.getText() ?? src.current;
    const out = formatHtml(text);
    if (out !== text) pane.current?.replaceAll(out);
  };
  const vpWidth = VIEWPORTS.find((v) => v.id === viewport)!.width;

  return (
    <div className="tk-editor hx-root" style={{ ["--src-font" as string]: `${fontSize}px` }}>
      <Toolbar label="Công cụ HTML">
        <ToolGroup>
          <LabeledTool icon="save" label="Lưu" title="Lưu (Ctrl+S)" onClick={() => host.command("save")} />
        </ToolGroup>
        <Sep />
        <ToolGroup>
          <ToolButton icon="undo" label="Hoàn tác" shortcut="Ctrl+Z" onClick={() => pane.current?.undo()} disabled={doc.readOnly} />
          <ToolButton icon="redo" label="Làm lại" shortcut="Ctrl+Y" onClick={() => pane.current?.redo()} disabled={doc.readOnly} />
        </ToolGroup>
        <Sep />
        <ToolGroup>
          <LabeledTool icon="alignLeft" label="Định dạng" title="Định dạng mã (thụt lề) — một bước hoàn tác" onClick={doFormat} disabled={doc.readOnly} />
          <LabeledTool icon="play" label="Chạy xem" title="Làm mới xem trước (không chạy script của tệp)" onClick={() => { if (mode === "source") setMode("split"); refresh(); }} />
          <ToolButton icon="search" label="Tìm và thay" shortcut="Ctrl+F" onClick={() => { if (mode === "preview") setMode("split"); setTimeout(() => pane.current?.find(), 0); }} />
        </ToolGroup>
        <Sep />
        <ToolGroup>
          <LabeledTool icon="link" label="Tài nguyên" active={resOpen} title="Danh sách tài nguyên, kiểm tra liên kết, đóng gói một tệp" onClick={() => { setResHtml(pane.current?.getText() ?? src.current); setResOpen((o) => !o); }} />
          <LabeledTool
            icon="spark"
            label="Trợ lý AI"
            active={!!aiRange}
            disabled={doc.readOnly || !host.ai || !!orgOff("AG-05")}
            title={orgOff("AG-05") ?? (!host.ai ? "Trợ lý AI chưa được bật (Cài đặt → Trợ lý AI)" : "Gửi vùng chọn (hoặc khối mã hiện tại) cho Trợ lý AI — xem trước phạm vi, duyệt thay đổi trước khi áp dụng")}
            onClick={() => {
              if (aiRange) return setAiRange(null);
              const view = pane.current?.view;
              const r = view && captureRange(view);
              if (!r) return host.notify("Hãy chọn đoạn mã hoặc đặt con trỏ trong một khối có nội dung.", "info");
              if (mode === "preview") setMode("split");
              setAiBatch(null);
              setAiRange(r);
            }}
          />
          <LabeledTool
            icon="spark"
            label="AI hàng loạt"
            active={!!aiBatch}
            disabled={doc.readOnly || !host.ai || !!orgOff("AG-07")}
            title={orgOff("AG-07") ?? (!host.ai ? "Trợ lý AI chưa được bật (Cài đặt → Trợ lý AI)" : "Chạy một lệnh AI cho từng khối (ngăn bằng dòng trống) trong vùng chọn hoặc cả tệp — duyệt từng khối")}
            onClick={() => {
              if (aiBatch) return setAiBatch(null);
              const view = pane.current?.view;
              if (!view) return;
              const { blocks, whole } = captureBlocks(view, { skipHtmlRaw: true });
              if (!blocks.length) return host.notify("Không có khối nào để gửi.", "info");
              if (mode === "preview") setMode("split");
              setAiRange(null);
              setAiBatch({ blocks, scope: `${whole ? "Toàn bộ tệp" : "Vùng chọn"} · ${blocks.length} khối` });
            }}
          />
        </ToolGroup>
        <Sep />
        <ToolGroup>
          <select className="tk-select" aria-label="Khung nhìn xem trước" value={viewport} onChange={(e) => setViewport(e.target.value as typeof viewport)}>
            {VIEWPORTS.map((v) => (
              <option key={v.id} value={v.id}>{v.label}</option>
            ))}
          </select>
          <ToolButton icon="code" label="Chỉ mã nguồn" active={mode === "source"} onClick={() => setMode("source")} />
          <ToolButton icon="split" label="Chia đôi" active={mode === "split"} onClick={() => setMode("split")} />
          <ToolButton icon="eye" label="Xem trước toàn màn hình" active={mode === "preview"} onClick={() => setMode(mode === "preview" ? "split" : "preview")} />
        </ToolGroup>
        <Sep />
        <ToolGroup>
          <select className="tk-select" aria-label="Xuất" value="" onChange={(e) => { const v = e.target.value; e.target.value = ""; if (v) host.command(v as "export-pdf"); }}>
            <option value="">Xuất…</option>
            <option value="export-pdf">PDF</option>
            <option value="export-docx">DOCX</option>
          </select>
          <ToolButton icon="print" label="In" shortcut="Ctrl+P" onClick={() => host.command("print")} />
        </ToolGroup>
      </Toolbar>
      {showBlocked && blocked.length > 0 && (
        <Banner kind="info" onClose={() => setShowBlocked(false)}>
          Đã chặn {blocked.length} tài nguyên ngoài/tương đối trong xem trước (bảo mật, không tải mạng):{" "}
          <span className="hx-blocked">{blocked.slice(0, 5).join(", ")}{blocked.length > 5 ? "…" : ""}</span>. Mã nguồn không bị thay đổi. Script trong tệp không bao giờ được chạy.
        </Banner>
      )}
      {previewError && <Banner kind="error">Không dựng được xem trước: {previewError}. Mã nguồn vẫn giữ nguyên.</Banner>}
      <div className={`tk-editor-body hx-body hx-mode-${mode}`}>
        <section className="hx-pane hx-pane-src" hidden={mode === "preview"} aria-label="Mã nguồn">
          <header className="hx-panehead">
            <span className="hx-filetab"><Icon name="html" size={14} /> {doc.displayName}</span>
          </header>
          <SourcePane ref={pane} initial={initial.text} language={htmlLang()} readOnly={doc.readOnly} onChange={onChange} onCursor={(line, col) => setCursor({ line, col })} label="Mã nguồn HTML" />
        </section>
        <section className="hx-pane hx-pane-preview" hidden={mode === "source"} aria-label="Xem trước">
          <header className="hx-panehead">
            <span>Xem trước</span>
            <span className="hx-vp">{vpWidth}px</span>
            <ToolButton icon="rotate" label="Làm mới xem trước" onClick={refresh} />
          </header>
          <div className="hx-frame-wrap">
            <iframe className="hx-frame" style={{ width: viewport === "desktop" ? "100%" : vpWidth, minWidth: viewport === "desktop" ? vpWidth / 2 : undefined }} title="Xem trước HTML (cô lập, không chạy script)" sandbox="" srcDoc={preview} />
          </div>
        </section>
        {resOpen && (
          <ResourcesPanel
            html={resHtml}
            onClose={() => setResOpen(false)}
            notify={host.notify}
            onSave={(bundled) => host.saveOutput("html", new TextEncoder().encode(bundled), `${doc.displayName.replace(/\.[^.]+$/, "")}-dong-goi.html`)}
          />
        )}
        {aiBatch && host.ai && (
          <AiBatchPanel
            ai={host.ai}
            kind="html"
            mode="lines"
            scopeLabel={aiBatch.scope}
            items={aiBatch.blocks}
            onApply={(acc) => {
              const view = pane.current?.view;
              return view ? applyBlocks(view, aiBatch.blocks, acc) : { skipped: acc.length };
            }}
            onClose={() => setAiBatch(null)}
          />
        )}
        {aiRange && host.ai && (
          <AiPanel
            key={`${aiRange.from}-${aiRange.to}`}
            ai={host.ai}
            kind="html"
            mode="lines"
            scopeLabel={aiRange.label}
            original={aiRange.text}
            isStale={() => rangeIsStale(pane.current?.view ?? null, aiRange)}
            onApply={(text) => {
              const view = pane.current?.view;
              if (view && applyRange(view, aiRange, text)) setAiRange(null);
              else host.notify("Đoạn mã đã thay đổi trong lúc chờ AI — hãy gửi lại.", "warning");
            }}
            onClose={() => setAiRange(null)}
          />
        )}
      </div>
    </div>
  );
});
