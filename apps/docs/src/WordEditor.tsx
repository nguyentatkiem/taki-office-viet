import { forwardRef, useCallback, useEffect, useImperativeHandle, useMemo, useRef, useState, type ForwardedRef } from "react";
import { EditorContent, useEditor, type Editor } from "@tiptap/react";
import StarterKit from "@tiptap/starter-kit";
import Underline from "@tiptap/extension-underline";
import TextAlign from "@tiptap/extension-text-align";
import TextStyle from "@tiptap/extension-text-style";
import Color from "@tiptap/extension-color";
import Highlight from "@tiptap/extension-highlight";
import FontFamily from "@tiptap/extension-font-family";
import Table from "@tiptap/extension-table";
import TableRow from "@tiptap/extension-table-row";
import TableCell from "@tiptap/extension-table-cell";
import TableHeader from "@tiptap/extension-table-header";
import { Banner, Button, Field, FindBar, Modal, escapeHtml, printDocument, type EditorHandle, type EditorHost, type EditorProps, type ExportPayload } from "@taki/ui";
import { DEFAULT_MARGINS, exportDocx, htmlToMarkdown, importDocx, PAGE_SIZES, type PageSetup } from "@taki/docx-engine";
import { DocImage, DocLink, FindHighlight, FontSize, Indent, PageBreak, ParagraphStyle, findInDoc, findKey, type Match } from "./extensions";
import { BigBtn, Dropdown, DxIcon, Group, HRuler, MenuItem, Swatches, TBtn, VRuler } from "./parts";
import { DEFAULT_FONT, DEFAULT_SIZE_PT, FONTS, HIGHLIGHTS, MARGIN_PRESETS, SAVE_HINT, SIZES, STYLES, TEXT_COLORS, WARNING_TEXT, type StyleId } from "./strings";

type FullSetup = Required<Pick<PageSetup, "pageSize" | "landscape" | "margins">>;

const DEFAULT_SETUP: FullSetup = { pageSize: "A4", landscape: false, margins: { ...DEFAULT_MARGINS } };
const TWIP_PX = 15;
const ZOOMS = [0.5, 0.67, 0.75, 0.9, 1, 1.1, 1.25, 1.5, 1.75, 2];

function pageDims(s: FullSetup) {
  const sz = PAGE_SIZES[s.pageSize] ?? PAGE_SIZES.A4;
  const w = (s.landscape ? sz.height : sz.width) / TWIP_PX;
  const h = (s.landscape ? sz.width : sz.height) / TWIP_PX;
  const m = s.margins;
  return { w: Math.round(w), h: Math.round(h), mt: m.top / TWIP_PX, mr: m.right / TWIP_PX, mb: m.bottom / TWIP_PX, ml: m.left / TWIP_PX };
}

/** CSS kiểu chữ tài liệu — dùng chung cho trang soạn, xuất HTML và PDF. */
const DOC_TYPO = `
.dx-doc{font-family:"${DEFAULT_FONT}","Noto Serif","DejaVu Serif",serif;font-size:${DEFAULT_SIZE_PT}pt;line-height:1.44;color:#000}
.dx-doc p{margin:0 0 6pt}
.dx-doc h1{font-size:18pt;font-weight:700;margin:12pt 0 6pt}
.dx-doc h2{font-size:15pt;font-weight:700;margin:12pt 0 6pt}
.dx-doc h3{font-size:14pt;font-weight:700;margin:10pt 0 6pt}
.dx-doc h4,.dx-doc h5,.dx-doc h6{font-size:13pt;font-weight:700;font-style:italic;margin:10pt 0 6pt}
.dx-doc p.title{font-size:20pt;font-weight:700;text-align:center;margin:0 0 12pt}
.dx-doc p.subtitle{font-size:14pt;font-style:italic;color:#444;text-align:center;margin:0 0 10pt}
.dx-doc ul,.dx-doc ol{margin:0 0 6pt;padding-left:24pt}
.dx-doc li p{margin:0 0 2pt}
.dx-doc blockquote{margin:0 0 6pt;padding-left:12pt;border-left:3px solid #bbb;color:#333;font-style:italic}
.dx-doc pre{font-family:"Courier New",monospace;font-size:10pt;background:#f3f3f3;padding:6pt 8pt;white-space:pre-wrap;margin:0 0 6pt}
.dx-doc code{font-family:"Courier New",monospace}
.dx-doc table{border-collapse:collapse;width:100%;margin:0 0 8pt;table-layout:fixed}
.dx-doc td,.dx-doc th{border:1px solid #808080;padding:3pt 5pt;vertical-align:top}
.dx-doc th{background:#f2f2f2;font-weight:700}
.dx-doc td p,.dx-doc th p{margin:0}
.dx-doc img{max-width:100%;height:auto}
.dx-doc a{color:#0563c1;text-decoration:underline}
.dx-doc hr{border:0;border-top:1px solid #999;margin:8pt 0}
.dx-doc mark{color:inherit}
`;

const WARNING_KEYS = Object.keys(WARNING_TEXT);

export const WordEditor = forwardRef(function WordEditor(props: EditorProps, ref: ForwardedRef<EditorHandle>) {
  const { doc, host } = props;
  const [loaded, setLoaded] = useState<{ html: string; warnings: string[]; setup: FullSetup } | null>(null);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    let alive = true;
    (async () => {
      try {
        const fromDoc = doc.warnings.filter((w) => WARNING_KEYS.includes(w));
        if (!doc.bytes) {
          if (alive) setLoaded({ html: "<p></p>", warnings: fromDoc, setup: { ...DEFAULT_SETUP, margins: { ...DEFAULT_MARGINS } } });
          return;
        }
        const r = await importDocx(doc.bytes);
        const setup: FullSetup = {
          pageSize: r.page?.pageSize ?? "A4",
          landscape: r.page?.landscape ?? false,
          margins: r.page?.margins ?? { ...DEFAULT_MARGINS },
        };
        const warnings = [...new Set(["formattingSimplified", ...r.warnings, ...fromDoc])];
        if (alive) setLoaded({ html: r.html || "<p></p>", warnings, setup });
      } catch (e) {
        console.error(e);
        if (alive) setError("Không đọc được nội dung DOCX. Tệp có thể bị hỏng hoặc dùng cấu trúc chưa hỗ trợ.");
      }
    })();
    return () => {
      alive = false;
    };
  }, [doc]);

  if (error) {
    return (
      <div className="tk-editor dx-root">
        <Banner kind="error">{error}</Banner>
      </div>
    );
  }
  if (!loaded) {
    return (
      <div className="tk-editor dx-root">
        <div className="dx-loading" role="status">
          Đang mở “{doc.displayName}”…
        </div>
      </div>
    );
  }
  return <DocsInner {...props} ref={ref} initialHtml={loaded.html} initialWarnings={loaded.warnings} initialSetup={loaded.setup} host={host} />;
});

type InnerProps = EditorProps & { initialHtml: string; initialWarnings: string[]; initialSetup: FullSetup };

type RibbonTab = "home" | "insert" | "layout" | "view";

const DocsInner = forwardRef(function DocsInner({ doc, host, active, initialHtml, initialWarnings, initialSetup }: InnerProps, ref: ForwardedRef<EditorHandle>) {
  const readOnly = doc.readOnly;
  const [setup, setSetup] = useState<FullSetup>(initialSetup);
  const setupRef = useRef(setup);
  setupRef.current = setup;
  const [zoom, setZoom] = useState(1);
  const [tab, setTab] = useState<RibbonTab>("home");
  const [outlineOpen, setOutlineOpen] = useState(true);
  const [warnings] = useState(initialWarnings);
  const [bannerOpen, setBannerOpen] = useState(initialWarnings.length > 0);
  const [find, setFind] = useState<{ open: boolean; replace: boolean }>({ open: false, replace: false });
  const [findState, setFindState] = useState<{ query: string; matches: Match[]; current: number }>({ query: "", matches: [], current: -1 });
  const [modal, setModal] = useState<null | "margins" | "link" | "imageAlt" | "imageInsert">(null);
  const [pendingImage, setPendingImage] = useState<{ src: string; alt: string; width?: number } | null>(null);
  const [outline, setOutline] = useState<{ level: number; text: string; pos: number }[]>([]);
  const [pages, setPages] = useState({ count: 1, current: 1 });
  const [counts, setCounts] = useState({ words: 0, chars: 0 });
  const canvasRef = useRef<HTMLDivElement>(null);
  const pageRef = useRef<HTMLDivElement>(null);
  const fileRef = useRef<HTMLInputElement>(null);
  const hostRef = useRef<EditorHost>(host);
  hostRef.current = host;

  const editor = useEditor({
    extensions: [
      StarterKit.configure({ heading: { levels: [1, 2, 3, 4, 5, 6] } }),
      Underline,
      TextAlign.configure({ types: ["heading", "paragraph"], alignments: ["left", "center", "right", "justify"] }),
      TextStyle,
      Color,
      Highlight.configure({ multicolor: true }),
      FontFamily,
      FontSize,
      Indent,
      ParagraphStyle,
      PageBreak,
      DocLink,
      DocImage,
      Table.configure({ resizable: !readOnly, HTMLAttributes: { class: "dx-table" } }),
      TableRow,
      TableHeader,
      TableCell,
      FindHighlight,
    ],
    content: initialHtml,
    editable: !readOnly,
    editorProps: {
      attributes: {
        class: "dx-doc dx-prose",
        role: "textbox",
        "aria-multiline": "true",
        "aria-label": `Nội dung văn bản ${doc.displayName}`,
        spellcheck: "false",
        lang: "vi",
      },
    },
    onUpdate: ({ transaction }) => {
      if (transaction.docChanged) hostRef.current.changed();
    },
  });

  /* ------------ Dàn ý, đếm từ, số trang ------------ */
  const recompute = useCallback(() => {
    if (!editor) return;
    const items: { level: number; text: string; pos: number }[] = [];
    editor.state.doc.descendants((node, pos) => {
      if (node.type.name === "heading") items.push({ level: node.attrs.level as number, text: node.textContent, pos });
      else if (node.type.name === "paragraph" && node.attrs.dataStyle === "Title") items.push({ level: 0, text: node.textContent, pos });
      return node.isBlock && !node.isTextblock;
    });
    setOutline(items);
    const text = editor.state.doc.textBetween(0, editor.state.doc.content.size, " ", " ");
    const words = text.trim() ? text.trim().split(/\s+/u).length : 0;
    setCounts({ words, chars: text.replace(/\s/g, "").length });
  }, [editor]);

  const measurePages = useCallback(() => {
    const page = pageRef.current;
    const canvas = canvasRef.current;
    if (!page || !canvas) return;
    const { h } = pageDims(setupRef.current);
    const count = Math.max(1, Math.ceil((page.scrollHeight - 2) / h));
    const rel = canvas.scrollTop + canvas.clientHeight / 3 - page.offsetTop * zoom;
    const current = Math.min(count, Math.max(1, Math.floor(rel / (h * zoom)) + 1));
    setPages((p) => (p.count === count && p.current === current ? p : { count, current }));
  }, [zoom]);

  useEffect(() => {
    if (!editor) return;
    recompute();
    let t: ReturnType<typeof setTimeout> | undefined;
    const onUpdate = () => {
      clearTimeout(t);
      t = setTimeout(() => {
        recompute();
        measurePages();
      }, 150);
    };
    editor.on("update", onUpdate);
    return () => {
      clearTimeout(t);
      editor.off("update", onUpdate);
    };
  }, [editor, recompute, measurePages]);

  useEffect(() => {
    const page = pageRef.current;
    if (!page) return;
    const ro = new ResizeObserver(() => measurePages());
    ro.observe(page);
    return () => ro.disconnect();
  }, [measurePages]);

  useEffect(() => {
    if (active) host.setStatus(`Trang ${pages.current} / ${pages.count} · ${counts.words.toLocaleString("vi-VN")} từ · ${counts.chars.toLocaleString("vi-VN")} ký tự`);
  }, [active, pages, counts, host]);

  useEffect(() => {
    editor?.setEditable(!readOnly);
  }, [editor, readOnly]);

  /* ------------ Tìm/Thay ------------ */
  const applyFind = useCallback(
    (query: string, matches: Match[], current: number) => {
      setFindState({ query, matches, current });
      if (!editor) return;
      editor.view.dispatch(editor.state.tr.setMeta(findKey, { matches, current }));
      const m = matches[current];
      if (m) {
        editor.chain().setTextSelection(m).scrollIntoView().run();
        const dom = editor.view.domAtPos(m.from).node as HTMLElement;
        (dom.nodeType === 1 ? dom : dom.parentElement)?.scrollIntoView({ block: "center" });
      }
    },
    [editor],
  );

  const onFind = useCallback(
    (q: string, dir: 1 | -1) => {
      if (!editor) return;
      if (q !== findState.query || !findState.matches.length) {
        const matches = findInDoc(editor.state.doc, q);
        const from = editor.state.selection.from;
        let idx = matches.findIndex((m) => m.from >= from);
        if (idx < 0) idx = matches.length ? 0 : -1;
        applyFind(q, matches, matches.length ? idx : -1);
        return;
      }
      const n = findState.matches.length;
      applyFind(q, findState.matches, (findState.current + dir + n) % n);
    },
    [editor, findState, applyFind],
  );

  const onReplace = useCallback(
    (q: string, r: string) => {
      if (!editor || readOnly) return;
      if (q !== findState.query || findState.current < 0) return onFind(q, 1);
      // Tính lại kết quả trên tài liệu hiện tại: vị trí cũ có thể đã lệch sau khi người dùng sửa.
      const live = findInDoc(editor.state.doc, q);
      const mapped = findKey.getState(editor.state)?.matches[findState.current];
      const m = mapped ? live.find((x) => x.from === mapped.from && x.to === mapped.to) : undefined;
      if (!m) {
        // Chỗ đang chọn không còn khớp: chỉ chuyển tới kết quả gần nhất, không thay nhầm.
        const from = editor.state.selection.from;
        const idx = live.findIndex((x) => x.from >= from);
        applyFind(q, live, live.length ? (idx < 0 ? 0 : idx) : -1);
        return;
      }
      editor.view.dispatch(editor.state.tr.insertText(r, m.from, m.to));
      const matches = findInDoc(editor.state.doc, q);
      const idx = matches.findIndex((x) => x.from >= m.from + r.length);
      applyFind(q, matches, matches.length ? (idx < 0 ? 0 : idx) : -1);
    },
    [editor, readOnly, findState, onFind, applyFind],
  );

  const onReplaceAll = useCallback(
    (q: string, r: string) => {
      if (!editor || readOnly) return;
      const matches = findInDoc(editor.state.doc, q);
      if (!matches.length) {
        host.notify("Không tìm thấy nội dung cần thay.", "info");
        return;
      }
      // Một transaction = một bước hoàn tác.
      const tr = editor.state.tr;
      for (const m of [...matches].reverse()) tr.insertText(r, m.from, m.to);
      editor.view.dispatch(tr);
      applyFind(q, [], -1);
      host.notify(`Đã thay ${matches.length} chỗ trong toàn văn bản. Nhấn Hoàn tác để khôi phục.`, "success");
    },
    [editor, readOnly, host, applyFind],
  );

  const closeFind = useCallback(() => {
    setFind({ open: false, replace: false });
    applyFind("", [], -1);
    editor?.commands.focus();
  }, [applyFind, editor]);

  /* ------------ Zoom ------------ */
  const zoomBy = useCallback((dir: 1 | -1 | 0) => {
    setZoom((z) => {
      if (dir === 0) return 1;
      // Mức kế tiếp lớn/nhỏ hơn hẳn mức hiện tại (kể cả sau "Vừa chiều rộng" như 1,13).
      if (dir === 1) return ZOOMS.find((x) => x > z + 0.001) ?? ZOOMS[ZOOMS.length - 1];
      return [...ZOOMS].reverse().find((x) => x < z - 0.001) ?? ZOOMS[0];
    });
  }, []);
  const fitWidth = useCallback(() => {
    const c = canvasRef.current;
    if (!c) return;
    const { w } = pageDims(setupRef.current);
    setZoom(Math.max(0.5, Math.min(2, Math.round(((c.clientWidth - 90) / w) * 100) / 100)));
  }, []);

  /* ------------ Xuất ------------ */
  const contentHtml = useCallback(() => editor?.getHTML() ?? "", [editor]);

  const pageCss = useCallback(() => {
    const s = setupRef.current;
    const m = s.margins;
    const tw = (t: number) => `${(t / 567).toFixed(2)}cm`;
    return `@page{size:${s.pageSize} ${s.landscape ? "landscape" : "portrait"};margin:${tw(m.top)} ${tw(m.right)} ${tw(m.bottom)} ${tw(m.left)}}`;
  }, []);

  const usedFonts = useCallback(() => {
    const fonts = new Set<string>([DEFAULT_FONT]);
    editor?.state.doc.descendants((n) => {
      for (const mk of n.marks) if (mk.type.name === "textStyle" && mk.attrs.fontFamily) fonts.add(String(mk.attrs.fontFamily).split(",")[0].replace(/["']/g, "").trim());
      return true;
    });
    return [...fonts];
  }, [editor]);

  const warnMissingFonts = useCallback(() => {
    if (typeof document === "undefined" || !document.fonts) return;
    const missing = usedFonts().filter((f) => {
      try {
        return !document.fonts.check(`12px "${f}"`, "Tiếng Việt");
      } catch {
        return false;
      }
    });
    // document.fonts.check trả true cho phông hệ thống chưa nạp; chỉ cảnh báo khi chắc chắn thiếu.
    if (missing.length) host.notify(`Máy chưa có phông: ${missing.join(", ")}. Bản xuất sẽ dùng phông thay thế.`, "warning");
  }, [usedFonts, host]);

  const standaloneHtml = useCallback(
    (title: string) =>
      `<!doctype html>\n<html lang="vi"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><title>${escapeHtml(title)}</title><style>body{max-width:${pageDims(setupRef.current).w}px;margin:24px auto;padding:0 24px}${DOC_TYPO}</style></head><body class="dx-doc">\n${contentHtml()}\n</body></html>\n`,
    [contentHtml],
  );

  const saveWarnings = useCallback(() => {
    const list = warnings.filter((w) => w !== "formattingSimplified" || !!doc.bytes).map((w) => WARNING_TEXT[w]).filter(Boolean);
    return list.length ? [...list, SAVE_HINT] : [];
  }, [warnings, doc.bytes]);

  useImperativeHandle(
    ref,
    (): EditorHandle => ({
      async serialize() {
        const s = setupRef.current;
        return exportDocx(contentHtml(), { title: doc.displayName.replace(/\.docx$/i, ""), pageSize: s.pageSize, landscape: s.landscape, margins: s.margins });
      },
      async exportAs(format): Promise<ExportPayload> {
        const title = doc.displayName.replace(/\.[^.]+$/, "");
        if (format === "pdf") {
          warnMissingFonts();
          const s = setupRef.current;
          return {
            printHtml: printDocument(`<div class="dx-doc">${contentHtml()}</div>`, { title, css: `${DOC_TYPO}${pageCss()}`, page: `${s.pageSize} ${s.landscape ? "landscape" : "portrait"}` }),
            pdfOptions: { pageSize: s.pageSize, landscape: s.landscape },
          };
        }
        if (format === "html") return { bytes: new TextEncoder().encode(standaloneHtml(title)) };
        if (format === "md") return { bytes: new TextEncoder().encode(htmlToMarkdown(contentHtml())) };
        if (format === "docx") return { bytes: await this.serialize() };
        throw new Error(`Định dạng xuất chưa hỗ trợ: ${format}`);
      },
      saveWarnings,
      undo: () => editor?.commands.undo(),
      redo: () => editor?.commands.redo(),
      find: (replace) => setFind({ open: true, replace: !!replace && !readOnly }),
      zoom: (dir) => zoomBy(dir),
      focus: () => editor?.commands.focus(),
    }),
    [editor, contentHtml, doc.displayName, pageCss, standaloneHtml, saveWarnings, warnMissingFonts, zoomBy, readOnly],
  );

  const changeSetup = (next: FullSetup) => {
    setSetup(next);
    host.changed();
  };

  /* ------------ Ảnh ------------ */
  const onPickImage = (file: File | undefined) => {
    if (!file) return;
    if (!/^image\/(png|jpeg|gif|bmp)$/.test(file.type)) {
      host.notify("Chỉ hỗ trợ ảnh PNG, JPEG, GIF hoặc BMP.", "error");
      return;
    }
    if (file.size > 20 * 1024 * 1024) {
      host.notify("Ảnh lớn hơn 20 MB, hãy giảm kích thước trước khi chèn.", "error");
      return;
    }
    const reader = new FileReader();
    reader.onload = () => {
      const src = String(reader.result);
      const img = new Image();
      img.onload = () => {
        const d = pageDims(setupRef.current);
        const maxW = Math.floor(d.w - d.ml - d.mr);
        setPendingImage({ src, alt: file.name.replace(/\.[^.]+$/, ""), width: img.naturalWidth > maxW ? maxW : undefined });
        setModal("imageInsert");
      };
      img.onerror = () => host.notify("Không đọc được ảnh.", "error");
      img.src = src;
    };
    reader.readAsDataURL(file);
  };

  if (!editor) return null;

  const dims = pageDims(setup);
  const disabled = readOnly;
  const ts = editor.getAttributes("textStyle");
  const fontVal = (() => {
    const vals = new Set<string>();
    const { from, to, empty } = editor.state.selection;
    if (empty) return ts.fontFamily ? String(ts.fontFamily).replace(/["']/g, "") : DEFAULT_FONT;
    editor.state.doc.nodesBetween(from, to, (n) => {
      if (n.isText) vals.add(String(n.marks.find((m) => m.type.name === "textStyle")?.attrs.fontFamily ?? DEFAULT_FONT).replace(/["']/g, ""));
    });
    return vals.size === 1 ? [...vals][0] : "";
  })();
  const sizeVal = (() => {
    const vals = new Set<string>();
    const { from, to, empty } = editor.state.selection;
    const norm = (v: unknown) => (v ? String(Math.round(Number.parseFloat(String(v)) * (String(v).endsWith("px") ? 0.75 : 1))) : String(DEFAULT_SIZE_PT));
    if (empty) return norm(ts.fontSize);
    editor.state.doc.nodesBetween(from, to, (n) => {
      if (n.isText) vals.add(norm(n.marks.find((m) => m.type.name === "textStyle")?.attrs.fontSize));
    });
    return vals.size === 1 ? [...vals][0] : "";
  })();
  const currentStyle: StyleId = editor.isActive("heading", { level: 1 })
    ? "h1"
    : editor.isActive("heading", { level: 2 })
      ? "h2"
      : editor.isActive("heading", { level: 3 })
        ? "h3"
        : editor.isActive("heading")
          ? "h4"
          : editor.isActive("codeBlock")
            ? "code"
            : editor.isActive("blockquote")
              ? "quote"
              : editor.isActive("paragraph", { dataStyle: "Title" })
                ? "title"
                : editor.isActive("paragraph", { dataStyle: "Subtitle" })
                  ? "subtitle"
                  : "normal";

  const applyStyle = (id: StyleId) => {
    const c = editor.chain().focus();
    if (editor.isActive("blockquote") && id !== "quote") c.lift("blockquote");
    switch (id) {
      case "normal":
        c.setParagraph().updateAttributes("paragraph", { dataStyle: null }).run();
        break;
      case "title":
      case "subtitle":
        c.setParagraph().updateAttributes("paragraph", { dataStyle: id === "title" ? "Title" : "Subtitle" }).run();
        break;
      case "h1":
      case "h2":
      case "h3":
      case "h4":
        c.setHeading({ level: Number(id.slice(1)) as 1 | 2 | 3 | 4 }).run();
        break;
      case "quote":
        c.setParagraph().setBlockquote().run();
        break;
      case "code":
        c.setCodeBlock().run();
        break;
    }
  };

  const stepSize = (dir: 1 | -1) => {
    const cur = Number(sizeVal) || DEFAULT_SIZE_PT;
    const next = dir > 0 ? SIZES.find((s) => s > cur) ?? cur : [...SIZES].reverse().find((s) => s < cur) ?? cur;
    editor.chain().focus().setFontSize(`${next}pt`).run();
  };

  const clip = (cmd: "cut" | "copy" | "paste") => {
    editor.commands.focus();
    let ok = false;
    try {
      ok = document.execCommand(cmd);
    } catch {
      ok = false;
    }
    if (!ok) host.notify(cmd === "paste" ? "Hãy dùng Ctrl+V (⌘V trên Mac) để dán." : `Hãy dùng phím tắt để ${cmd === "cut" ? "cắt" : "sao chép"}.`, "info");
  };

  const inTable = editor.isActive("table");
  const imageSelected = editor.isActive("image");
  const textColor = (ts.color as string | undefined) ?? "#000000";

  return (
    <div className={`tk-editor dx-root ${readOnly ? "is-readonly" : ""}`}>
      {/* Hàng tab ribbon */}
      <div className="dx-ribbon-tabs" role="tablist" aria-label="Thanh công cụ Word">
        {(
          [
            ["home", "Trang đầu"],
            ["insert", "Chèn"],
            ["layout", "Bố cục"],
            ["view", "Xem"],
          ] as [RibbonTab, string][]
        ).map(([id, label]) => (
          <button key={id} type="button" role="tab" aria-selected={tab === id} className={`dx-rtab ${tab === id ? "is-active" : ""}`} onClick={() => setTab(id)}>
            {label}
          </button>
        ))}
        <div className="dx-rtabs-spacer" />
        {readOnly && <span className="dx-ro-badge">Chỉ xem</span>}
        <TBtn icon="undo" label="Hoàn tác" shortcut="Ctrl+Z" disabled={disabled || !editor.can().undo()} onClick={() => editor.chain().focus().undo().run()} />
        <TBtn icon="redo" label="Làm lại" shortcut="Ctrl+Y" disabled={disabled || !editor.can().redo()} onClick={() => editor.chain().focus().redo().run()} />
      </div>

      {/* Bảng lệnh của tab */}
      <div className="dx-ribbon" role="tabpanel">
        {tab === "home" && (
          <>
            <Group label="Bảng tạm">
              <BigBtn icon="paste" label="Dán" disabled={disabled} onClick={() => clip("paste")} shortcut="Ctrl+V" />
              <div className="dx-stack">
                <TBtn icon="cut" label="Cắt" shortcut="Ctrl+X" disabled={disabled} onClick={() => clip("cut")} />
                <TBtn icon="copy" label="Sao chép" shortcut="Ctrl+C" onClick={() => clip("copy")} />
              </div>
            </Group>
            <Group label="Phông chữ">
              <div className="dx-rows">
                <div className="dx-row">
                  <select
                    className="tk-select dx-font"
                    aria-label="Phông chữ"
                    value={fontVal}
                    disabled={disabled}
                    onChange={(e) => (e.target.value === DEFAULT_FONT ? editor.chain().focus().unsetFontFamily().run() : editor.chain().focus().setFontFamily(e.target.value).run())}
                  >
                    {fontVal === "" && <option value="">(nhiều phông)</option>}
                    {!FONTS.includes(fontVal) && fontVal !== "" && <option value={fontVal}>{fontVal}</option>}
                    {FONTS.map((f) => (
                      <option key={f} value={f} style={{ fontFamily: f }}>
                        {f}
                      </option>
                    ))}
                  </select>
                  <select className="tk-select dx-size" aria-label="Cỡ chữ" value={sizeVal} disabled={disabled} onChange={(e) => editor.chain().focus().setFontSize(`${e.target.value}pt`).run()}>
                    {sizeVal === "" && <option value="">–</option>}
                    {!SIZES.includes(Number(sizeVal)) && sizeVal !== "" && <option value={sizeVal}>{sizeVal}</option>}
                    {SIZES.map((s) => (
                      <option key={s} value={String(s)}>
                        {s}
                      </option>
                    ))}
                  </select>
                  <TBtn icon="grow" label="Tăng cỡ chữ" disabled={disabled} onClick={() => stepSize(1)} />
                  <TBtn icon="shrink" label="Giảm cỡ chữ" disabled={disabled} onClick={() => stepSize(-1)} />
                </div>
                <div className="dx-row">
                  <TBtn icon="bold" label="Đậm" shortcut="Ctrl+B" active={editor.isActive("bold")} disabled={disabled} onClick={() => editor.chain().focus().toggleBold().run()} />
                  <TBtn icon="italic" label="Nghiêng" shortcut="Ctrl+I" active={editor.isActive("italic")} disabled={disabled} onClick={() => editor.chain().focus().toggleItalic().run()} />
                  <TBtn icon="underline" label="Gạch chân" shortcut="Ctrl+U" active={editor.isActive("underline")} disabled={disabled} onClick={() => editor.chain().focus().toggleUnderline().run()} />
                  <TBtn icon="strike" label="Gạch ngang" active={editor.isActive("strike")} disabled={disabled} onClick={() => editor.chain().focus().toggleStrike().run()} />
                  <span className="dx-mini-sep" />
                  <button
                    type="button"
                    className="tk-tool dx-colorbtn"
                    aria-label="Màu chữ"
                    title="Màu chữ"
                    disabled={disabled}
                    onMouseDown={(e) => e.preventDefault()}
                    onClick={() => editor.chain().focus().setColor(textColor).run()}
                  >
                    <span className="dx-colorA">A</span>
                    <span className="dx-colorbar" style={{ background: textColor }} />
                  </button>
                  <Dropdown label="Chọn màu chữ" button={null} disabled={disabled} width={180}>
                    {(close) => (
                      <Swatches
                        colors={TEXT_COLORS}
                        autoLabel="Tự động (đen)"
                        customLabel="Màu khác…"
                        onAuto={() => {
                          editor.chain().focus().unsetColor().run();
                          close();
                        }}
                        onPick={(c) => {
                          editor.chain().focus().setColor(c).run();
                          close();
                        }}
                      />
                    )}
                  </Dropdown>
                  <TBtn icon="highlight" label="Tô sáng" active={editor.isActive("highlight")} disabled={disabled} onClick={() => editor.chain().focus().toggleHighlight({ color: HIGHLIGHTS[0] }).run()} />
                  <Dropdown label="Chọn màu tô sáng" button={null} disabled={disabled} width={180}>
                    {(close) => (
                      <Swatches
                        colors={HIGHLIGHTS}
                        autoLabel="Không tô"
                        customLabel="Màu khác…"
                        onAuto={() => {
                          editor.chain().focus().unsetHighlight().run();
                          close();
                        }}
                        onPick={(c) => {
                          editor.chain().focus().setHighlight({ color: c }).run();
                          close();
                        }}
                      />
                    )}
                  </Dropdown>
                  <TBtn icon="clear" label="Xóa định dạng" disabled={disabled} onClick={() => editor.chain().focus().unsetAllMarks().run()} />
                </div>
              </div>
            </Group>
            <Group label="Đoạn văn">
              <div className="dx-rows">
                <div className="dx-row">
                  <TBtn icon="listBullet" label="Danh sách chấm" active={editor.isActive("bulletList")} disabled={disabled} onClick={() => editor.chain().focus().toggleBulletList().run()} />
                  <Dropdown label="Tùy chọn danh sách chấm" button={null} disabled={disabled}>
                    {(close) => (
                      <>
                        <MenuItem active={editor.isActive("bulletList")} onSelect={() => (editor.chain().focus().toggleBulletList().run(), close())}>
                          • Danh sách chấm tròn
                        </MenuItem>
                        <MenuItem onSelect={() => (editor.chain().focus().liftListItem("listItem").run(), close())}>Bỏ danh sách</MenuItem>
                      </>
                    )}
                  </Dropdown>
                  <TBtn icon="listNumber" label="Danh sách số" active={editor.isActive("orderedList")} disabled={disabled} onClick={() => editor.chain().focus().toggleOrderedList().run()} />
                  <Dropdown label="Tùy chọn danh sách số" button={null} disabled={disabled}>
                    {(close) => (
                      <>
                        <MenuItem active={editor.isActive("orderedList")} onSelect={() => (editor.chain().focus().toggleOrderedList().run(), close())}>
                          1. 2. 3. (cấp con: a. b. c.)
                        </MenuItem>
                        <MenuItem onSelect={() => (editor.chain().focus().liftListItem("listItem").run(), close())}>Bỏ danh sách</MenuItem>
                      </>
                    )}
                  </Dropdown>
                  <TBtn icon="outdent" label="Giảm thụt lề" shortcut="Shift+Tab" disabled={disabled} onClick={() => editor.chain().focus().outdent().run()} />
                  <TBtn icon="indent" label="Tăng thụt lề" shortcut="Tab" disabled={disabled} onClick={() => editor.chain().focus().indent().run()} />
                </div>
                <div className="dx-row">
                  {(["left", "center", "right", "justify"] as const).map((a) => (
                    <TBtn
                      key={a}
                      icon={`align${a[0].toUpperCase()}${a.slice(1)}`}
                      label={{ left: "Căn trái", center: "Căn giữa", right: "Căn phải", justify: "Căn đều hai bên" }[a]}
                      shortcut={{ left: "Ctrl+Shift+L", center: "Ctrl+Shift+E", right: "Ctrl+Shift+R", justify: "Ctrl+Shift+J" }[a]}
                      active={editor.isActive({ textAlign: a })}
                      disabled={disabled}
                      onClick={() => editor.chain().focus().setTextAlign(a).run()}
                    />
                  ))}
                </div>
              </div>
            </Group>
            <Group label="Kiểu">
              <Dropdown
                label="Kiểu đoạn"
                disabled={disabled}
                width={220}
                button={
                  <span className="dx-style-btn">
                    <DxIcon name="style" size={22} />
                    <span>{STYLES.find((s) => s.id === currentStyle)?.label}</span>
                  </span>
                }
              >
                {(close) =>
                  STYLES.map((s) => (
                    <MenuItem
                      key={s.id}
                      active={s.id === currentStyle}
                      onSelect={() => {
                        applyStyle(s.id);
                        close();
                      }}
                    >
                      <span className={`dx-style-preview dx-sp-${s.id}`}>{s.label}</span>
                    </MenuItem>
                  ))
                }
              </Dropdown>
            </Group>
            <Group label="Chỉnh sửa">
              <BigBtn icon="search" label="Tìm" shortcut="Ctrl+F" onClick={() => setFind({ open: true, replace: false })} />
              {!readOnly && <BigBtn icon="paper" label="Thay" shortcut="Ctrl+H" onClick={() => setFind({ open: true, replace: true })} />}
            </Group>
          </>
        )}

        {tab === "insert" && (
          <>
            <Group label="Bảng">
              <BigBtn icon="table" label="Bảng" disabled={disabled} onClick={() => editor.chain().focus().insertTable({ rows: 3, cols: 3, withHeaderRow: true }).run()} />
              {inTable && (
                <div className="dx-rows">
                  <div className="dx-row">
                    <TBtn icon="rowAbove" label="Chèn hàng phía trên" disabled={disabled} onClick={() => editor.chain().focus().addRowBefore().run()} />
                    <TBtn icon="rowBelow" label="Chèn hàng phía dưới" disabled={disabled} onClick={() => editor.chain().focus().addRowAfter().run()} />
                    <TBtn icon="delRow" label="Xóa hàng" disabled={disabled} onClick={() => editor.chain().focus().deleteRow().run()} />
                    <TBtn icon="merge" label="Gộp ô" disabled={disabled || !editor.can().mergeCells()} onClick={() => editor.chain().focus().mergeCells().run()} />
                  </div>
                  <div className="dx-row">
                    <TBtn icon="colLeft" label="Chèn cột bên trái" disabled={disabled} onClick={() => editor.chain().focus().addColumnBefore().run()} />
                    <TBtn icon="colRight" label="Chèn cột bên phải" disabled={disabled} onClick={() => editor.chain().focus().addColumnAfter().run()} />
                    <TBtn icon="delCol" label="Xóa cột" disabled={disabled} onClick={() => editor.chain().focus().deleteColumn().run()} />
                    <TBtn icon="split" label="Tách ô" disabled={disabled || !editor.can().splitCell()} onClick={() => editor.chain().focus().splitCell().run()} />
                    <TBtn icon="trash" label="Xóa bảng" disabled={disabled} onClick={() => editor.chain().focus().deleteTable().run()} />
                  </div>
                </div>
              )}
            </Group>
            <Group label="Hình ảnh">
              <BigBtn icon="image" label="Ảnh" disabled={disabled} onClick={() => fileRef.current?.click()} />
              {imageSelected && (
                <div className="dx-rows">
                  <label className="dx-row dx-inline-field">
                    Rộng
                    <input
                      className="tk-input tk-input-sm"
                      type="number"
                      min={16}
                      max={2000}
                      aria-label="Chiều rộng ảnh (px)"
                      value={Number(editor.getAttributes("image").width) || ""}
                      placeholder="gốc"
                      disabled={disabled}
                      onChange={(e) => {
                        const w = Number(e.target.value);
                        editor.chain().updateAttributes("image", { width: w > 0 ? String(w) : null, height: null }).run();
                      }}
                    />
                    px
                  </label>
                  <div className="dx-row">
                    <Button
                      disabled={disabled}
                      onClick={() => {
                        setPendingImage({ src: "", alt: String(editor.getAttributes("image").alt ?? "") });
                        setModal("imageAlt");
                      }}
                    >
                      Văn bản thay thế…
                    </Button>
                  </div>
                </div>
              )}
              <input ref={fileRef} type="file" hidden accept="image/png,image/jpeg,image/gif,image/bmp" onChange={(e) => (onPickImage(e.target.files?.[0]), (e.target.value = ""))} />
            </Group>
            <Group label="Trang">
              <BigBtn icon="pageBreak" label="Ngắt trang" shortcut="Ctrl+Enter" disabled={disabled} onClick={() => editor.chain().focus().setPageBreak().run()} />
            </Group>
            <Group label="Liên kết">
              <BigBtn icon="link" label="Liên kết" disabled={disabled} onClick={() => setModal("link")} />
              {editor.isActive("link") && <TBtn icon="trash" label="Bỏ liên kết" disabled={disabled} onClick={() => editor.chain().focus().extendMarkRange("link").unsetDocLink().run()} />}
            </Group>
          </>
        )}

        {tab === "layout" && (
          <>
            <Group label="Khổ giấy">
              <div className="dx-rows">
                <label className="dx-inline-field">
                  <DxIcon name="paper" />
                  <select className="tk-select" aria-label="Khổ giấy" value={setup.pageSize} disabled={disabled} onChange={(e) => changeSetup({ ...setup, pageSize: e.target.value as FullSetup["pageSize"] })}>
                    <option value="A4">A4 (21 × 29,7 cm)</option>
                    <option value="Letter">Letter (21,6 × 27,9 cm)</option>
                  </select>
                </label>
              </div>
            </Group>
            <Group label="Hướng">
              <div className="dx-rows">
                <label className="dx-inline-field">
                  <DxIcon name="orientation" />
                  <select className="tk-select" aria-label="Hướng giấy" value={setup.landscape ? "l" : "p"} disabled={disabled} onChange={(e) => changeSetup({ ...setup, landscape: e.target.value === "l" })}>
                    <option value="p">Dọc</option>
                    <option value="l">Ngang</option>
                  </select>
                </label>
              </div>
            </Group>
            <Group label="Lề">
              <BigBtn icon="margins" label="Lề trang…" disabled={disabled} onClick={() => setModal("margins")} />
            </Group>
          </>
        )}

        {tab === "view" && (
          <>
            <Group label="Hiển thị">
              <BigBtn icon="outline" label={outlineOpen ? "Ẩn dàn ý" : "Hiện dàn ý"} className={outlineOpen ? "is-active" : ""} aria-pressed={outlineOpen} onClick={() => setOutlineOpen((o) => !o)} />
            </Group>
            <Group label="Thu phóng">
              <TBtn icon="zoomOut" label="Thu nhỏ" shortcut="Ctrl+-" onClick={() => zoomBy(-1)} />
              <span className="dx-zoomval" aria-live="polite">
                {Math.round(zoom * 100)}%
              </span>
              <TBtn icon="zoomIn" label="Phóng to" shortcut="Ctrl+=" onClick={() => zoomBy(1)} />
              <Button onClick={() => zoomBy(0)}>100%</Button>
              <Button onClick={fitWidth}>Vừa chiều rộng</Button>
            </Group>
            <Group label="Xuất">
              <BigBtn icon="export" label="Xuất PDF" onClick={() => host.command("export-pdf")} />
              <BigBtn icon="print" label="In" onClick={() => host.command("print")} />
            </Group>
          </>
        )}
      </div>

      {find.open && (
        <FindBar
          onFind={onFind}
          onReplace={readOnly ? undefined : onReplace}
          onReplaceAll={readOnly ? undefined : onReplaceAll}
          onClose={closeFind}
          count={findState.matches.length}
          current={Math.max(0, findState.current)}
          showReplace={find.replace && !readOnly}
          scopeLabel="toàn văn bản"
        />
      )}

      {bannerOpen && warnings.length > 0 && (
        <Banner kind="warning" onClose={() => setBannerOpen(false)}>
          <ul className="dx-warnlist">
            {warnings.map((w) => (
              <li key={w}>{WARNING_TEXT[w]}</li>
            ))}
          </ul>
        </Banner>
      )}

      <div className="tk-editor-body">
        {outlineOpen && (
          <nav className="tk-sidepanel dx-outline" aria-label="Dàn ý">
            <h3>Dàn ý</h3>
            {outline.length === 0 ? (
              <p className="tk-empty">Chưa có đề mục. Dùng Kiểu → Đề mục 1, 2, 3 để tạo dàn ý.</p>
            ) : (
              <ul>
                {outline.map((h, i) => (
                  <li key={`${h.pos}-${i}`}>
                    <button
                      type="button"
                      className={`dx-outline-item lvl-${h.level}`}
                      onClick={() => {
                        editor.chain().focus().setTextSelection(h.pos + 1).run();
                        const dom = editor.view.nodeDOM(h.pos) as HTMLElement | null;
                        dom?.scrollIntoView({ block: "start", behavior: "smooth" });
                      }}
                    >
                      {h.text || "(trống)"}
                    </button>
                  </li>
                ))}
              </ul>
            )}
          </nav>
        )}
        <div className="tk-canvas dx-canvas" ref={canvasRef} onScroll={measurePages}>
          <div className="dx-zoom" style={{ zoom }}>
            <div className="dx-hruler-wrap" style={{ width: dims.w + 30 }}>
              <div className="dx-ruler-corner" />
              <HRuler widthPx={dims.w} marginLeftPx={dims.ml} marginRightPx={dims.mr} />
            </div>
            <div className="dx-stage" style={{ width: dims.w + 30 }}>
              <VRuler heightPx={pages.count * dims.h} pageHeightPx={dims.h} marginTopPx={dims.mt} marginBottomPx={dims.mb} />
              <div
                ref={pageRef}
                className="dx-page"
                style={{
                  width: dims.w,
                  minHeight: dims.h,
                  padding: `${dims.mt}px ${dims.mr}px ${dims.mb}px ${dims.ml}px`,
                  backgroundSize: `100% ${dims.h}px`,
                }}
                onMouseDown={(e) => {
                  if (e.target === e.currentTarget) {
                    e.preventDefault();
                    editor.commands.focus("end");
                  }
                }}
              >
                <EditorContent editor={editor} />
                {Array.from({ length: pages.count - 1 }, (_, i) => (
                  <div key={i} className="dx-pageline" style={{ top: (i + 1) * dims.h }} aria-hidden="true">
                    <span>Trang {i + 2}</span>
                  </div>
                ))}
              </div>
            </div>
          </div>
        </div>
      </div>

      {modal === "margins" && <MarginsModal setup={setup} onClose={() => setModal(null)} onApply={(m) => (changeSetup({ ...setup, margins: m }), setModal(null))} />}
      {modal === "link" && (
        <LinkModal
          initial={String(editor.getAttributes("link").href ?? "https://")}
          hasSelection={!editor.state.selection.empty}
          onClose={() => setModal(null)}
          onApply={(href, text) => {
            const c = editor.chain().focus();
            if (editor.state.selection.empty && !editor.isActive("link")) c.insertContent({ type: "text", text: text || href, marks: [{ type: "link", attrs: { href } }] }).run();
            else c.extendMarkRange("link").setDocLink(href).run();
            setModal(null);
          }}
        />
      )}
      {(modal === "imageInsert" || modal === "imageAlt") && pendingImage && (
        <Modal
          title={modal === "imageInsert" ? "Chèn ảnh" : "Văn bản thay thế cho ảnh"}
          onClose={() => setModal(null)}
          footer={
            <>
              <Button onClick={() => setModal(null)}>Hủy</Button>
              <Button
                variant="primary"
                onClick={() => {
                  if (modal === "imageInsert") {
                    editor.chain().focus().setImage({ src: pendingImage.src, alt: pendingImage.alt }).run();
                    if (pendingImage.width) editor.chain().updateAttributes("image", { width: String(pendingImage.width) }).run();
                  } else editor.chain().focus().updateAttributes("image", { alt: pendingImage.alt }).run();
                  setModal(null);
                }}
              >
                {modal === "imageInsert" ? "Chèn" : "Áp dụng"}
              </Button>
            </>
          }
        >
          {modal === "imageInsert" && <img className="dx-img-preview" src={pendingImage.src} alt="" />}
          <Field label="Văn bản thay thế (alt)" hint="Mô tả ngắn cho người dùng trình đọc màn hình.">
            <input className="tk-input" value={pendingImage.alt} onChange={(e) => setPendingImage({ ...pendingImage, alt: e.target.value })} />
          </Field>
        </Modal>
      )}
    </div>
  );
});

function cmOf(tw: number) {
  return Math.round((tw / 567) * 100) / 100;
}

function MarginsModal({ setup, onClose, onApply }: { setup: FullSetup; onClose: () => void; onApply: (m: FullSetup["margins"]) => void }) {
  const [m, setM] = useState({ top: cmOf(setup.margins.top), right: cmOf(setup.margins.right), bottom: cmOf(setup.margins.bottom), left: cmOf(setup.margins.left) });
  const dims = pageDims(setup);
  const valid = (Object.values(m) as number[]).every((v) => Number.isFinite(v) && v >= 0 && v <= 10) && (m.left + m.right) * (96 / 2.54) < dims.w - 100 && (m.top + m.bottom) * (96 / 2.54) < dims.h - 100;
  const labels: Record<keyof typeof m, string> = { top: "Trên", bottom: "Dưới", left: "Trái", right: "Phải" };
  return (
    <Modal
      title="Lề trang"
      onClose={onClose}
      footer={
        <>
          <Button onClick={onClose}>Hủy</Button>
          <Button variant="primary" disabled={!valid} onClick={() => onApply({ top: Math.round(m.top * 567), right: Math.round(m.right * 567), bottom: Math.round(m.bottom * 567), left: Math.round(m.left * 567) })}>
            Áp dụng
          </Button>
        </>
      }
    >
      <Field label="Mẫu lề">
        <select
          className="tk-select"
          defaultValue=""
          onChange={(e) => {
            const p = MARGIN_PRESETS.find((x) => x.id === e.target.value);
            if (p) setM({ top: cmOf(p.margins.top), right: cmOf(p.margins.right), bottom: cmOf(p.margins.bottom), left: cmOf(p.margins.left) });
          }}
        >
          <option value="">— Chọn mẫu —</option>
          {MARGIN_PRESETS.map((p) => (
            <option key={p.id} value={p.id}>
              {p.label}
            </option>
          ))}
        </select>
      </Field>
      <div className="dx-margin-grid">
        {(Object.keys(labels) as (keyof typeof m)[]).map((k) => (
          <Field key={k} label={`${labels[k]} (cm)`}>
            <input className="tk-input" type="number" step={0.1} min={0} max={10} value={m[k]} onChange={(e) => setM({ ...m, [k]: Number(e.target.value) })} />
          </Field>
        ))}
      </div>
      {!valid && <p className="dx-error">Lề không hợp lệ: mỗi lề từ 0 đến 10 cm và vùng soạn thảo phải còn đủ chỗ.</p>}
    </Modal>
  );
}

function LinkModal({ initial, hasSelection, onClose, onApply }: { initial: string; hasSelection: boolean; onClose: () => void; onApply: (href: string, text: string) => void }) {
  const [href, setHref] = useState(initial);
  const [text, setText] = useState("");
  const valid = useMemo(() => /^(https?:\/\/[^\s]+|mailto:[^\s]+)$/i.test(href.trim()), [href]);
  return (
    <Modal
      title="Chèn liên kết"
      onClose={onClose}
      footer={
        <>
          <Button onClick={onClose}>Hủy</Button>
          <Button variant="primary" disabled={!valid} onClick={() => onApply(href.trim(), text.trim())}>
            Áp dụng
          </Button>
        </>
      }
    >
      <Field label="Địa chỉ" hint="Chỉ nhận http(s):// hoặc mailto:. Liên kết không tự mở trong trình soạn.">
        <input className="tk-input" value={href} onChange={(e) => setHref(e.target.value)} />
      </Field>
      {!hasSelection && (
        <Field label="Chữ hiển thị">
          <input className="tk-input" value={text} placeholder={href} onChange={(e) => setText(e.target.value)} />
        </Field>
      )}
    </Modal>
  );
}

export type { Editor };
