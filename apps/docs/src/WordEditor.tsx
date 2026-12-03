import { forwardRef, useCallback, useEffect, useImperativeHandle, useMemo, useRef, useState, type CSSProperties, type ForwardedRef } from "react";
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
import { AiBatchPanel, AiPanel, Banner, orgOff, Button, Field, FindBar, Modal, escapeHtml, isComposing, type AiStatus, type EditorHandle, type EditorHost, type EditorProps, type ExportPayload } from "@taki/ui";
import {
  computeFieldResult,
  DEFAULT_MARGINS,
  emptyHeaderFooter,
  exportDocx,
  htmlToMarkdown,
  importDocx,
  inlineObjectInfo,
  initialsOf,
  insertFieldCode,
  PAGE_SIZES,
  partForPage,
  partHtml,
  resolveRevisions,
  snapshotBlocks,
  type BlockSnapshot,
  type CommentInfo,
  type DocxSource,
  type HeaderFooterModel,
  type HFKind,
  type HFPart,
  type InlineObjInfo,
  type InsertFieldType,
  type OpaqueEdits,
  type NotePara,
  type PageSetup,
  type PrintInfo,
} from "@taki/docx-engine";
import { HeaderFooterDialog } from "./HeaderFooter";
import { buildPdfSections } from "./pdfSections";
import { CompareDialog } from "./CompareDialog";
import { MailMergeDialog, MergeSourceDialog, type MergeData } from "./MailMerge";
import {
  addCommentRange,
  addToDictionary,
  anchoredCommentIds,
  CommentMark,
  commentAnchor,
  DeletionMark,
  headingEntries,
  InsertionMark,
  listChanges,
  MergeField,
  removeCommentIds,
  resolveChanges,
  setSpell,
  setTrack,
  SpellCheck,
  spellKey,
  TocNode,
  TrackChanges,
  trackKey,
  updateAllTocs,
  type ChangeItem,
} from "./review";
import { ReviewPanel } from "./ReviewPanel";
import { suggest } from "./spell";
import { applyTextDiff, rangeTouched } from "./aiApply";
import { DocLink, docNoteEdits, FindHighlight, FontSize, Indent, LockedBlock, equationsForPrint, newObjectKey, NoteEditsAttr, NoteRef, PageBreak, ParagraphStyle, SourceId, clearObjectDisplay, findInDoc, findKey, setObjectDisplay, type Match } from "./extensions";
import { Pagination } from "./pagination";
import { FieldNameDialog } from "./InsertObject";
import { dropUnusedVectors, requestVectors, retainVectors, resolveVectorHtml, resolveVectorModel, resolveVectorPrint, useVectorVersion, whenVectorsIdle, WordImage } from "./vectors";
import { initialNoteHtml, noteParasPrintHtml, noteParasText } from "./NoteEditor";
import { FootnoteAreas, NoteEditDialog, ObjectEditDialog, katexHtml, katexMathMl, revealNote, revealRef, usePageLayout, type ObjEdit } from "./NotesLayer";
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

/**
 * Biến CSS cho ảnh neo của đầu/chân trang (định vị theo trang, xem hfrender): gốc trang so với khung đầu/chân trang
 * (`slotTop` = vị trí khung tính từ mép trên trang), khổ và lề trang. Khoảng đầu/chân trang = phần đệm 26px của khung.
 */
function anchorVars(d: ReturnType<typeof pageDims>, slotTop: number): CSSProperties {
  return { "--tk-ox": `${-d.ml}px`, "--tk-oy": `${-slotTop}px`, "--tk-pw": `${d.w}px`, "--tk-ph": `${d.h}px`, "--tk-ml": `${d.ml}px`, "--tk-mr": `${d.mr}px`, "--tk-mt": `${d.mt}px`, "--tk-mb": `${d.mb}px`, "--tk-hd": "26px", "--tk-fd": "26px" } as CSSProperties;
}

/** CSS kiểu chữ tài liệu — dùng chung cho trang soạn, xuất HTML và PDF. */
/** Bản PrintInfo dùng chú thích đã sửa (PDF/In khớp nội dung sẽ lưu). */
function printWithEdits(print: PrintInfo | undefined, edits: Record<string, NotePara[]>): PrintInfo | undefined {
  if (!print || !Object.keys(edits).length) return print;
  const html = { ...(print.footnotesHtml ?? {}) };
  const text: Record<string, string[]> = {};
  // Chú thích đã sửa: HTML có định dạng từng chữ (PDF/In giữ đậm/nghiêng…), chữ thuần làm dự phòng.
  for (const [id, paras] of Object.entries(edits)) {
    html[id] = noteParasPrintHtml(paras);
    text[id] = noteParasText(paras);
  }
  return { ...print, footnotes: { ...print.footnotes, ...text }, footnotesHtml: html };
}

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
.dx-doc ins{color:#1e6b3a;text-decoration:underline}
.dx-doc del{color:#b3261e;text-decoration:line-through}
.dx-doc .dx-toc{margin:0 0 10pt}
.dx-doc .dx-toc-head strong{font-size:14pt}
.dx-doc .dx-toc-row{margin:2pt 0}
.dx-doc .dx-toc-row.lvl-2{padding-left:18pt}
.dx-doc .dx-toc-row.lvl-3{padding-left:36pt}
.dx-doc .dx-toc-update{display:none}
.dx-doc .dx-noteref{vertical-align:super;font-size:72%;color:#1f4e9c;cursor:default}
.dx-doc .dx-field{background:rgba(31,78,156,.10);border-radius:2px;padding:0 1px;cursor:default}
@media print{.dx-doc .dx-field{background:none;padding:0}}
.dx-doc .dx-locked{margin:0 0 6pt;padding:4pt 6pt;border:1px dashed #b8b8b0;border-radius:3px;background:#fafaf7;color:#444}
.dx-page .dx-locked::before{content:"Hộp văn bản · chỉ đọc";display:block;font:10px var(--font-ui,sans-serif);color:#888;margin-bottom:2px}
`;

const WARNING_KEYS = Object.keys(WARNING_TEXT);

export const WordEditor = forwardRef(function WordEditor(props: EditorProps, ref: ForwardedRef<EditorHandle>) {
  const { doc, host } = props;
  const [loaded, setLoaded] = useState<{ html: string; warnings: string[]; setup: FullSetup; comments: CommentInfo[]; source?: DocxSource; hf?: HeaderFooterModel; print?: PrintInfo } | null>(null);
  const [error, setError] = useState<string | null>(null);
  const docRef = useRef(doc);
  docRef.current = doc;

  // Chỉ nạp lại khi đúng tài liệu/nội dung đổi (mở tệp khác, tải lại sau sửa ngoài). Sau khi Lưu, shell thay
  // đối tượng `doc` (tên/định dạng mới) nhưng giữ nguyên bytes: KHÔNG được nhập lại — nhập lại sinh tiền tố
  // mã khối mới, ảnh chụp khối và HTML trong trình soạn vẫn mang tiền tố cũ → lần lưu sau mất hết định dạng.
  useEffect(() => {
    const doc = docRef.current;
    let alive = true;
    let releaseVectors: (() => void) | null = null;
    (async () => {
      try {
        const fromDoc = doc.warnings.filter((w) => WARNING_KEYS.includes(w));
        if (!doc.bytes) {
          if (alive) setLoaded({ html: "<p></p>", warnings: fromDoc, setup: { ...DEFAULT_SETUP, margins: { ...DEFAULT_MARGINS } }, comments: [] });
          return;
        }
        // Giữ gói gốc: lưu đè chỉ thay phần đã sửa, giữ phông/cỡ/màu/khoảng cách, header/footer, section…
        // EMF/WMF chuyển trong Web Worker (không chặn mở tệp/gõ phím): ảnh hiện ô "đang vẽ" rồi tự thay bằng SVG.
        const r = await importDocx(doc.bytes, { fidelity: true, deferVectors: true });
        if (alive && r.vectorJobs?.length) {
          // Giữ kết quả ảnh đầu/chân trang/chú thích của tài liệu này tới khi đóng (không bị loại khỏi bộ nhớ đệm).
          releaseVectors = retainVectors(r.vectorJobs.map((j) => j.key));
          requestVectors(r.vectorJobs);
        }
        const setup: FullSetup = {
          pageSize: r.page?.pageSize ?? "A4",
          landscape: r.page?.landscape ?? false,
          margins: r.page?.margins ?? { ...DEFAULT_MARGINS },
        };
        const warnings = [...new Set([...(r.source ? [] : ["formattingSimplified"]), ...r.warnings, ...fromDoc])];
        if (alive) setLoaded({ html: r.html || "<p></p>", warnings, setup, comments: r.comments, source: r.source, hf: r.headerFooter, print: r.print });
      } catch (e) {
        console.error(e);
        if (alive) setError("Không đọc được nội dung DOCX. Tệp có thể bị hỏng hoặc dùng cấu trúc chưa hỗ trợ.");
      }
    })();
    return () => {
      alive = false;
      releaseVectors?.();
      // Đóng/thay tài liệu: bỏ kết quả EMF/WMF không còn ai dùng (sau khi khung nhìn ảnh của trình soạn đã hủy).
      setTimeout(dropUnusedVectors, 1500);
    };
  }, [doc.docId, doc.bytes]);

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
  return <DocsInner {...props} ref={ref} initialHtml={loaded.html} initialWarnings={loaded.warnings} initialSetup={loaded.setup} initialComments={loaded.comments} source={loaded.source} initialHf={loaded.hf} print={loaded.print} host={host} />;
});

type InnerProps = EditorProps & { initialHtml: string; initialWarnings: string[]; initialSetup: FullSetup; initialComments: CommentInfo[]; source?: DocxSource; initialHf?: HeaderFooterModel; print?: PrintInfo };

/** Đầu/chân trang hiển thị trong khung trang (chỉ đọc, bấm đúp để sửa). */
function HfBand({ part, kind, page, total, onOpen }: { part: HFPart | undefined; kind: HFKind; page: number; total: number; onOpen: () => void }) {
  const raw = part ? partHtml(part, { fields: "values", page, total }) : "";
  useVectorVersion(raw.includes("data-tk-vkey")); // vẽ lại khi ảnh EMF/WMF của đầu/chân trang chuyển xong
  const label = kind === "header" ? "Đầu trang" : "Chân trang";
  return (
    <div
      className={`dx-hf-band is-${kind} ${part ? "" : "is-empty"}`}
      title={`${label} — bấm đúp để sửa`}
      onDoubleClick={onOpen}
      dangerouslySetInnerHTML={{ __html: part ? resolveVectorHtml(raw) : `<span class="dx-hf-ph">${label}</span>` }}
    />
  );
}

type RibbonTab = "home" | "insert" | "layout" | "references" | "review" | "view";

/** Tên tác giả cho nhận xét/thay đổi — lưu cục bộ trên máy. */
function storedAuthor(): string | null {
  try {
    return localStorage.getItem("taki.author");
  } catch {
    return null;
  }
}

const DocsInner = forwardRef(function DocsInner({ doc, host, active, initialHtml, initialWarnings, initialSetup, initialComments, source, initialHf, print: printRaw }: InnerProps, ref: ForwardedRef<EditorHandle>) {
  // Chú thích có ảnh EMF/WMF: thay ô "đang vẽ" bằng SVG khi worker xong (chỉ hiển thị — không phải chỉnh sửa).
  const hasPrintVectors = useMemo(() => Object.values(printRaw?.footnotesHtml ?? {}).some((h) => h.includes("data-tk-vkey")), [printRaw]);
  const vectorVersion = useVectorVersion(hasPrintVectors);
  const print = useMemo(() => resolveVectorPrint(printRaw), [printRaw, vectorVersion]);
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
  const [modal, setModal] = useState<null | "margins" | "link" | "imageAlt" | "imageInsert" | "compare" | "mergeSource" | "merge" | "author" | "comment" | "header" | "footer">(null);
  /** Đầu/chân trang (DOC-05). */
  const [hf, setHf] = useState<HeaderFooterModel>(() => initialHf ?? emptyHeaderFooter());
  const hfRef = useRef(hf);
  hfRef.current = hf;
  const [comments, setComments] = useState<CommentInfo[]>(initialComments);
  const commentsRef = useRef(comments);
  commentsRef.current = comments;
  const [side, setSide] = useState<null | "review" | "ai" | "ai-batch">(initialComments.length || /<(ins|del) data-author/.test(initialHtml) ? "review" : null);
  const [reviewTab, setReviewTab] = useState<"comments" | "changes">(initialComments.length ? "comments" : "changes");
  const [changes, setChanges] = useState<ChangeItem[]>([]);
  const [anchored, setAnchored] = useState<Set<string>>(new Set());
  const [tracking, setTracking] = useState(false);
  const [showMarkup, setShowMarkup] = useState(true);
  // Tổ chức tắt chính tả (VN-08) → không gạch chân.
  const [spellOn, setSpellOn] = useState(() => !orgOff("VN-08"));
  const [activeComment, setActiveComment] = useState<string | null>(null);
  const [author, setAuthor] = useState<string>(() => storedAuthor() ?? "Tôi");
  const [pendingAuthorAction, setPendingAuthorAction] = useState<null | "track" | "comment">(null);
  const [commentDraft, setCommentDraft] = useState<{ from: number; to: number; text: string } | null>(null);
  const [mergeData, setMergeData] = useState<MergeData | null>(null);
  const [spellMenu, setSpellMenu] = useState<null | { x: number; y: number; from: number; to: number; word: string; suggestions: string[] }>(null);
  const [aiTarget, setAiTarget] = useState<null | { from: number; to: number; original: string; scope: string; context?: string }>(null);
  const aiRange = useRef<{ from: number; to: number; original: string; dirty: boolean } | null>(null);
  const [aiStatus, setAiStatus] = useState<AiStatus | null>(null);
  const [pendingImage, setPendingImage] = useState<{ src: string; alt: string; width?: number } | null>(null);
  const [outline, setOutline] = useState<{ level: number; text: string; pos: number }[]>([]);
  const [pages, setPages] = useState({ count: 1, current: 1 });
  /** Chú thích cuối trang đã sửa (mã → đoạn chữ) và ô trường/công thức đã sửa (khóa → bản sửa). */
  // Nguồn thật: thuộc tính tkNotes của nút doc (nằm trong lịch sử hoàn tác); state này chỉ để vẽ lại.
  const [noteEdits, setNoteEditsView] = useState<Record<string, NotePara[]>>({});
  const noteEditsRef = useRef(noteEdits);
  noteEditsRef.current = noteEdits;
  const objEditsRef = useRef<Record<string, ObjEdit[]>>({});
  const [noteEditing, setNoteEditing] = useState<{ id: string; label: string } | null>(null);
  const [objEditing, setObjEditing] = useState<{ key: string; pos: number; label: string; info: InlineObjInfo } | null>(null);
  const objInfoRef = useRef<Record<string, InlineObjInfo> | null>(null);
  /** Chèn → Trường (MERGEFIELD/SEQ hỏi tên) / Chèn → Công thức (hộp LaTeX trống). */
  const [fieldAsk, setFieldAsk] = useState<null | "MERGEFIELD" | "SEQ">(null);
  const [eqInsert, setEqInsert] = useState(false);
  const measureRef = useRef<HTMLDivElement>(null);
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
      // Mặc định "start" (không ghi): chọn "Trái" được ghi rõ ra HTML để lưu đè thay được căn lề gốc.
      TextAlign.configure({ types: ["heading", "paragraph"], alignments: ["left", "center", "right", "justify"], defaultAlignment: "start" }),
      TextStyle,
      Color,
      Highlight.configure({ multicolor: true }),
      FontFamily,
      FontSize,
      Indent,
      ParagraphStyle,
      PageBreak,
      SourceId,
      NoteRef,
      NoteEditsAttr,
      Pagination,
      LockedBlock,
      DocLink,
      WordImage,
      Table.configure({ resizable: !readOnly, HTMLAttributes: { class: "dx-table" } }),
      TableRow,
      TableHeader,
      TableCell,
      FindHighlight,
      CommentMark,
      InsertionMark,
      DeletionMark,
      TocNode,
      MergeField,
      TrackChanges.configure({ author: storedAuthor() ?? "Tôi", onBlocked: (msg) => hostRef.current.notify(msg, "warning") }),
      SpellCheck,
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
    onTransaction: ({ editor: ed }) => {
      const n = docNoteEdits(ed.state.doc);
      if (n !== noteEditsRef.current) {
        noteEditsRef.current = n;
        setNoteEditsView(n);
      }
    },
  });

  /** Ảnh HTML từng khối ngay sau khi mở (trước mọi chỉnh sửa) — khối nào còn khớp được chép nguyên XML gốc khi lưu. */
  const snapshotRef = useRef<BlockSnapshot | null>(null);
  useEffect(() => {
    if (editor && source && !snapshotRef.current) snapshotRef.current = snapshotBlocks(editor.getHTML());
  }, [editor, source]);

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
    setChanges(listChanges(editor.state.doc));
    setAnchored(anchoredCommentIds(editor.state.doc));
    const text = editor.state.doc.textBetween(0, editor.state.doc.content.size, " ", " ");
    const words = text.trim() ? text.trim().split(/\s+/u).length : 0;
    setCounts({ words, chars: text.replace(/\s/g, "").length });
  }, [editor]);

  const layoutPagesRef = useRef<number | null>(null);
  const measurePages = useCallback(() => {
    const page = pageRef.current;
    const canvas = canvasRef.current;
    if (!page || !canvas) return;
    const { h } = pageDims(setupRef.current);
    const count = layoutPagesRef.current ?? Math.max(1, Math.ceil((page.scrollHeight - 2) / h));
    const rel = canvas.scrollTop + canvas.clientHeight / 3 - page.offsetTop * zoom;
    const current = Math.min(count, Math.max(1, Math.floor(rel / (h * zoom)) + 1));
    setPages((p) => (p.count === count && p.current === current ? p : { count, current }));
  }, [zoom]);

  /* ------------ Dàn trang + chú thích cuối trang trên màn hình ------------ */
  const { layout } = usePageLayout(editor, pageRef, measureRef, pageDims(setup), print, noteEdits);
  layoutPagesRef.current = layout?.pages ?? null;
  useEffect(() => {
    measurePages();
  }, [layout, measurePages]);

  // Mã trường / LaTeX của công thức (đọc từ tệp gốc) — hiển thị công thức bằng KaTeX, mở hộp sửa.
  useEffect(() => {
    if (!source) return;
    let alive = true;
    let shown: string[] = [];
    void inlineObjectInfo(source.bytes, source.prefix)
      .then((info) => {
        if (!alive) return;
        objInfoRef.current = info;
        const eq: Record<string, string> = {};
        for (const [k, v] of Object.entries(info)) if (v.kind === "equation" && v.code && !v.lossy) eq[k] = v.code;
        shown = Object.keys(eq);
        setObjectDisplay(eq, (l) => katexHtml(l));
      })
      .catch(() => undefined);
    return () => {
      alive = false;
      clearObjectDisplay(shown);
    };
  }, [source]);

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

  /* ------------ Xem lại: tác giả, theo dõi thay đổi, đánh dấu ------------ */
  useEffect(() => {
    if (!editor) return;
    setTrack(editor, { enabled: tracking, author, final: !showMarkup, activeComment });
  }, [editor, tracking, author, showMarkup, activeComment]);

  useEffect(() => {
    if (editor && spellKey.getState(editor.state)?.enabled !== spellOn) setSpell(editor, { enabled: spellOn });
  }, [editor, spellOn]);

  /** Cần tên tác giả trước khi nhận xét/theo dõi (hỏi một lần, lưu trên máy). */
  const needAuthor = (action: "track" | "comment") => {
    if (storedAuthor()) return false;
    setPendingAuthorAction(action);
    setModal("author");
    return true;
  };

  const toggleTracking = () => {
    if (!tracking && needAuthor("track")) return;
    setTracking((t) => !t);
    host.notify(!tracking ? "Đã bật Theo dõi thay đổi: chữ thêm/xóa sẽ được đánh dấu." : "Đã tắt Theo dõi thay đổi.", "info");
  };

  const startComment = () => {
    if (!editor || readOnly) return;
    const { from, to, empty } = editor.state.selection;
    if (empty) {
      host.notify("Hãy chọn đoạn chữ cần nhận xét.", "info");
      return;
    }
    if (needAuthor("comment")) return;
    setCommentDraft({ from, to, text: "" });
    setModal("comment");
  };

  const commitComment = (draft: { from: number; to: number; text: string }) => {
    if (!editor || !draft.text.trim()) return;
    const id = `c${Date.now().toString(36)}`;
    const c: CommentInfo = { id, author, initials: initialsOf(author), date: new Date().toISOString(), text: draft.text.trim() };
    if (!addCommentRange(editor, id, draft.from, draft.to)) return;
    setComments((l) => [...l, c]);
    setSide("review");
    setReviewTab("comments");
    setActiveComment(id);
    host.changed();
  };

  const replyComment = (parentId: string, text: string) => {
    if (needAuthor("comment")) return;
    setComments((l) => [...l, { id: `c${Date.now().toString(36)}`, author, initials: initialsOf(author), date: new Date().toISOString(), text, parentId }]);
    host.changed();
  };

  const resolveComment = (id: string, done: boolean) => {
    setComments((l) => l.map((c) => (c.id === id ? { ...c, done } : c)));
    host.changed();
  };

  const deleteComment = async (id: string) => {
    if (!editor) return;
    const ok = await host.confirm("Xóa nhận xét này và các phản hồi của nó?", { title: "Xóa nhận xét", okLabel: "Xóa", danger: true });
    if (!ok) return;
    const ids = [id, ...commentsRef.current.filter((c) => c.parentId === id).map((c) => c.id)];
    removeCommentIds(editor, ids);
    setComments((l) => l.filter((c) => !ids.includes(c.id)));
    if (activeComment === id) setActiveComment(null);
    host.changed();
  };

  const gotoComment = (id: string) => {
    if (!editor) return;
    setActiveComment(id);
    const a = commentAnchor(editor.state.doc, id);
    if (a) {
      editor.chain().setTextSelection({ from: a.from, to: a.to }).run();
      const dom = editor.view.domAtPos(a.from).node as HTMLElement;
      (dom.nodeType === 1 ? dom : dom.parentElement)?.scrollIntoView({ block: "center", behavior: "smooth" });
    }
  };

  const rootComments = comments.filter((c) => !c.parentId);
  const navComment = (dir: 1 | -1) => {
    const list = rootComments.filter((c) => anchored.has(c.id));
    if (!list.length) return;
    const i = list.findIndex((c) => c.id === activeComment);
    const next = list[(i + dir + list.length) % list.length];
    setSide("review");
    setReviewTab("comments");
    gotoComment(next.id);
  };

  const gotoChange = (ch: ChangeItem) => {
    if (!editor) return;
    editor.chain().setTextSelection({ from: ch.from, to: ch.to }).run();
    const dom = editor.view.domAtPos(ch.from).node as HTMLElement;
    (dom.nodeType === 1 ? dom : dom.parentElement)?.scrollIntoView({ block: "center", behavior: "smooth" });
  };

  const navChange = (dir: 1 | -1) => {
    if (!editor || !changes.length) return;
    const pos = editor.state.selection.from;
    const next = dir === 1 ? changes.find((c) => c.from > pos) ?? changes[0] : [...changes].reverse().find((c) => c.to < pos) ?? changes[changes.length - 1];
    setSide("review");
    setReviewTab("changes");
    gotoChange(next);
  };

  /** Thay đổi trong vùng chọn (hoặc tại con trỏ). */
  const changesInSelection = (): ChangeItem[] => {
    if (!editor) return [];
    const { from, to } = editor.state.selection;
    return changes.filter((c) => c.from < Math.max(to, from + 1) && c.to > from);
  };

  const resolveSome = async (scope: "selection" | "all", action: "accept" | "reject") => {
    if (!editor) return;
    const items = scope === "all" ? listChanges(editor.state.doc) : changesInSelection();
    if (!items.length) {
      host.notify(scope === "all" ? "Không có thay đổi nào." : "Vùng chọn không có thay đổi được theo dõi.", "info");
      return;
    }
    if (scope === "all") {
      const ok = await host.confirm(`${action === "accept" ? "Chấp nhận" : "Từ chối"} tất cả ${items.length} thay đổi trong tài liệu?`, { title: action === "accept" ? "Chấp nhận tất cả" : "Từ chối tất cả" });
      if (!ok) return;
    }
    resolveChanges(editor, items, action);
  };

  /* ------------ Mục lục & trộn thư ------------ */
  const insertToc = () => {
    if (!editor || readOnly) return;
    editor.chain().focus().insertContent({ type: "toc", attrs: { entries: JSON.stringify(headingEntries(editor.state.doc)) } }).run();
  };
  const refreshTocs = () => {
    if (!editor) return;
    const n = updateAllTocs(editor);
    host.notify(n ? `Đã cập nhật ${n} mục lục.` : "Tài liệu chưa có mục lục. Dùng Tham chiếu → Mục lục để chèn.", "info");
  };
  /**
   * Đưa tiêu điểm về vùng soạn NGAY khi chèn từ menu/ruy-băng/hộp thoại: `chain().focus()` của TipTap hoãn tới khung
   * hình kế (requestAnimationFrame) khi vùng soạn không có tiêu điểm → phím gõ ngay sau khi chèn rơi vào nút ruy-băng
   * hoặc body và bị mất.
   */
  const focusNow = () => {
    if (editor && !editor.isDestroyed && !editor.view.hasFocus()) editor.view.focus();
  };
  const insertMergeField = (name: string) => {
    if (!editor || readOnly) return;
    focusNow();
    editor.chain().focus().insertContent({ type: "mergeField", attrs: { name } }).run();
  };

  /** Chèn trường mới (Chèn → Trường): ô trường mang mã; khi lưu thành trường phức có kết quả đã tính, w:dirty. */
  const insertField = (type: InsertFieldType, name = "") => {
    if (!editor || readOnly) return;
    const code = insertFieldCode(type, name);
    let seq: Record<string, number> | undefined;
    if (type === "SEQ") {
      // Số thứ tự = số trường SEQ cùng dãy đứng trước con trỏ (trường mới và trường của tệp gốc) + 1.
      const at = editor.state.selection.from;
      const id = name.trim().toLowerCase();
      let n = 0;
      editor.state.doc.descendants((nd, pos) => {
        if (pos >= at) return false;
        if (nd.type.name !== "noteRef") return true;
        const k = String(nd.attrs.key);
        const c = k.startsWith("new:f:") ? String(nd.attrs.src ?? "") : k.startsWith("op:") ? (objInfoRef.current?.[k]?.code ?? "") : "";
        // Tên dãy đã kiểm (chỉ chữ, số, gạch dưới) — so khớp theo từ đầu tiên sau SEQ.
        if (/^\s*SEQ\s/i.test(c) && c.trim().split(/\s+/)[1]?.toLowerCase() === id) n++;
        return true;
      });
      seq = { [name.trim()]: n };
    }
    const label = computeFieldResult(code, { page: pages.current, pages: pages.count, seq }) ?? code;
    const key = newObjectKey("f");
    focusNow();
    editor.chain().focus().insertContent({ type: "noteRef", attrs: { key, label, src: code } }).run();
  };

  /** Chèn công thức mới (Chèn → Công thức): đứng riêng trong đoạn → công thức dạng khối khi lưu. */
  const insertEquation = (latex: string) => {
    if (!editor || readOnly || !latex.trim()) return;
    const key = newObjectKey("eq");
    focusNow();
    editor.chain().focus().insertContent({ type: "noteRef", attrs: { key, label: latex.trim(), src: latex.trim() } }).run();
  };

  /* ------------ Chính tả: menu gợi ý ------------ */
  const openSpellMenu = (target: HTMLElement, x: number, y: number) => {
    if (!editor) return false;
    const el = target.closest(".dx-spell") as HTMLElement | null;
    if (!el) return false;
    const word = el.getAttribute("data-spell") ?? el.textContent ?? "";
    let from: number;
    try {
      from = editor.view.posAtDOM(el, 0);
    } catch {
      return false;
    }
    const to = from + (el.textContent ?? "").length;
    if (editor.state.doc.textBetween(from, to) !== word) return false;
    setSpellMenu({ x, y, from, to, word, suggestions: suggest(word) });
    return true;
  };
  const acceptSuggestion = (sug: string) => {
    if (!editor || !spellMenu) return;
    // Kiểm tra lại vị trí trước khi thay (tài liệu có thể đã đổi).
    if (editor.state.doc.textBetween(spellMenu.from, spellMenu.to) === spellMenu.word) editor.view.dispatch(editor.state.tr.insertText(sug, spellMenu.from, spellMenu.to));
    setSpellMenu(null);
  };
  const ignoreWord = (permanent: boolean) => {
    if (!editor || !spellMenu) return;
    const key = spellMenu.word.normalize("NFC").toLocaleLowerCase("vi");
    if (permanent) addToDictionary(spellMenu.word);
    const st = spellKey.getState(editor.state);
    setSpell(editor, { ignore: new Set([...(st?.ignore ?? []), key]) });
    setSpellMenu(null);
  };
  const nextSpelling = () => {
    if (!editor) return;
    if (!spellOn) setSpellOn(true);
    const decos = spellKey.getState(editor.state)?.decos.find() ?? [];
    if (!decos.length) {
      host.notify("Không phát hiện lỗi chính tả.", "success");
      return;
    }
    const pos = editor.state.selection.to;
    const d = decos.find((x) => x.from >= pos) ?? decos[0];
    editor.chain().focus().setTextSelection({ from: d.from, to: d.to }).run();
    const dom = editor.view.domAtPos(d.from).node as HTMLElement;
    const el = (dom.nodeType === 1 ? dom : dom.parentElement)?.closest?.(".dx-spell") as HTMLElement | null;
    if (el) {
      el.scrollIntoView({ block: "center" });
      const r = el.getBoundingClientRect();
      openSpellMenu(el, r.left, r.bottom + 4);
    }
  };

  /* ------------ Trợ lý AI ------------ */
  useEffect(() => {
    let alive = true;
    host.ai
      ?.status()
      .then((s) => alive && setAiStatus(s))
      .catch(() => alive && setAiStatus({ enabled: false, local: false, reason: "Không kiểm tra được trạng thái Trợ lý AI." }));
    return () => {
      alive = false;
    };
  }, [host.ai, side]);

  useEffect(() => {
    if (!editor) return;
    const onTr = ({ transaction }: { transaction: import("@tiptap/pm/state").Transaction }) => {
      const r = aiRange.current;
      if (!r || !transaction.docChanged) return;
      // Bất kỳ bước nào chạm vào vùng — kể cả thêm/bỏ định dạng — làm đề xuất trở nên cũ.
      const { touched, from, to } = rangeTouched(transaction, r.from, r.to);
      aiRange.current = { ...r, from, to, dirty: r.dirty || touched || to < from };
    };
    editor.on("transaction", onTr);
    return () => {
      editor.off("transaction", onTr);
    };
  }, [editor]);

  /* ------------ AI hàng loạt (AG-07): mỗi đoạn trong vùng chọn (hoặc cả tài liệu) là một mục ------------ */
  const [batch, setBatch] = useState<null | { scope: string; items: { id: string; label: string; text: string; from: number; to: number }[] }>(null);
  // Vị trí hiện tại của từng đoạn trong lượt: ánh xạ qua MỌI giao dịch trong lúc chờ AI (sửa đoạn phía trên
  // không làm hỏng các đoạn phía dưới); đoạn bị chạm vào thì đánh dấu cũ.
  const batchPos = useRef(new Map<string, { from: number; to: number; dirty: boolean }>());
  useEffect(() => {
    if (!editor) return;
    const onTr = ({ transaction }: { transaction: import("@tiptap/pm/state").Transaction }) => {
      if (!transaction.docChanged || !batchPos.current.size) return;
      for (const [id, r] of batchPos.current) {
        const { touched, from, to } = rangeTouched(transaction, r.from, r.to);
        batchPos.current.set(id, { from, to, dirty: r.dirty || touched || to < from });
      }
    };
    editor.on("transaction", onTr);
    return () => {
      editor.off("transaction", onTr);
    };
  }, [editor]);
  const openAiBatch = () => {
    if (!editor || !host.ai) return;
    const { from, to } = editor.state.selection;
    const whole = from === to;
    const items: { id: string; label: string; text: string; from: number; to: number }[] = [];
    let k = 0;
    let tracked = 0;
    editor.state.doc.descendants((n, pos) => {
      if (!n.isTextblock) return true;
      k++;
      const a = pos + 1;
      const b = pos + n.nodeSize - 1;
      if (!whole && (b < from || a > to)) return false;
      // Đoạn có chữ đang "xóa theo dõi" (track changes): không gửi (chữ đã xóa không được rời máy) và không sửa
      // (diff trên đoạn lẫn dấu xóa làm hỏng bản ghi thay đổi) — người dùng Chấp nhận/Từ chối trước.
      let hasDel = false;
      n.descendants((c) => {
        if (c.marks.some((m) => m.type.name === "deletion")) hasDel = true;
        return !hasDel;
      });
      if (hasDel) {
        tracked++;
        return false;
      }
      const text = editor.state.doc.textBetween(a, b, "\n\n", " ");
      if (text.trim()) items.push({ id: `p${a}`, label: `Đoạn ${k}`, text, from: a, to: b });
      return false;
    });
    if (tracked) host.notify(`${tracked} đoạn có thay đổi đang theo dõi (chữ đã xóa) không được gửi — hãy Chấp nhận hoặc Từ chối thay đổi trước.`, "info");
    if (!items.length) {
      if (!tracked) host.notify("Không có đoạn chữ nào để gửi.", "info");
      return;
    }
    batchPos.current = new Map(items.map((it) => [it.id, { from: it.from, to: it.to, dirty: false }]));
    setBatch({ scope: whole ? `Toàn bộ tài liệu · ${items.length} đoạn` : `Vùng chọn · ${items.length} đoạn`, items });
    setSide("ai-batch");
  };
  const applyAiBatch = (accepted: { id: string; text: string }[]) => {
    if (!editor || !batch) return { skipped: accepted.length };
    const byId = new Map(batch.items.map((it) => [it.id, it]));
    // Áp từ cuối lên đầu trong MỘT transaction → một bước hoàn tác; đoạn đã đổi trong lúc chờ bị bỏ qua.
    // Dùng vị trí đã ánh xạ qua các sửa đổi trong lúc chờ (không phải vị trí lúc mở bảng).
    const list = accepted
      .map((a) => ({ a, it: byId.get(a.id), at: batchPos.current.get(a.id) }))
      .filter((x) => x.it && x.at)
      .sort((x, y) => y.at!.from - x.at!.from);
    let tr = editor.state.tr;
    let skipped = accepted.length - list.length;
    for (const { a, it, at } of list) {
      if (at!.dirty || at!.to > tr.doc.content.size || tr.doc.textBetween(at!.from, at!.to, "\n\n", " ") !== it!.text) {
        skipped++;
        continue;
      }
      tr = applyTextDiff(tr, at!.from, at!.to, a.text);
    }
    if (tr.docChanged) editor.view.dispatch(tr);
    if (!skipped) host.notify(`Đã áp dụng ${list.length} đoạn. Nhấn Hoàn tác (Ctrl+Z) để khôi phục cả lượt.`, "success");
    return { skipped };
  };

  const openAi = () => {
    if (!editor || !host.ai) return;
    let { from, to } = editor.state.selection;
    if (from === to) {
      const $p = editor.state.doc.resolve(from);
      from = $p.start();
      to = $p.end();
    }
    const original = editor.state.doc.textBetween(from, to, "\n\n", " ");
    if (!original.trim()) {
      host.notify("Hãy chọn đoạn chữ cần Trợ lý AI xử lý.", "info");
      return;
    }
    let para = 0;
    let heading = "";
    editor.state.doc.descendants((n, pos) => {
      if (pos > from) return false;
      if (n.type.name === "heading") heading = n.textContent;
      if (n.isTextblock) para++;
      return n.isBlock && !n.isTextblock;
    });
    const words = original.trim().split(/\s+/).length;
    aiRange.current = { from, to, original, dirty: false };
    setAiTarget({ from, to, original, scope: `Đoạn ${Math.max(1, para)} · ${words} từ`, context: heading || undefined });
    setSide("ai");
  };

  const applyAi = (text: string) => {
    const r = aiRange.current;
    if (!editor || !r || r.dirty || editor.state.doc.textBetween(r.from, r.to, "\n\n", " ") !== r.original) {
      host.notify("Đoạn chữ đã thay đổi trong lúc chờ đề xuất — hãy gửi lại.", "warning");
      return;
    }
    // So khớp theo từ: chỉ sửa phần khác, giữ định dạng/ảnh/liên kết của phần không đổi (một bước hoàn tác).
    const tr = applyTextDiff(editor.state.tr, r.from, r.to, text);
    if (tr.docChanged) editor.view.dispatch(tr);
    aiRange.current = null;
    setAiTarget(null);
    setSide(null);
    host.notify("Đã áp dụng đề xuất. Nhấn Hoàn tác (Ctrl+Z) để khôi phục.", "success");
  };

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
  /** Bản để xuất PDF/HTML/MD: khi ẩn đánh dấu thì coi như đã chấp nhận thay đổi. */
  const exportHtml = useCallback(() => {
    // Vùng nhận xét (span.dx-cmt) không có kiểu trong bản in nên để nguyên.
    // Mã khối nguồn chỉ dùng khi lưu DOCX; không đưa vào HTML/MD/PDF xuất ra.
    const html = contentHtml().replace(/\sdata-tk-(?:id|table)="[^"]*"/g, "");
    const final = editor ? !!trackKey.getState(editor.state)?.final : false;
    return final ? resolveRevisions(html, "accept") : html;
  }, [contentHtml, editor]);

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
      `<!doctype html>\n<html lang="vi"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><title>${escapeHtml(title)}</title><style>body{max-width:${pageDims(setupRef.current).w}px;margin:24px auto;padding:0 24px}${DOC_TYPO}</style></head><body class="dx-doc">\n${resolveVectorHtml(exportHtml())}\n</body></html>\n`,
    [exportHtml],
  );

  const saveWarnings = useCallback(() => {
    const list = warnings.filter((w) => w !== "formattingSimplified" || !!doc.bytes).map((w) => WARNING_TEXT[w]).filter(Boolean);
    return list.length ? [...list, SAVE_HINT] : [];
  }, [warnings, doc.bytes]);

  /** PDF/In: ô công thức → MathML (KaTeX) thay cho chữ thuần của ô. */
  const mathForPrint = useCallback(
    (html: string): string => {
      if (!editor) return html;
      const info = objInfoRef.current ?? {};
      const map = new Map<string, string>();
      editor.state.doc.descendants((n) => {
        if (n.type.name !== "noteRef") return true;
        const k = String(n.attrs.key);
        const i = info[k];
        const l = (n.attrs.latex as string | null) ?? (k.startsWith("new:eq:") ? (n.attrs.src as string | null) : null) ?? (i?.kind === "equation" && !i.lossy ? i.code : null);
        if (l) map.set(k, l);
        return true;
      });
      return equationsForPrint(html, map, katexMathMl);
    },
    [editor],
  );

  /** Ô trường/công thức đã sửa còn trong tài liệu (theo số lần sửa trên ô — hoàn tác đưa về bản sửa trước/bản gốc). */
  const liveObjEdits = useCallback((): OpaqueEdits => {
    const out: OpaqueEdits = {};
    editor?.state.doc.descendants((n) => {
      if (n.type.name !== "noteRef" || !n.attrs.edit) return true;
      const key = String(n.attrs.key);
      const e = objEditsRef.current[key]?.[Number(n.attrs.edit) - 1];
      if (e) out[key] = e.kind === "equation" && e.omml ? { omml: e.omml } : { field: { code: e.code, result: e.result } };
      return true;
    });
    return out;
  }, [editor]);

  /** Mở hộp sửa ô trường/công thức (bấm đúp vào ô). */
  const openObjEditor = (el: HTMLElement) => {
    if (!editor || readOnly) return;
    const key = el.getAttribute("data-tk-opaque") ?? "";
    let pos = -1;
    try {
      const p = editor.view.posAtDOM(el, 0);
      for (const c of [p, p - 1]) if (c >= 0 && editor.state.doc.nodeAt(c)?.attrs.key === key) pos = c;
    } catch {
      /* tìm theo khóa bên dưới */
    }
    if (pos < 0)
      editor.state.doc.descendants((n, p) => {
        if (pos < 0 && n.type.name === "noteRef" && n.attrs.key === key) pos = p;
        return pos < 0;
      });
    const node = pos >= 0 ? editor.state.doc.nodeAt(pos) : null;
    // Trường/công thức chèn trong TAKI: mã nằm ngay trên nút.
    if (node && key.startsWith("new:")) {
      const isEq = key.startsWith("new:eq:");
      setObjEditing({ key, pos, label: String(node.attrs.label), info: { kind: isEq ? "equation" : "field", code: String(node.attrs.src ?? "") } });
      return;
    }
    const base = objInfoRef.current?.[key];
    if (!node || !base) {
      host.notify("Ô này không sửa được trong TAKI (không tìm thấy mã gốc của trường/công thức).", "warning");
      return;
    }
    if (base.readOnly) {
      host.notify(base.readOnly, "warning");
      return;
    }
    const prev = objEditsRef.current[key]?.[Number(node.attrs.edit ?? 0) - 1];
    setObjEditing({ key, pos, label: String(node.attrs.label), info: prev ? { ...base, code: prev.code, lossy: false } : base });
  };

  const applyObjEdit = (e: ObjEdit) => {
    const cur = objEditing;
    setObjEditing(null);
    if (!editor || !cur) return;
    const node = editor.state.doc.nodeAt(cur.pos);
    if (!node || node.attrs.key !== cur.key) return;
    // Mã không đổi → không ghi bản sửa, không đánh dấu tài liệu đã đổi.
    if (e.code.trim() === cur.info.code.trim()) return;
    if (cur.key.startsWith("new:")) {
      // Qua giao dịch → hoàn tác được; onUpdate gọi host.changed().
      editor
        .chain()
        .command(({ tr }) => {
          tr.setNodeMarkup(cur.pos, undefined, { ...node.attrs, src: e.code.trim(), label: e.kind === "equation" ? e.code.trim() : (e.result ?? String(node.attrs.label)) });
          return true;
        })
        .run();
      return;
    }
    const list = (objEditsRef.current[cur.key] ??= []);
    list.push(e);
    const label = e.kind === "equation" ? e.code : (e.result ?? String(node.attrs.label));
    editor
      .chain()
      .command(({ tr }) => {
        tr.setNodeMarkup(cur.pos, undefined, { ...node.attrs, label, edit: String(list.length), latex: e.kind === "equation" ? e.code : null });
        return true;
      })
      .run();
  };

  useImperativeHandle(
    ref,
    (): EditorHandle => ({
      async serialize() {
        const s = setupRef.current;
        const snap = snapshotRef.current ?? undefined;
        return exportDocx(contentHtml(), {
          title: doc.displayName.replace(/\.docx$/i, ""),
          pageSize: s.pageSize,
          landscape: s.landscape,
          margins: s.margins,
          comments: commentsRef.current,
          source: snap ? source : undefined,
          snapshot: snap,
          headerFooter: hfRef.current,
          ...(snap && Object.keys(noteEditsRef.current).length ? { footnoteEdits: noteEditsRef.current } : {}),
          ...(snap ? { opaqueEdits: liveObjEdits() } : {}),
        });
      },
      async exportAs(format): Promise<ExportPayload> {
        const title = doc.displayName.replace(/\.[^.]+$/, "");
        // Ảnh EMF/WMF đang chuyển trong worker: chờ (tối đa hạn chót của lô) để bản xuất có SVG.
        if (format === "pdf" || format === "html") await whenVectorsIdle();
        if (format === "pdf") {
          warnMissingFonts();
          const s = setupRef.current;
          const m = hfRef.current;
          // DOC-05: mỗi section dựng riêng (khổ/hướng trang, đầu/chân trang, đánh số của nó). Tài liệu một section,
          // không đầu/chân trang → một section duy nhất, kết quả như trước.
          const sections = buildPdfSections({
            html: resolveVectorHtml(mathForPrint(contentHtml())),
            model: resolveVectorModel(m),
            prefix: source?.prefix,
            setup: s,
            setupChanged: JSON.stringify(s) !== JSON.stringify(initialSetup),
            initialSetup,
            print: resolveVectorPrint(printWithEdits(printRaw, noteEditsRef.current)),
            title,
            css: DOC_TYPO,
            final: editor ? !!trackKey.getState(editor.state)?.final : false,
          });
          // Ảnh/bảng trong đầu/chân trang được in đầy đủ; chỉ cảnh báo khi phần đó không dựng được (ảnh EMF/WMF, quá lớn…).
          if (m.sections.some((x) => x.parts.some((p) => !p.editable && (p.reason === "image" || p.reason === "table" || p.reason === "shape") && (!p.printHtml || p.printIncomplete))))
            host.notify("Một số đầu/chân trang có hình không hiển thị được (ví dụ ảnh EMF/WMF): bản PDF/in chỉ in phần chữ của chúng (tệp DOCX vẫn giữ nguyên).", "warning");
          // Nội dung đã nằm trong từng section — không gửi thêm bản HTML cả tài liệu (đỡ gấp đôi dữ liệu).
          return { pdfOptions: { pageSize: s.pageSize, landscape: s.landscape, sections, evenAndOdd: m.evenAndOdd } };
        }
        if (format === "html") return { bytes: new TextEncoder().encode(standaloneHtml(title)) };
        if (format === "md") return { bytes: new TextEncoder().encode(htmlToMarkdown(resolveRevisions(exportHtml(), "accept"))) };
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
    [editor, contentHtml, exportHtml, doc.displayName, pageCss, standaloneHtml, saveWarnings, warnMissingFonts, zoomBy, readOnly, source, initialSetup, host, printRaw],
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
            ["references", "Tham chiếu"],
            ["review", "Xem lại"],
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
                      active={editor.isActive({ textAlign: a }) || (a === "left" && editor.isActive({ textAlign: "start" }))}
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
            <Group label="Trợ lý">
              <BigBtn
                icon="ai"
                label="Trợ lý AI"
                disabled={disabled || !host.ai || aiStatus?.enabled === false || !!orgOff("AG-05")}
                title={orgOff("AG-05") ?? (!host.ai || aiStatus?.enabled === false ? aiStatus?.reason || "Bật Trợ lý AI trong Cài đặt" : "Đề xuất viết lại cho đoạn đang chọn — bạn duyệt trước khi áp dụng")}
                className={side === "ai" ? "is-active" : ""}
                onClick={openAi}
              />
              <BigBtn
                icon="ai"
                label="AI hàng loạt"
                disabled={disabled || !host.ai || aiStatus?.enabled === false || !!orgOff("AG-07")}
                title={orgOff("AG-07") ?? (!host.ai || aiStatus?.enabled === false ? aiStatus?.reason || "Bật Trợ lý AI trong Cài đặt" : "Chạy một lệnh AI cho từng đoạn trong vùng chọn (hoặc cả tài liệu) — duyệt từng đoạn trước khi áp dụng")}
                className={side === "ai-batch" ? "is-active" : ""}
                onClick={openAiBatch}
              />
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
              <BigBtn icon="headerFooter" label="Đầu trang/Chân trang" disabled={!!orgOff("DOC-05")} title={orgOff("DOC-05") ?? "Sửa đầu trang, chân trang (bấm đúp vào vùng đầu/chân trang cũng mở)"} onClick={() => setModal("header")} />
              <BigBtn icon="pageNumber" label="Số trang" disabled={disabled || !!orgOff("DOC-05")} title={orgOff("DOC-05") ?? "Thêm số trang vào chân trang"} onClick={() => setModal("footer")} />
            </Group>
            <Group label="Liên kết">
              <BigBtn icon="link" label="Liên kết" disabled={disabled} onClick={() => setModal("link")} />
              {editor.isActive("link") && <TBtn icon="trash" label="Bỏ liên kết" disabled={disabled} onClick={() => editor.chain().focus().extendMarkRange("link").unsetDocLink().run()} />}
            </Group>
            <Group label="Trường & công thức">
              <Dropdown
                label="Trường"
                disabled={disabled}
                width={260}
                button={
                  <>
                    <DxIcon name="field" />
                    <span className="dx-dd-label">Trường</span>
                  </>
                }
              >
                {(close) =>
                  (
                    [
                      ["DATE", "Ngày hiện tại (DATE)"],
                      ["TIME", "Giờ hiện tại (TIME)"],
                      ["PAGE", "Số trang (PAGE)"],
                      ["NUMPAGES", "Tổng số trang (NUMPAGES)"],
                      ["MERGEFIELD", "Trường trộn thư (MERGEFIELD)…"],
                      ["SEQ", "Đánh số tự động (SEQ)…"],
                    ] as [InsertFieldType, string][]
                  ).map(([t, text]) => (
                    <MenuItem
                      key={t}
                      onSelect={() => {
                        close();
                        if (t === "MERGEFIELD" || t === "SEQ") setFieldAsk(t);
                        else insertField(t);
                      }}
                    >
                      {text}
                    </MenuItem>
                  ))
                }
              </Dropdown>
              <BigBtn icon="equation" label="Công thức" disabled={disabled} title="Chèn công thức (LaTeX → công thức Word); đứng riêng một đoạn thì thành công thức dạng khối" onClick={() => setEqInsert(true)} />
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

        {tab === "references" && (
          <>
            <Group label="Mục lục">
              <BigBtn icon="toc" label="Mục lục" disabled={disabled || !!orgOff("DOC-08")} title={orgOff("DOC-08") ?? "Chèn mục lục từ các đề mục 1–3"} onClick={insertToc} />
              <BigBtn icon="redo" label="Cập nhật mục lục" disabled={disabled || !!orgOff("DOC-08")} title={orgOff("DOC-08")} onClick={refreshTocs} />
            </Group>
            <Group label="Trộn thư">
              <BigBtn icon="mail" label={mergeData ? "Đổi nguồn…" : "Chọn nguồn…"} disabled={disabled || !!orgOff("DOC-08")} title={orgOff("DOC-08") ?? "CSV, XLSX hoặc hồ sơ doanh nghiệp"} onClick={() => setModal("mergeSource")} />
              <Dropdown
                label="Chèn trường trộn"
                disabled={disabled || !mergeData}
                width={240}
                button={
                  <>
                    <DxIcon name="field" />
                    <span className="dx-dd-label">Chèn trường</span>
                  </>
                }
              >
                {(close) =>
                  (mergeData?.header ?? []).map((h) => (
                    <MenuItem
                      key={h}
                      onSelect={() => {
                        insertMergeField(h);
                        close();
                      }}
                    >
                      «{h}»
                    </MenuItem>
                  ))
                }
              </Dropdown>
              <BigBtn icon="mail" label="Xem trước & tạo" disabled={!mergeData} onClick={() => setModal("merge")} />
            </Group>
          </>
        )}

        {tab === "review" && (
          <>
            <Group label="Chính tả">
              <BigBtn icon="spell" label="Kiểm tra chính tả" disabled={!!orgOff("VN-08")} title={orgOff("VN-08") ?? "Tìm lỗi chính tả tiếng Việt kế tiếp"} onClick={nextSpelling} />
              <TBtn icon="spell" label={spellOn ? "Tắt gạch chân chính tả" : "Bật gạch chân chính tả"} active={spellOn} disabled={!!orgOff("VN-08")} title={orgOff("VN-08")} onClick={() => setSpellOn((v) => !v)} />
            </Group>
            <Group label="Nhận xét">
              <BigBtn icon="comment" label="Nhận xét mới" disabled={disabled} onClick={startComment} />
              <div className="dx-stack">
                <TBtn icon="prev" label="Nhận xét trước" disabled={!rootComments.length} onClick={() => navComment(-1)} />
                <TBtn icon="next" label="Nhận xét sau" disabled={!rootComments.length} onClick={() => navComment(1)} />
              </div>
              <Dropdown
                label="Giải quyết"
                disabled={disabled || !rootComments.length}
                button={
                  <>
                    <DxIcon name="accept" />
                    <span className="dx-dd-label">Giải quyết</span>
                  </>
                }
              >
                {(close) => (
                  <>
                    <MenuItem
                      onSelect={() => {
                        if (activeComment) resolveComment(activeComment, true);
                        close();
                      }}
                    >
                      Giải quyết nhận xét đang chọn
                    </MenuItem>
                    <MenuItem
                      onSelect={() => {
                        setComments((l) => l.map((c) => ({ ...c, done: true })));
                        host.changed();
                        close();
                      }}
                    >
                      Giải quyết tất cả
                    </MenuItem>
                  </>
                )}
              </Dropdown>
            </Group>
            <Group label="Theo dõi">
              <BigBtn
                icon="track"
                label="Theo dõi thay đổi"
                disabled={disabled}
                className={`dx-track-btn ${tracking ? "is-active" : ""}`}
                aria-pressed={tracking}
                onClick={toggleTracking}
              />
              <Dropdown
                label="Hiển thị đánh dấu"
                button={
                  <>
                    <DxIcon name="markup" />
                    <span className="dx-dd-label">{showMarkup ? "Mọi đánh dấu" : "Bản cuối"}</span>
                  </>
                }
              >
                {(close) => (
                  <>
                    <MenuItem active={showMarkup} onSelect={() => (setShowMarkup(true), close())}>
                      Mọi đánh dấu
                    </MenuItem>
                    <MenuItem active={!showMarkup} onSelect={() => (setShowMarkup(false), close())}>
                      Bản cuối (ẩn đánh dấu)
                    </MenuItem>
                  </>
                )}
              </Dropdown>
            </Group>
            <Group label="Thay đổi">
              <Dropdown
                label="Chấp nhận"
                disabled={disabled || !changes.length}
                button={
                  <>
                    <DxIcon name="accept" />
                    <span className="dx-dd-label">Chấp nhận</span>
                  </>
                }
              >
                {(close) => (
                  <>
                    <MenuItem onSelect={() => (void resolveSome("selection", "accept"), close())}>Chấp nhận thay đổi đang chọn</MenuItem>
                    <MenuItem onSelect={() => (void resolveSome("all", "accept"), close())}>Chấp nhận tất cả…</MenuItem>
                  </>
                )}
              </Dropdown>
              <Dropdown
                label="Từ chối"
                disabled={disabled || !changes.length}
                button={
                  <>
                    <DxIcon name="reject" />
                    <span className="dx-dd-label">Từ chối</span>
                  </>
                }
              >
                {(close) => (
                  <>
                    <MenuItem onSelect={() => (void resolveSome("selection", "reject"), close())}>Từ chối thay đổi đang chọn</MenuItem>
                    <MenuItem onSelect={() => (void resolveSome("all", "reject"), close())}>Từ chối tất cả…</MenuItem>
                  </>
                )}
              </Dropdown>
              <div className="dx-stack">
                <TBtn icon="prev" label="Thay đổi trước" disabled={!changes.length} onClick={() => navChange(-1)} />
                <TBtn icon="next" label="Thay đổi sau" disabled={!changes.length} onClick={() => navChange(1)} />
              </div>
            </Group>
            <Group label="So sánh">
              <BigBtn icon="compare" label="So sánh…" disabled={!!orgOff("DOC-07")} title={orgOff("DOC-07") ?? "So sánh với một DOCX khác — tạo tài liệu kết quả mới"} onClick={() => setModal("compare")} />
              <BigBtn icon="comment" label={side === "review" ? "Ẩn bảng xem lại" : "Bảng xem lại"} className={side === "review" ? "is-active" : ""} onClick={() => setSide((v) => (v === "review" ? null : "review"))} />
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
        <div
          className="tk-canvas dx-canvas"
          ref={canvasRef}
          onScroll={() => {
            measurePages();
            if (spellMenu) setSpellMenu(null);
          }}
          onContextMenu={(e) => {
            if (openSpellMenu(e.target as HTMLElement, e.clientX, e.clientY)) e.preventDefault();
          }}
          onDoubleClick={(e) => {
            const f = (e.target as HTMLElement).closest?.(".dx-field") as HTMLElement | null;
            if (f && !f.closest(".dx-hf-band,.dx-hf-mini")) {
              e.preventDefault();
              openObjEditor(f);
            }
          }}
          onClick={(e) => {
            const ref = (e.target as HTMLElement).closest?.(".dx-noteref") as HTMLElement | null;
            const k = ref?.getAttribute("data-tk-opaque") ?? "";
            if (k.startsWith("fn:")) revealNote(pageRef.current, k.slice(3));
            const el = (e.target as HTMLElement).closest?.(".dx-cmt") as HTMLElement | null;
            if (el && editor) {
              const ids = (el.getAttribute("data-comment-ids") ?? "").split(",").filter(Boolean);
              if (ids.length) {
                setActiveComment(ids[0]);
                setSide("review");
                setReviewTab("comments");
              }
            }
          }}
        >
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
                  minHeight: (layout?.pages ?? 1) * dims.h,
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
                <div className="dx-hf-slot is-header" style={{ top: 0, left: dims.ml, right: dims.mr, height: dims.mt, ...anchorVars(dims, 0) }}>
                  <HfBand part={partForPage(hf, "header", 1)} kind="header" page={1} total={pages.count} onOpen={() => setModal("header")} />
                </div>
                <EditorContent editor={editor} />
                <div ref={measureRef} className="dx-fnarea dx-fnmeasure" style={{ width: dims.w - dims.ml - dims.mr }} aria-hidden="true" />
                {layout && (
                  <FootnoteAreas
                    notes={layout.notes}
                    dims={dims}
                    print={print}
                    noteEdits={noteEdits}
                    readOnly={readOnly}
                    onJump={(id) => revealRef(editor, id)}
                    onEdit={(id) => setNoteEditing({ id, label: layout.notes.flatMap((n) => n.items).find((x) => x.id === id)?.label ?? id })}
                  />
                )}
                {Array.from({ length: pages.count - 1 }, (_, i) => (
                  <div key={i} className="dx-pageline" style={{ top: (i + 1) * dims.h }} aria-hidden="true">
                    <span>Trang {i + 2}</span>
                    {/* Chân trang của trang trước và đầu trang của trang sau (xem trước, mờ). */}
                    <div className="dx-hf-mini is-footer" style={{ left: dims.ml, right: dims.mr }} dangerouslySetInnerHTML={{ __html: partHtml(partForPage(hf, "footer", i + 1), { fields: "values", page: i + 1, total: pages.count }) }} />
                    <div className="dx-hf-mini is-header" style={{ left: dims.ml, right: dims.mr }} dangerouslySetInnerHTML={{ __html: partHtml(partForPage(hf, "header", i + 2), { fields: "values", page: i + 2, total: pages.count }) }} />
                  </div>
                ))}
                <div className="dx-hf-slot is-footer" style={{ bottom: 0, left: dims.ml, right: dims.mr, height: dims.mb, ...anchorVars(dims, dims.h - dims.mb) }}>
                  <HfBand part={partForPage(hf, "footer", pages.count)} kind="footer" page={pages.count} total={pages.count} onOpen={() => setModal("footer")} />
                </div>
              </div>
            </div>
          </div>
        </div>
        {side === "review" && (
          <ReviewPanel
            tab={reviewTab}
            setTab={setReviewTab}
            comments={comments}
            anchored={anchored}
            changes={changes}
            activeComment={activeComment}
            readOnly={readOnly}
            onSelectComment={gotoComment}
            onReply={replyComment}
            onResolve={resolveComment}
            onDelete={(id) => void deleteComment(id)}
            onSelectChange={gotoChange}
            onResolveChange={(c, a) => resolveChanges(editor, [c], a)}
            onClose={() => setSide(null)}
          />
        )}
        {side === "ai-batch" && batch && host.ai && (
          <aside className="dx-aiside" aria-label="AI hàng loạt">
            <AiBatchPanel
              ai={host.ai}
              kind="prose"
              scopeLabel={batch.scope}
              items={batch.items}
              onApply={applyAiBatch}
              onClose={() => {
                setBatch(null);
                batchPos.current.clear();
                setSide(null);
              }}
            />
          </aside>
        )}
        {side === "ai" && aiTarget && host.ai && (
          <aside className="dx-aiside" aria-label="Trợ lý AI">
            <AiPanel
              ai={host.ai}
              kind="prose"
              scopeLabel={aiTarget.scope}
              context={aiTarget.context}
              original={aiTarget.original}
              isStale={() => {
                const r = aiRange.current;
                return !r || r.dirty || editor.state.doc.textBetween(r.from, r.to, "\n\n", " ") !== r.original;
              }}
              onApply={applyAi}
              onClose={() => {
                aiRange.current = null;
                setAiTarget(null);
                setSide(null);
              }}
            />
          </aside>
        )}
      </div>

      {spellMenu && (
        <div className="dx-spellmenu" role="menu" aria-label={`Gợi ý cho “${spellMenu.word}”`} style={{ left: Math.min(spellMenu.x, window.innerWidth - 240), top: Math.min(spellMenu.y, window.innerHeight - 220) }} onMouseLeave={() => setSpellMenu(null)}>
          <div className="dx-spellmenu-head">“{spellMenu.word}” có thể sai chính tả</div>
          {spellMenu.suggestions.length ? (
            spellMenu.suggestions.map((sg) => (
              <button key={sg} type="button" role="menuitem" className="dx-spellmenu-sug" disabled={readOnly} onClick={() => acceptSuggestion(sg)}>
                {sg}
              </button>
            ))
          ) : (
            <div className="dx-spellmenu-none">Không có gợi ý</div>
          )}
          <div className="dx-spellmenu-sep" />
          <button type="button" role="menuitem" onClick={() => ignoreWord(false)}>
            Bỏ qua
          </button>
          <button type="button" role="menuitem" onClick={() => ignoreWord(true)}>
            Thêm vào từ điển
          </button>
          <button type="button" role="menuitem" onClick={() => setSpellMenu(null)}>
            Đóng
          </button>
        </div>
      )}

      {modal === "author" && (
        <AuthorModal
          initial={author}
          onClose={() => (setModal(null), setPendingAuthorAction(null))}
          onSave={(name) => {
            try {
              localStorage.setItem("taki.author", name);
            } catch {
              /* vẫn dùng trong phiên */
            }
            setAuthor(name);
            setModal(null);
            const next = pendingAuthorAction;
            setPendingAuthorAction(null);
            if (next === "track") {
              setTracking(true);
              host.notify("Đã bật Theo dõi thay đổi.", "info");
            } else if (next === "comment") setTimeout(startComment, 0);
          }}
        />
      )}
      {modal === "comment" && commentDraft && (
        <Modal
          title="Nhận xét mới"
          onClose={() => setModal(null)}
          footer={
            <>
              <Button onClick={() => setModal(null)}>Hủy</Button>
              <Button
                variant="primary"
                disabled={!commentDraft.text.trim()}
                onClick={() => {
                  commitComment(commentDraft);
                  setModal(null);
                }}
              >
                Thêm nhận xét
              </Button>
            </>
          }
        >
          <p className="dx-mm-sub">“{editor.state.doc.textBetween(commentDraft.from, commentDraft.to, " ").slice(0, 120)}”</p>
          <Field label={`Nhận xét của ${author}`}>
            <textarea className="tk-input dx-textarea" rows={4} autoFocus value={commentDraft.text} onChange={(e) => setCommentDraft({ ...commentDraft, text: e.target.value })} />
          </Field>
        </Modal>
      )}
      {modal === "compare" && (
        <CompareDialog currentHtml={contentHtml()} currentName={doc.displayName} setup={{ pageSize: setup.pageSize, landscape: setup.landscape, margins: setup.margins }} host={host} onClose={() => setModal(null)} />
      )}
      {modal === "mergeSource" && (
        <MergeSourceDialog
          onClose={() => setModal(null)}
          onLoaded={(d) => {
            setMergeData(d);
            setModal(null);
            host.notify(`Đã nạp ${d.records.length} bản ghi từ ${d.name}. Dùng Chèn trường để đặt «${d.header[0] ?? "Cột"}» vào văn bản.`, "success");
          }}
        />
      )}
      {modal === "merge" && mergeData && (
        <MailMergeDialog
          html={contentHtml()}
          data={mergeData}
          setup={{ pageSize: setup.pageSize, landscape: setup.landscape, margins: setup.margins }}
          baseName={doc.displayName.replace(/\.docx$/i, "")}
          host={host}
          onClose={() => setModal(null)}
        />
      )}

      {(modal === "header" || modal === "footer") && (
        <HeaderFooterDialog
          model={hf}
          readOnly={readOnly}
          focus={modal}
          onClose={() => setModal(null)}
          onApply={(m) => {
            setHf(m);
            host.changed();
          }}
        />
      )}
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
      {noteEditing && (
        <NoteEditDialog
          id={noteEditing.id}
          label={noteEditing.label}
          initialHtml={initialNoteHtml(noteEditing.id, print, noteEdits)}
          onClose={() => setNoteEditing(null)}
          onSave={(paras) => {
            const id = noteEditing.id;
            setNoteEditing(null);
            const old = noteEdits[id] ?? print?.footnotes[id] ?? [];
            if (!editor || JSON.stringify(old) === JSON.stringify(paras)) return;
            // Qua giao dịch → vào lịch sử hoàn tác; onUpdate gọi host.changed().
            editor.view.dispatch(editor.state.tr.setDocAttribute("tkNotes", { ...docNoteEdits(editor.state.doc), [id]: paras }));
          }}
        />
      )}
      {fieldAsk && (
        <FieldNameDialog
          type={fieldAsk}
          onClose={() => setFieldAsk(null)}
          onSave={(name) => {
            const t = fieldAsk;
            setFieldAsk(null);
            insertField(t, name);
          }}
        />
      )}
      {eqInsert && (
        <ObjectEditDialog
          info={{ kind: "equation", code: "" }}
          label=""
          ctx={{ page: pages.current, pages: pages.count }}
          onClose={() => setEqInsert(false)}
          onSave={(e) => {
            setEqInsert(false);
            insertEquation(e.code);
          }}
        />
      )}
      {objEditing && <ObjectEditDialog info={objEditing.info} label={objEditing.label} ctx={{ page: pages.current, pages: pages.count }} onClose={() => setObjEditing(null)} onSave={applyObjEdit} />}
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

function AuthorModal({ initial, onClose, onSave }: { initial: string; onClose: () => void; onSave: (name: string) => void }) {
  const [name, setName] = useState(initial === "Tôi" ? "" : initial);
  const ok = name.trim().length > 0;
  return (
    <Modal
      title="Tên hiển thị khi nhận xét"
      onClose={onClose}
      footer={
        <>
          <Button onClick={onClose}>Hủy</Button>
          <Button variant="primary" disabled={!ok} onClick={() => onSave(name.trim())}>
            Lưu
          </Button>
        </>
      }
    >
      <Field label="Tên của bạn" hint="Hiện ở nhận xét và các thay đổi được theo dõi. Chỉ lưu trên máy này.">
        <input
          className="tk-input"
          autoFocus
          value={name}
          placeholder="Ví dụ: Lan Nguyễn"
          onChange={(e) => setName(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === "Enter" && !isComposing(e) && ok) onSave(name.trim());
          }}
        />
      </Field>
    </Modal>
  );
}
