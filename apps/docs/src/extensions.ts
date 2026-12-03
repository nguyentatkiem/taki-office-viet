import { Extension, Mark, Node, mergeAttributes, type Editor } from "@tiptap/react";
import Image from "@tiptap/extension-image";
import { Plugin, PluginKey } from "@tiptap/pm/state";
import { Decoration, DecorationSet } from "@tiptap/pm/view";
import { Fragment, Slice, type Node as PMNode } from "@tiptap/pm/model";
import { foldForSearch, removeDiacritics } from "@taki/vn-tools";
import { trackDelAttrs } from "./review";

declare module "@tiptap/core" {
  interface Commands<ReturnType> {
    fontSize: {
      setFontSize: (size: string) => ReturnType;
      unsetFontSize: () => ReturnType;
    };
    indent: {
      indent: () => ReturnType;
      outdent: () => ReturnType;
    };
    pageBreak: {
      setPageBreak: () => ReturnType;
    };
    docLink: {
      setDocLink: (href: string) => ReturnType;
      unsetDocLink: () => ReturnType;
    };
  }
}

/** Cỡ chữ (pt) gắn vào mark textStyle. */
export const FontSize = Extension.create({
  name: "fontSize",
  addGlobalAttributes() {
    return [
      {
        types: ["textStyle"],
        attributes: {
          fontSize: {
            default: null,
            parseHTML: (el) => (el as HTMLElement).style.fontSize || null,
            renderHTML: (attrs) => (attrs.fontSize ? { style: `font-size: ${attrs.fontSize}` } : {}),
          },
        },
      },
    ];
  },
  addCommands() {
    return {
      setFontSize:
        (size) =>
        ({ chain }) =>
          chain().setMark("textStyle", { fontSize: size }).run(),
      unsetFontSize:
        () =>
        ({ chain }) =>
          chain().setMark("textStyle", { fontSize: null }).removeEmptyTextStyle().run(),
    };
  },
});

export const INDENT_PX = 48; // = 720 twips ≈ 1,27 cm

/** Thụt lề đoạn (margin-left), trong danh sách thì hạ/nâng cấp mục. */
export const Indent = Extension.create({
  name: "indent",
  addGlobalAttributes() {
    return [
      {
        types: ["paragraph", "heading"],
        attributes: {
          indent: {
            default: 0,
            parseHTML: (el) => {
              const px = Number.parseFloat((el as HTMLElement).style.marginLeft || "0");
              return Number.isFinite(px) && px > 0 ? Math.min(10, Math.round(px / INDENT_PX)) : 0;
            },
            renderHTML: (attrs) => (attrs.indent ? { style: `margin-left: ${attrs.indent * INDENT_PX}px` } : {}),
          },
        },
      },
    ];
  },
  addCommands() {
    const shift =
      (delta: number) =>
      ({ editor, tr, state, dispatch }: { editor: Editor; tr: import("@tiptap/pm/state").Transaction; state: import("@tiptap/pm/state").EditorState; dispatch?: (tr: import("@tiptap/pm/state").Transaction) => void }) => {
        if (editor.isActive("listItem")) {
          return delta > 0 ? editor.commands.sinkListItem("listItem") : editor.commands.liftListItem("listItem");
        }
        const { from, to } = state.selection;
        let changed = false;
        state.doc.nodesBetween(from, to, (node, pos) => {
          if (node.type.name === "paragraph" || node.type.name === "heading") {
            const next = Math.max(0, Math.min(10, (node.attrs.indent ?? 0) + delta));
            if (next !== node.attrs.indent) {
              tr.setNodeMarkup(pos, undefined, { ...node.attrs, indent: next });
              changed = true;
            }
            return false;
          }
          return true;
        });
        if (changed && dispatch) dispatch(tr);
        return changed;
      };
    return {
      indent: () => (props) => shift(1)(props as never),
      outdent: () => (props) => shift(-1)(props as never),
    };
  },
  addKeyboardShortcuts() {
    return {
      Tab: () => (this.editor.isActive("listItem") ? this.editor.commands.sinkListItem("listItem") : false),
      "Shift-Tab": () => (this.editor.isActive("listItem") ? this.editor.commands.liftListItem("listItem") : false),
    };
  },
});

/** Style đoạn đặc biệt (Tiêu đề/Tiêu đề phụ) — giữ qua vòng lưu DOCX bằng class title/subtitle. */
export const ParagraphStyle = Extension.create({
  name: "paragraphStyle",
  addGlobalAttributes() {
    return [
      {
        types: ["paragraph"],
        attributes: {
          dataStyle: {
            default: null,
            parseHTML: (el) => {
              const e = el as HTMLElement;
              const ds = e.getAttribute("data-style");
              if (ds === "Title" || ds === "Subtitle") return ds;
              if (e.classList.contains("title")) return "Title";
              if (e.classList.contains("subtitle")) return "Subtitle";
              return null;
            },
            renderHTML: (attrs) => (attrs.dataStyle ? { "data-style": attrs.dataStyle, class: String(attrs.dataStyle).toLowerCase() } : {}),
          },
        },
      },
    ];
  },
});

/** Ngắt trang. */
export const PageBreak = Node.create({
  name: "pageBreak",
  group: "block",
  atom: true,
  selectable: true,
  parseHTML() {
    return [{ tag: "div[data-page-break]" }];
  },
  renderHTML() {
    return ["div", { "data-page-break": "", class: "dx-pagebreak", style: "page-break-after: always" }];
  },
  addCommands() {
    return {
      setPageBreak:
        () =>
        ({ chain }) =>
          chain().insertContent({ type: this.name }).createParagraphNear().run(),
    };
  },
  addKeyboardShortcuts() {
    return { "Mod-Enter": () => this.editor.commands.setPageBreak() };
  },
});

/** Liên kết tối giản (không mở trình duyệt khi bấm trong trình soạn). */
export const DocLink = Mark.create({
  name: "link",
  inclusive: false,
  priority: 1000,
  addAttributes() {
    return { href: { default: null } };
  },
  parseHTML() {
    return [
      {
        tag: "a[href]",
        getAttrs: (el) => {
          const href = (el as HTMLElement).getAttribute("href") ?? "";
          return /^(https?:|mailto:|#)/i.test(href) ? { href } : false;
        },
      },
    ];
  },
  renderHTML({ HTMLAttributes }) {
    return ["a", mergeAttributes(HTMLAttributes, { rel: "noopener noreferrer" }), 0];
  },
  addCommands() {
    return {
      setDocLink:
        (href) =>
        ({ chain }) =>
          chain().setMark(this.name, { href }).run(),
      unsetDocLink:
        () =>
        ({ chain }) =>
          chain().unsetMark(this.name, { extendEmptyMarkRange: true }).run(),
    };
  },
  addProseMirrorPlugins() {
    return [
      new Plugin({
        props: {
          handleDOMEvents: {
            click: (_view, e) => {
              if ((e.target as HTMLElement).closest("a")) e.preventDefault();
              return false;
            },
          },
        },
      }),
    ];
  },
});

/** Ảnh nội tuyến có width/height và alt. */
export const DocImage = Image.extend({
  addAttributes() {
    return {
      ...this.parent?.(),
      width: { default: null, parseHTML: (el) => (el as HTMLElement).getAttribute("width"), renderHTML: (a) => (a.width ? { width: a.width } : {}) },
      height: { default: null, parseHTML: (el) => (el as HTMLElement).getAttribute("height"), renderHTML: (a) => (a.height ? { height: a.height } : {}) },
      // Ảnh bị xóa khi theo dõi thay đổi (hiển thị mờ, gạch; Chấp nhận mới xóa hẳn).
      ...trackDelAttrs,
    };
  },
}).configure({ inline: true, allowBase64: true });

/* ---------------- Tìm kiếm ---------------- */

export interface Match {
  from: number;
  to: number;
}

export const findKey = new PluginKey<{ matches: Match[]; current: number }>("dxFind");

/**
 * Tìm trong tài liệu, không phân biệt hoa thường. Truy vấn không dấu khớp cả có dấu;
 * truy vấn có dấu chỉ khớp đúng dấu (VN-01). Trả về vị trí ProseMirror.
 */
export function findInDoc(doc: PMNode, query: string): Match[] {
  const q = query.normalize("NFC");
  if (!q.trim()) return [];
  const qLower = q.toLowerCase();
  const exactMarks = foldForSearch(q) !== qLower;
  const foldChar = (c: string) => (exactMarks ? c.normalize("NFC").toLowerCase() : removeDiacritics(c.normalize("NFC")).toLowerCase());
  const needle = exactMarks ? qLower : foldForSearch(q);
  const out: Match[] = [];
  doc.descendants((node, pos) => {
    if (!node.isTextblock) return true;
    // Ghép text của khối với bảng ánh xạ ký tự → vị trí PM.
    // Gom theo cụm ký tự (ký tự gốc + dấu tổ hợp U+0300–U+036F) để văn bản NFD
    // (Unikey "Unicode tổ hợp") khớp như NFC. Mỗi ký tự đã gập ánh xạ về [đầu, cuối) của cụm.
    let folded = "";
    const starts: number[] = [];
    const ends: number[] = [];
    node.forEach((child, offset) => {
      if (!child.isText) return;
      const text = child.text ?? "";
      let i = 0;
      while (i < text.length) {
        let j = i + 1;
        while (j < text.length && /[\u0300-\u036f]/.test(text[j])) j++;
        const f = foldChar(text.slice(i, j));
        for (let k = 0; k < f.length; k++) {
          folded += f[k];
          starts.push(pos + 1 + offset + i);
          ends.push(pos + 1 + offset + j);
        }
        i = j;
      }
    });
    let i = folded.indexOf(needle);
    while (i >= 0 && needle.length) {
      out.push({ from: starts[i], to: ends[i + needle.length - 1] });
      i = folded.indexOf(needle, i + needle.length);
    }
    return false;
  });
  return out;
}

export const FindHighlight = Extension.create({
  name: "dxFind",
  addProseMirrorPlugins() {
    return [
      new Plugin({
        key: findKey,
        state: {
          init: () => ({ matches: [] as Match[], current: -1 }),
          apply: (tr, value) => {
            const meta = tr.getMeta(findKey) as { matches: Match[]; current: number } | undefined;
            if (meta) return meta;
            if (!tr.docChanged) return value;
            return {
              matches: value.matches.map((m) => ({ from: tr.mapping.map(m.from), to: tr.mapping.map(m.to) })).filter((m) => m.to > m.from),
              current: value.current,
            };
          },
        },
        props: {
          decorations(state) {
            const s = findKey.getState(state);
            if (!s || !s.matches.length) return null;
            return DecorationSet.create(
              state.doc,
              s.matches.map((m, i) => Decoration.inline(m.from, m.to, { class: i === s.current ? "dx-find-hit is-current" : "dx-find-hit" })),
            );
          },
        },
      }),
    ];
  },
});

/**
 * Mã khối nguồn (lưu đè DOCX giữ định dạng): giữ `data-tk-id` trên khối và `data-tk-table` trên bảng.
 * Tách đoạn sao chép mã sang nửa sau — khi lưu, nửa sau thừa hưởng định dạng đoạn gốc (không chép nguyên).
 */
export const SourceId = Extension.create({
  name: "sourceId",
  addProseMirrorPlugins() {
    // Dán (kể cả bản sao của chính tài liệu) là nội dung MỚI: bỏ mã khối để bản dán không "chiếm" định dạng,
    // ngắt section, bookmark… của khối gốc. Kéo-thả di chuyển trong trình soạn thì giữ mã (khối gốc đã rời chỗ cũ).
    return [
      new Plugin({
        key: new PluginKey("dxSourceIdPaste"),
        props: {
          transformPasted(slice, view) {
            if (view.dragging?.move) return slice;
            return new Slice(stripSourceIds(slice.content), slice.openStart, slice.openEnd);
          },
        },
      }),
    ];
  },
  addGlobalAttributes() {
    return [
      {
        types: ["paragraph", "heading", "listItem", "taskItem", "codeBlock"],
        attributes: {
          tkId: {
            default: null,
            parseHTML: (el) => (el as HTMLElement).getAttribute("data-tk-id"),
            renderHTML: (a) => (a.tkId ? { "data-tk-id": a.tkId } : {}),
          },
        },
      },
      {
        types: ["table"],
        attributes: {
          tkTable: {
            default: null,
            keepOnSplit: false,
            parseHTML: (el) => (el as HTMLElement).getAttribute("data-tk-table"),
            renderHTML: (a) => (a.tkTable ? { "data-tk-table": a.tkTable } : {}),
          },
        },
      },
    ];
  },
});

/** Bỏ thuộc tính mã khối nguồn trong một đoạn nội dung (dùng khi dán). */
export function stripSourceIds(f: Fragment): Fragment {
  const nodes: PMNode[] = [];
  f.forEach((n) => {
    const attrs = n.attrs && ("tkId" in n.attrs || "tkTable" in n.attrs) ? { ...n.attrs, ...("tkId" in n.attrs ? { tkId: null } : {}), ...("tkTable" in n.attrs ? { tkTable: null } : {}) } : n.attrs;
    nodes.push(n.isText ? n : n.type.create(attrs, stripSourceIds(n.content), n.marks));
  });
  return Fragment.fromArray(nodes);
}

/**
 * Chữ trong hộp văn bản của tệp DOCX: hiển thị chỉ đọc kèm ghi chú; nội dung thật được giữ nguyên trong tệp
 * (sửa trong trình soạn sẽ không vào được hộp văn bản nên không cho sửa).
 */
export const LockedBlock = Node.create({
  name: "lockedBlock",
  group: "block",
  atom: true,
  selectable: true,
  draggable: false,
  addAttributes() {
    return {
      kind: { default: "textbox", parseHTML: (el) => (el as HTMLElement).getAttribute("data-tk-locked") ?? "textbox", renderHTML: (a) => ({ "data-tk-locked": a.kind }) },
      text: { default: "", parseHTML: (el) => (el as HTMLElement).getAttribute("data-text") ?? "", renderHTML: (a) => ({ "data-text": a.text }) },
    };
  },
  parseHTML() {
    return [{ tag: "div[data-tk-locked]" }];
  },
  renderHTML({ HTMLAttributes, node }) {
    return ["div", { ...HTMLAttributes, class: "dx-locked", contenteditable: "false", title: "Chữ trong hộp văn bản — giữ nguyên khi lưu, hãy sửa bằng Word" }, String(node.attrs.text)];
  },
  renderText({ node }) {
    return String(node.attrs.text);
  },
});

/** Tham chiếu chú thích cuối trang/cuối tài liệu: giữ chỗ, khi lưu được thay bằng run gốc. */
/** Hiển thị ô công thức bằng KaTeX: khóa ô → LaTeX (đọc từ tệp gốc khi mở). Dùng chung mọi tài liệu (khóa có tiền tố riêng). */
const objLatex = new Map<string, string>();
const objViews = new Set<() => void>();
let katexRender: ((latex: string) => string) | null = null;
export function setObjectDisplay(entries: Record<string, string>, render: (latex: string) => string): void {
  katexRender = render;
  for (const [k, v] of Object.entries(entries)) objLatex.set(k, v);
  for (const f of objViews) f();
}

/** Bỏ công thức đã nạp của một tài liệu (gọi khi đóng trình soạn) — tránh bản đồ cấp mô-đun phình mãi. */
export function clearObjectDisplay(keys: Iterable<string>): void {
  for (const k of keys) objLatex.delete(k);
}

/**
 * Chú thích cuối trang đã sửa (mã → các đoạn) lưu trong THUỘC TÍNH CỦA NÚT doc — thay đổi đi qua giao dịch
 * (`tr.setDocAttribute`) nên nằm trong lịch sử ProseMirror: Ctrl+Z / Ctrl+Y hoàn tác được. Không xuất ra HTML.
 */
export const NoteEditsAttr = Extension.create({
  name: "noteEditsAttr",
  addGlobalAttributes() {
    return [{ types: ["doc"], attributes: { tkNotes: { default: null, rendered: false } } }];
  },
});

/** Các chú thích đã sửa trong tài liệu hiện tại. */
export function docNoteEdits(doc: { attrs: Record<string, unknown> }): Record<string, string[]> {
  return (doc.attrs.tkNotes as Record<string, string[]> | null) ?? EMPTY_NOTES;
}
const EMPTY_NOTES: Record<string, string[]> = Object.freeze({}) as Record<string, string[]>;

export const NoteRef = Node.create({
  name: "noteRef",
  group: "inline",
  inline: true,
  atom: true,
  selectable: true,
  addAttributes() {
    return {
      key: { default: "", parseHTML: (el) => (el as HTMLElement).getAttribute("data-tk-opaque") ?? "", renderHTML: (a) => ({ "data-tk-opaque": a.key }) },
      label: { default: "", parseHTML: (el) => (el as HTMLElement).getAttribute("data-label") ?? "", renderHTML: (a) => ({ "data-label": a.label }) },
      // Số lần sửa ô (mã trường/công thức) — làm khối khác ảnh lúc mở để khi lưu được ghép lại với XML đã sửa.
      edit: { default: null, parseHTML: (el) => (el as HTMLElement).getAttribute("data-tk-edit"), renderHTML: (a) => (a.edit ? { "data-tk-edit": a.edit } : {}) },
      // LaTeX của công thức đã sửa (chỉ để hiển thị trong phiên).
      latex: { default: null, parseHTML: () => null, renderHTML: () => ({}) },
    };
  },
  parseHTML() {
    return [{ tag: "span[data-tk-opaque]" }];
  },
  renderHTML({ HTMLAttributes, node }) {
    const key = String(node.attrs.key);
    // Trường (ngày, tham chiếu, trộn thư…) / công thức trong đoạn: ô chỉ đọc, giữ nguyên XML gốc khi lưu.
    if (key.startsWith("op:"))
      return ["span", { ...HTMLAttributes, class: "dx-field", contenteditable: "false", title: "Trường hoặc công thức của tệp gốc — bấm đúp để sửa" }, String(node.attrs.label)];
    const kind = key.startsWith("en:") ? "chú thích cuối tài liệu" : "chú thích cuối trang";
    return ["span", { ...HTMLAttributes, class: "dx-noteref", title: `Tham chiếu ${kind} ${node.attrs.label}${key.startsWith("fn:") ? " — bấm để xem chú thích" : ""}` }, String(node.attrs.label)];
  },
  addNodeView() {
    return ({ node }) => {
      const dom = document.createElement("span");
      let cur = node;
      const render = () => {
        const key = String(cur.attrs.key);
        const label = String(cur.attrs.label);
        const isOp = key.startsWith("op:");
        dom.setAttribute("data-tk-opaque", key);
        dom.setAttribute("data-label", label);
        if (isOp) {
          dom.className = "dx-field";
          dom.contentEditable = "false";
          dom.title = "Trường hoặc công thức của tệp gốc — bấm đúp để sửa";
          const latex = (cur.attrs.latex as string | null) ?? objLatex.get(key);
          if (latex && katexRender) {
            dom.classList.add("dx-eq");
            dom.innerHTML = katexRender(latex);
            return;
          }
        } else {
          const kind = key.startsWith("en:") ? "chú thích cuối tài liệu" : "chú thích cuối trang";
          dom.className = "dx-noteref";
          dom.title = `Tham chiếu ${kind} ${label}${key.startsWith("fn:") ? " — bấm để xem chú thích" : ""}`;
        }
        dom.textContent = label;
      };
      render();
      objViews.add(render);
      return {
        dom,
        update: (n) => {
          if (n.type !== cur.type) return false;
          cur = n;
          render();
          return true;
        },
        destroy: () => objViews.delete(render),
        ignoreMutation: () => true,
      };
    };
  },
  renderText({ node }) {
    return String(node.attrs.key).startsWith("op:") ? String(node.attrs.label) : `[${node.attrs.label}]`;
  },
});
