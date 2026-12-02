/**
 * Phần mở rộng Tiptap cho Xem lại & Tham chiếu: nhận xét, theo dõi thay đổi, mục lục, trường trộn thư,
 * kiểm tra chính tả (VN-08).
 */
import { Extension, Mark, Node, type Editor } from "@tiptap/react";
import { Plugin, PluginKey, TextSelection, type EditorState, type Transaction } from "@tiptap/pm/state";
import { ReplaceStep } from "@tiptap/pm/transform";
import { Decoration, DecorationSet } from "@tiptap/pm/view";
import { Fragment, Slice, type Mark as PMMark, type Node as PMNode } from "@tiptap/pm/model";
import { checkText } from "./spell";

/* ------------------------------------------------------------------ */
/*                              Marks                                 */
/* ------------------------------------------------------------------ */

/** Vùng có nhận xét: ids là danh sách id cách nhau dấu phẩy (nhiều nhận xét chồng nhau). */
export const CommentMark = Mark.create({
  name: "comment",
  inclusive: false,
  addAttributes() {
    return {
      ids: {
        default: "",
        parseHTML: (el) => (el as HTMLElement).getAttribute("data-comment-ids") ?? "",
        renderHTML: (a) => ({ "data-comment-ids": a.ids }),
      },
    };
  },
  parseHTML() {
    return [{ tag: "span[data-comment-ids]", priority: 100 }];
  },
  renderHTML({ HTMLAttributes }) {
    return ["span", { ...HTMLAttributes, class: "dx-cmt" }, 0];
  },
});

const revAttrs = {
  author: {
    default: "",
    parseHTML: (el: HTMLElement) => el.getAttribute("data-author") ?? "",
    renderHTML: (a: Record<string, unknown>) => ({ "data-author": a.author }),
  },
  date: {
    default: "",
    parseHTML: (el: HTMLElement) => el.getAttribute("data-date") ?? "",
    renderHTML: (a: Record<string, unknown>) => ({ "data-date": a.date }),
  },
};

export const InsertionMark = Mark.create({
  name: "insertion",
  inclusive: false,
  excludes: "deletion",
  addAttributes() {
    return revAttrs;
  },
  parseHTML() {
    return [{ tag: "ins[data-author]", priority: 100 }];
  },
  renderHTML({ HTMLAttributes }) {
    return ["ins", { ...HTMLAttributes, class: "dx-ins" }, 0];
  },
});

export const DeletionMark = Mark.create({
  name: "deletion",
  inclusive: false,
  excludes: "insertion",
  addAttributes() {
    return revAttrs;
  },
  parseHTML() {
    return [{ tag: "del[data-author]", priority: 100 }];
  },
  renderHTML({ HTMLAttributes }) {
    return ["del", { ...HTMLAttributes, class: "dx-del" }, 0];
  },
});

/* ------------------------------------------------------------------ */
/*                          Mục lục (TOC)                              */
/* ------------------------------------------------------------------ */

export interface TocEntry {
  level: number;
  text: string;
}

export function headingEntries(doc: PMNode): TocEntry[] {
  const out: TocEntry[] = [];
  doc.descendants((n) => {
    if (n.type.name === "heading" && (n.attrs.level as number) <= 3 && n.textContent.trim()) out.push({ level: n.attrs.level as number, text: n.textContent.trim() });
    return n.isBlock && !n.isTextblock;
  });
  return out;
}

export const TocNode = Node.create({
  name: "toc",
  group: "block",
  atom: true,
  selectable: true,
  draggable: false,
  addAttributes() {
    return {
      entries: {
        default: "[]",
        parseHTML: (el) => (el as HTMLElement).getAttribute("data-entries") ?? "[]",
        renderHTML: (a) => ({ "data-entries": a.entries }),
      },
    };
  },
  parseHTML() {
    return [{ tag: "div[data-toc]" }];
  },
  renderHTML({ HTMLAttributes }) {
    return ["div", { ...HTMLAttributes, "data-toc": "true", class: "dx-toc" }];
  },
  addNodeView() {
    return ({ node, editor, getPos }) => {
      const dom = document.createElement("div");
      dom.className = "dx-toc";
      dom.setAttribute("data-toc", "true");
      dom.contentEditable = "false";
      const render = (n: PMNode) => {
        let entries: TocEntry[] = [];
        try {
          entries = JSON.parse(n.attrs.entries as string);
        } catch {
          entries = [];
        }
        dom.innerHTML = "";
        const head = document.createElement("div");
        head.className = "dx-toc-head";
        const title = document.createElement("strong");
        title.textContent = "Mục lục";
        head.appendChild(title);
        if (editor.isEditable) {
          const btn = document.createElement("button");
          btn.type = "button";
          btn.className = "dx-toc-update";
          btn.textContent = "Cập nhật mục lục";
          btn.addEventListener("mousedown", (e) => e.preventDefault());
          btn.addEventListener("click", () => {
            const pos = typeof getPos === "function" ? getPos() : undefined;
            if (typeof pos !== "number") return;
            editor.view.dispatch(editor.state.tr.setNodeMarkup(pos, undefined, { entries: JSON.stringify(headingEntries(editor.state.doc)) }));
          });
          head.appendChild(btn);
        }
        dom.appendChild(head);
        if (!entries.length) {
          const p = document.createElement("div");
          p.className = "dx-toc-empty";
          p.textContent = "(Chưa có đề mục — dùng Đề mục 1–3 rồi bấm Cập nhật mục lục)";
          dom.appendChild(p);
        }
        for (const e of entries) {
          const row = document.createElement("div");
          row.className = `dx-toc-row lvl-${Math.min(3, Math.max(1, e.level))}`;
          row.textContent = e.text;
          dom.appendChild(row);
        }
      };
      render(node);
      return {
        dom,
        update: (n) => {
          if (n.type.name !== "toc") return false;
          render(n);
          return true;
        },
        ignoreMutation: () => true,
        stopEvent: (e) => (e.target as HTMLElement)?.classList?.contains("dx-toc-update") ?? false,
      };
    };
  },
});

/** Cập nhật mọi mục lục trong tài liệu (một bước hoàn tác). Trả về số mục lục đã cập nhật. */
export function updateAllTocs(editor: Editor): number {
  const entries = JSON.stringify(headingEntries(editor.state.doc));
  const tr = editor.state.tr;
  let n = 0;
  editor.state.doc.descendants((node, pos) => {
    if (node.type.name === "toc") {
      if (node.attrs.entries !== entries) tr.setNodeMarkup(pos, undefined, { entries });
      n++;
    }
  });
  if (tr.docChanged) editor.view.dispatch(tr.setMeta(trackKey, { skip: true }));
  return n;
}

/* ------------------------------------------------------------------ */
/*                        Trường trộn thư                              */
/* ------------------------------------------------------------------ */

export const MergeField = Node.create({
  name: "mergeField",
  group: "inline",
  inline: true,
  atom: true,
  selectable: true,
  addAttributes() {
    return {
      name: {
        default: "",
        parseHTML: (el) => (el as HTMLElement).getAttribute("data-merge") ?? "",
        renderHTML: (a) => ({ "data-merge": a.name }),
      },
    };
  },
  parseHTML() {
    return [{ tag: "span[data-merge]", priority: 100 }];
  },
  renderHTML({ node, HTMLAttributes }) {
    return ["span", { ...HTMLAttributes, class: "dx-merge" }, `«${node.attrs.name as string}»`];
  },
  renderText({ node }) {
    return `«${node.attrs.name as string}»`;
  },
});

/* ------------------------------------------------------------------ */
/*                       Theo dõi thay đổi                             */
/* ------------------------------------------------------------------ */

export interface TrackState {
  enabled: boolean;
  author: string;
  /** Ẩn đánh dấu (xem bản cuối). */
  final: boolean;
  /** Nhận xét đang chọn (tô đậm). */
  activeComment: string | null;
}

export const trackKey = new PluginKey<TrackState>("taki-track");

/** Mốc thời gian theo phút để các ký tự gõ liền nhau gộp thành một thay đổi. */
function stamp(): string {
  const d = new Date();
  d.setSeconds(0, 0);
  return d.toISOString();
}

function inSameTextblock(doc: PMNode, from: number, to: number): boolean {
  const a = doc.resolve(from);
  const b = doc.resolve(to);
  return a.parent.isTextblock && a.sameParent(b);
}

/** Bỏ khỏi slice những đoạn đang là "chèn" của chính người này (xóa chữ mình vừa chèn thì xóa hẳn). */
function keepForDeletion(slice: Slice, insType: PMMark["type"], author: string): Fragment {
  const nodes: PMNode[] = [];
  slice.content.forEach((n) => {
    if (n.isText && n.marks.some((m) => m.type === insType && m.attrs.author === author)) return;
    nodes.push(n);
  });
  return Fragment.fromArray(nodes);
}

export const TrackChanges = Extension.create<{ author: string }>({
  name: "trackChanges",
  addOptions() {
    return { author: "Tôi" };
  },
  addProseMirrorPlugins() {
    const opts = this.options;
    return [
      new Plugin<TrackState>({
        key: trackKey,
        state: {
          init: () => ({ enabled: false, author: opts.author, final: false, activeComment: null }),
          apply(tr, prev) {
            const m = tr.getMeta(trackKey) as Partial<TrackState> & { skip?: boolean } | undefined;
            if (!m) return prev;
            const { skip: _skip, ...rest } = m;
            return { ...prev, ...rest };
          },
        },
        props: {
          attributes(state): Record<string, string> {
            const st = trackKey.getState(state);
            return st?.final ? { class: "dx-final" } : {};
          },
          decorations(state) {
            const st = trackKey.getState(state);
            if (!st?.activeComment) return null;
            const decos: Decoration[] = [];
            state.doc.descendants((n, pos) => {
              if (!n.isText) return true;
              const c = n.marks.find((m) => m.type.name === "comment");
              if (c && String(c.attrs.ids).split(",").includes(st.activeComment!)) decos.push(Decoration.inline(pos, pos + n.nodeSize, { class: "dx-cmt-active" }));
              return false;
            });
            return DecorationSet.create(state.doc, decos);
          },
        },
        appendTransaction(trs: readonly Transaction[], oldState: EditorState, newState: EditorState) {
          const st = trackKey.getState(newState);
          if (!st?.enabled) return null;
          const schema = newState.schema;
          const ins = schema.marks.insertion;
          const del = schema.marks.deletion;
          if (!ins || !del) return null;
          const tr = newState.tr;
          let touched = false;
          let cursor: number | null = null;
          for (const t of trs) {
            if (!t.docChanged || t.getMeta(trackKey)?.skip || t.getMeta("history$") !== undefined || t.getMeta("appendedTransaction")) continue;
            t.steps.forEach((step, i) => {
              if (!(step instanceof ReplaceStep)) return;
              const { from, to } = step as unknown as { from: number; to: number };
              const slice = (step as unknown as { slice: Slice }).slice;
              const before = t.docs[i];
              const after = t.mapping.slice(i + 1);
              // Vị trí trong newState, rồi theo các bước ta đã thêm vào tr.
              const a = tr.mapping.map(after.map(from, -1), -1);
              const b = tr.mapping.map(after.map(from + slice.size, 1), 1);
              const meta = { author: st.author, date: stamp() };
              if (b > a) {
                tr.removeMark(a, b, del);
                tr.addMark(a, b, ins.create(meta));
                touched = true;
              }
              if (to > from && inSameTextblock(before, from, to)) {
                const kept = keepForDeletion(before.slice(from, to), ins, st.author);
                if (kept.size) {
                  const marked: PMNode[] = [];
                  kept.forEach((n) => {
                    if (n.isText) marked.push(n.mark(del.create(n.marks.find((m) => m.type === del)?.attrs ?? meta).addToSet(n.marks.filter((m) => m.type !== ins))));
                    else marked.push(n);
                  });
                  tr.insert(a, Fragment.fromArray(marked));
                  touched = true;
                  // Backspace: con trỏ về trước chữ vừa "xóa"; Delete/gõ đè: sau chữ.
                  const wasBackspace = oldState.selection.empty && oldState.selection.head === to && slice.size === 0;
                  cursor = wasBackspace ? a : a + kept.size + Math.max(0, b - a);
                }
              }
            });
          }
          if (!touched) return null;
          if (cursor !== null) tr.setSelection(TextSelection.create(tr.doc, Math.min(cursor, tr.doc.content.size)));
          tr.setMeta(trackKey, { skip: true });
          return tr;
        },
      }),
    ];
  },
});

export function setTrack(editor: Editor, patch: Partial<TrackState>) {
  editor.view.dispatch(editor.state.tr.setMeta(trackKey, patch));
}

export interface ChangeItem {
  kind: "insertion" | "deletion";
  author: string;
  date: string;
  text: string;
  from: number;
  to: number;
}

/** Liệt kê thay đổi (gộp đoạn liền kề cùng loại, tác giả, thời điểm). */
export function listChanges(doc: PMNode): ChangeItem[] {
  const out: ChangeItem[] = [];
  doc.descendants((n, pos) => {
    if (!n.isText) return true;
    const m = n.marks.find((x) => x.type.name === "insertion" || x.type.name === "deletion");
    if (!m) return false;
    const kind = m.type.name as ChangeItem["kind"];
    const last = out[out.length - 1];
    if (last && last.kind === kind && last.author === m.attrs.author && last.date === m.attrs.date && last.to === pos) {
      last.to = pos + n.nodeSize;
      last.text += n.text ?? "";
    } else out.push({ kind, author: m.attrs.author as string, date: m.attrs.date as string, text: n.text ?? "", from: pos, to: pos + n.nodeSize });
    return false;
  });
  return out;
}

/** Chấp nhận / từ chối các thay đổi (một bước hoàn tác). */
export function resolveChanges(editor: Editor, items: ChangeItem[], action: "accept" | "reject") {
  const { schema } = editor.state;
  const tr = editor.state.tr;
  for (const it of [...items].sort((x, y) => y.from - x.from)) {
    const keep = (it.kind === "insertion") === (action === "accept");
    if (keep) tr.removeMark(it.from, it.to, it.kind === "insertion" ? schema.marks.insertion : schema.marks.deletion);
    else tr.delete(it.from, it.to);
  }
  if (tr.docChanged) editor.view.dispatch(tr.setMeta(trackKey, { skip: true }));
}

/* ------------------------------------------------------------------ */
/*                         Nhận xét (lệnh)                             */
/* ------------------------------------------------------------------ */

/** Gắn id nhận xét vào vùng [from, to) — giữ id cũ nếu chữ đã có nhận xét khác. */
export function addCommentRange(editor: Editor, id: string, from: number, to: number): boolean {
  const type = editor.state.schema.marks.comment;
  const tr = editor.state.tr;
  let any = false;
  editor.state.doc.nodesBetween(from, to, (n, pos) => {
    if (!n.isText) return true;
    const a = Math.max(from, pos);
    const b = Math.min(to, pos + n.nodeSize);
    if (b <= a) return false;
    const cur = n.marks.find((m) => m.type === type);
    const ids = new Set(String(cur?.attrs.ids ?? "").split(",").filter(Boolean));
    ids.add(id);
    tr.addMark(a, b, type.create({ ids: [...ids].join(",") }));
    any = true;
    return false;
  });
  if (any) editor.view.dispatch(tr.setMeta(trackKey, { skip: true }));
  return any;
}

/** Gỡ id nhận xét khỏi toàn tài liệu. */
export function removeCommentIds(editor: Editor, ids: string[]) {
  const type = editor.state.schema.marks.comment;
  const tr = editor.state.tr;
  editor.state.doc.descendants((n, pos) => {
    if (!n.isText) return true;
    const cur = n.marks.find((m) => m.type === type);
    if (!cur) return false;
    const left = String(cur.attrs.ids).split(",").filter((x) => x && !ids.includes(x));
    tr.removeMark(pos, pos + n.nodeSize, type);
    if (left.length) tr.addMark(pos, pos + n.nodeSize, type.create({ ids: left.join(",") }));
    return false;
  });
  if (tr.docChanged) editor.view.dispatch(tr.setMeta(trackKey, { skip: true }));
}

/** Vị trí đầu tiên của một nhận xét (để cuộn tới). */
export function commentAnchor(doc: PMNode, id: string): { from: number; to: number; text: string } | null {
  let r: { from: number; to: number; text: string } | null = null;
  doc.descendants((n, pos) => {
    if (!n.isText) return true;
    const c = n.marks.find((m) => m.type.name === "comment");
    if (c && String(c.attrs.ids).split(",").includes(id)) {
      if (!r) r = { from: pos, to: pos + n.nodeSize, text: n.text ?? "" };
      else if (r.to === pos) {
        r.to = pos + n.nodeSize;
        r.text += n.text ?? "";
      }
    }
    return false;
  });
  return r;
}

/** Các id nhận xét còn có vùng trong tài liệu. */
export function anchoredCommentIds(doc: PMNode): Set<string> {
  const s = new Set<string>();
  doc.descendants((n) => {
    if (!n.isText) return true;
    const c = n.marks.find((m) => m.type.name === "comment");
    if (c) for (const id of String(c.attrs.ids).split(",")) if (id) s.add(id);
    return false;
  });
  return s;
}

/* ------------------------------------------------------------------ */
/*                       Kiểm tra chính tả                             */
/* ------------------------------------------------------------------ */

export interface SpellState {
  enabled: boolean;
  ignore: Set<string>;
  decos: DecorationSet;
}

export const spellKey = new PluginKey<SpellState>("taki-spell");

function computeSpell(doc: PMNode, ignore: Set<string>): DecorationSet {
  const decos: Decoration[] = [];
  doc.descendants((n, pos) => {
    if (!n.isTextblock) return true;
    if (n.type.name === "codeBlock") return false;
    const text = n.textBetween(0, n.content.size, undefined, "￼");
    for (const issue of checkText(text, { ignore })) {
      const from = pos + 1 + issue.from;
      const to = pos + 1 + issue.to;
      // Bỏ qua chữ đã đánh dấu xóa.
      let deleted = false;
      doc.nodesBetween(from, to, (t) => {
        if (t.isText && t.marks.some((m) => m.type.name === "deletion")) deleted = true;
      });
      if (!deleted) decos.push(Decoration.inline(from, to, { class: "dx-spell", "data-spell": issue.word }));
    }
    return false;
  });
  return DecorationSet.create(doc, decos);
}

export function loadDictionary(): Set<string> {
  try {
    return new Set<string>(JSON.parse(localStorage.getItem("taki.dict") ?? "[]"));
  } catch {
    return new Set();
  }
}

export function addToDictionary(word: string) {
  const s = loadDictionary();
  s.add(word.normalize("NFC").toLocaleLowerCase("vi"));
  try {
    localStorage.setItem("taki.dict", JSON.stringify([...s]));
  } catch {
    /* không lưu được — vẫn bỏ qua trong phiên */
  }
}

export const SpellCheck = Extension.create({
  name: "spellCheck",
  addProseMirrorPlugins() {
    let timer: ReturnType<typeof setTimeout> | undefined;
    return [
      new Plugin<SpellState>({
        key: spellKey,
        state: {
          init: (_c, state) => {
            const ignore = loadDictionary();
            return { enabled: true, ignore, decos: computeSpell(state.doc, ignore) };
          },
          apply(tr, prev) {
            const m = tr.getMeta(spellKey) as Partial<SpellState> | { recompute: true } | undefined;
            let next = prev;
            if (m && "recompute" in m) next = { ...prev, decos: prev.enabled ? computeSpell(tr.doc, prev.ignore) : DecorationSet.empty };
            else if (m) {
              next = { ...prev, ...(m as Partial<SpellState>) };
              next.decos = next.enabled ? computeSpell(tr.doc, next.ignore) : DecorationSet.empty;
            } else if (tr.docChanged) next = { ...prev, decos: prev.decos.map(tr.mapping, tr.doc) };
            return next;
          },
        },
        props: {
          decorations(state) {
            return spellKey.getState(state)?.decos ?? null;
          },
        },
        view() {
          return {
            update(view, prevState) {
              if (view.state.doc === prevState.doc) return;
              clearTimeout(timer);
              // Tính lại khi người dùng tạm ngừng gõ (không chạy giữa lúc gõ dấu).
              timer = setTimeout(() => {
                if (!view.isDestroyed && !view.composing) view.dispatch(view.state.tr.setMeta(spellKey, { recompute: true }).setMeta("addToHistory", false));
              }, 500);
            },
            destroy() {
              clearTimeout(timer);
            },
          };
        },
      }),
    ];
  },
});

export function setSpell(editor: Editor, patch: Partial<SpellState>) {
  editor.view.dispatch(editor.state.tr.setMeta(spellKey, patch).setMeta("addToHistory", false));
}
