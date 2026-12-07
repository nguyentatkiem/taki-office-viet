/**
 * Phần mở rộng Tiptap cho Xem lại & Tham chiếu: nhận xét, theo dõi thay đổi, mục lục, trường trộn thư,
 * kiểm tra chính tả (VN-08).
 */
import { Extension, Mark, Node, type Editor } from "@tiptap/react";
import { Plugin, PluginKey, TextSelection, type EditorState, type Transaction } from "@tiptap/pm/state";
import { ReplaceStep } from "@tiptap/pm/transform";
import { Decoration, DecorationSet } from "@tiptap/pm/view";
import { type Slice, type Node as PMNode } from "@tiptap/pm/model";
import { checkText, type SpellIssue } from "./spell";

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

/**
 * Thuộc tính "bị xóa khi theo dõi thay đổi" cho nút nguyên khối (ảnh, trường trộn): mark không áp lên
 * được mọi nút atom một cách an toàn trong Word, nên dùng thuộc tính → HTML data-tracked-del/date.
 */
export const trackDelAttrs = {
  trackDel: {
    default: null as string | null,
    parseHTML: (el: HTMLElement) => el.getAttribute("data-tracked-del"),
    renderHTML: (a: Record<string, unknown>) => (a.trackDel != null ? { "data-tracked-del": a.trackDel, "data-tracked-date": a.trackDate ?? "" } : {}),
  },
  trackDate: {
    default: null as string | null,
    parseHTML: (el: HTMLElement) => el.getAttribute("data-tracked-date"),
    renderHTML: () => ({}),
  },
};

function hasTrackDel(n: PMNode): boolean {
  return !!n.type.spec.attrs && "trackDel" in n.type.spec.attrs;
}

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
  renderHTML({ node, HTMLAttributes }) {
    // getHTML() dùng cho Xuất PDF / In: dựng sẵn tiêu đề và các dòng mục lục (NodeView chỉ vẽ trong trình soạn).
    // Xuất DOCX chỉ đọc data-entries và bỏ qua phần con này.
    let entries: TocEntry[] = [];
    try {
      entries = JSON.parse(node.attrs.entries as string);
    } catch {
      entries = [];
    }
    const rows = (Array.isArray(entries) ? entries : [])
      .filter((e) => e && typeof e.text === "string")
      .map((e) => ["div", { class: `dx-toc-row lvl-${Math.min(3, Math.max(1, Number(e.level) || 1))}` }, e.text] as const);
    return ["div", { ...HTMLAttributes, "data-toc": "true", class: "dx-toc" }, ["div", { class: "dx-toc-head" }, ["strong", "Mục lục"]], ...rows];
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
      ...trackDelAttrs,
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

/**
 * Đánh dấu "xóa" cho mọi nội dung nội dòng trong [from, to) của tr.doc (đệ quy qua đoạn, bảng, danh sách):
 * chữ → mark deletion; ảnh/trường → thuộc tính trackDel. Phần do chính người này vừa chèn thì xóa hẳn.
 */
function markDeleted(tr: Transaction, from: number, to: number, author: string, meta: { author: string; date: string }) {
  const { insertion: ins, deletion: del } = tr.doc.type.schema.marks;
  const own: [number, number][] = [];
  tr.doc.nodesBetween(from, to, (n, pos) => {
    if (!n.isInline) return true;
    const s = Math.max(from, pos);
    const e = Math.min(to, pos + n.nodeSize);
    if (e <= s) return false;
    if (n.marks.some((m) => m.type === ins && m.attrs.author === author)) {
      own.push([s, e]);
      return false;
    }
    if (n.isText) {
      // Mark xóa loại trừ mark chèn (excludes) → chèn của người khác thành xóa.
      if (!n.marks.some((m) => m.type === del)) tr.addMark(s, e, del.create(meta));
    } else if (hasTrackDel(n) && !n.attrs.trackDel) {
      tr.setNodeMarkup(pos, undefined, { ...n.attrs, trackDel: meta.author, trackDate: meta.date });
      if (n.marks.some((m) => m.type === ins)) tr.removeNodeMark(pos, ins);
    }
    return false;
  });
  for (const [s, e] of own.reverse()) tr.delete(s, e);
}

export const TRACK_JOIN_BLOCKED = "Không thể nối đoạn khi đang theo dõi thay đổi — hãy tắt theo dõi hoặc dùng Chấp nhận";

export const TrackChanges = Extension.create<{ author: string; onBlocked?: (message: string) => void }>({
  name: "trackChanges",
  addOptions() {
    return { author: "Tôi", onBlocked: undefined };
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
          handleKeyDown(view, event) {
            if (event.isComposing || (event.key !== "Backspace" && event.key !== "Delete")) return false;
            const st = trackKey.getState(view.state);
            const sel = view.state.selection;
            if (!st?.enabled || !sel.empty || !sel.$from.parent.isTextblock) return false;
            const $p = sel.$from;
            const join =
              event.key === "Backspace"
                ? $p.parentOffset === 0 && $p.before() > 0
                : $p.parentOffset === $p.parent.content.size && $p.after() < view.state.doc.content.size;
            if (!join) return false;
            opts.onBlocked?.(TRACK_JOIN_BLOCKED);
            return true;
          },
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
              if (to <= from) return;
              // Khôi phục nội dung bị xóa (kể cả khi xóa xuyên nhiều đoạn/khối, hoặc nối đoạn) ngay trước
              // phần vừa chèn, rồi đánh dấu xóa — tài liệu giữ nguyên cấu trúc, phần chèn nằm ở cuối.
              const m0 = tr.mapping.maps.length;
              try {
                tr.replace(a, a, before.slice(from, to));
              } catch {
                return; // không dựng lại được (trường hợp cấu trúc lạ) — để nguyên thao tác
              }
              const restStart = tr.mapping.slice(m0).map(a, -1);
              const restEnd = tr.mapping.slice(m0).map(a, 1);
              const m1 = tr.mapping.maps.length;
              markDeleted(tr, restStart, restEnd, st.author, meta);
              touched = true;
              // Backspace: con trỏ về trước chữ vừa "xóa"; Delete/gõ đè: sau chữ (và sau phần chèn).
              const wasBackspace = oldState.selection.empty && oldState.selection.head === to && slice.size === 0;
              const after1 = tr.mapping.slice(m1);
              cursor = wasBackspace ? after1.map(restStart, -1) : after1.map(restEnd + Math.max(0, b - a), 1);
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

function atomLabel(n: PMNode): string {
  return n.type.name === "mergeField" ? `«${n.attrs.name as string}»` : n.type.name === "image" ? "[Ảnh]" : `[${n.type.name}]`;
}

/** Liệt kê thay đổi (gộp đoạn liền kề cùng loại, tác giả, thời điểm). Ảnh/trường bị xóa cũng được liệt kê. */
export function listChanges(doc: PMNode): ChangeItem[] {
  const out: ChangeItem[] = [];
  doc.descendants((n, pos) => {
    if (!n.isInline) return true;
    let kind: ChangeItem["kind"] | null = null;
    let author = "";
    let date = "";
    if (!n.isText && n.attrs.trackDel != null) {
      kind = "deletion";
      author = String(n.attrs.trackDel);
      date = String(n.attrs.trackDate ?? "");
    } else {
      const m = n.marks.find((x) => x.type.name === "insertion" || x.type.name === "deletion");
      if (m) {
        kind = m.type.name as ChangeItem["kind"];
        author = m.attrs.author as string;
        date = m.attrs.date as string;
      }
    }
    if (!kind) return false;
    const text = n.isText ? (n.text ?? "") : atomLabel(n);
    const last = out[out.length - 1];
    if (last && last.kind === kind && last.author === author && last.date === date && last.to === pos) {
      last.to = pos + n.nodeSize;
      last.text += text;
    } else out.push({ kind, author, date, text, from: pos, to: pos + n.nodeSize });
    return false;
  });
  return out;
}

/**
 * Chấp nhận / từ chối các thay đổi (một bước hoàn tác). Chấp nhận phần xóa phủ trọn một đoạn thì bỏ cả
 * đoạn (không để lại đoạn rỗng); từ chối phần xóa thì gỡ mark và thuộc tính trackDel của ảnh/trường.
 */
export function resolveChanges(editor: Editor, items: ChangeItem[], action: "accept" | "reject") {
  const { schema } = editor.state;
  const tr = editor.state.tr;
  for (const it of [...items].sort((x, y) => y.from - x.from)) {
    const keep = (it.kind === "insertion") === (action === "accept");
    if (keep) {
      tr.removeMark(it.from, it.to, it.kind === "insertion" ? schema.marks.insertion : schema.marks.deletion);
      if (it.kind === "deletion")
        tr.doc.nodesBetween(it.from, it.to, (n, pos) => {
          if (n.isInline && !n.isText && n.attrs.trackDel != null) tr.setNodeMarkup(pos, undefined, { ...n.attrs, trackDel: null, trackDate: null });
          return !n.isInline;
        });
      continue;
    }
    const $a = tr.doc.resolve(it.from);
    const whole = $a.parent.isTextblock && $a.parentOffset === 0 && it.to === $a.end() && $a.depth > 0 && tr.doc.childCount + $a.depth > 2;
    if (whole && it.kind === "deletion") tr.deleteRange($a.before(), $a.after());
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
  /** Tăng mỗi khi cần kiểm lại toàn bộ (bật/tắt, đổi danh sách bỏ qua, yêu cầu tính lại). */
  rev: number;
}

export const spellKey = new PluginKey<SpellState>("taki-spell");

/** Bộ nhớ đệm kết quả theo nội dung từng đoạn: gõ trong một đoạn chỉ phải kiểm lại đoạn đó. */
export class SpellCache {
  map = new Map<string, SpellIssue[]>();
  get(text: string, ignore: Set<string>): SpellIssue[] {
    let r = this.map.get(text);
    if (!r) {
      r = checkText(text, { ignore });
      this.map.set(text, r);
    }
    return r;
  }
}

/**
 * Kiểm chính tả theo từng lát nhỏ (mỗi lát ≤ budgetMs) để không chặn luồng giao diện: generator
 * `yield` giữa các lát; giá trị trả về cuối cùng là DecorationSet cho `doc`.
 */
export function* spellSlices(doc: PMNode, ignore: Set<string>, cache: SpellCache, budgetMs = 8, now: () => number = () => performance.now()): Generator<void, DecorationSet, void> {
  const blocks: { node: PMNode; pos: number }[] = [];
  doc.descendants((n, pos) => {
    if (!n.isTextblock) return true;
    if (n.type.name !== "codeBlock") blocks.push({ node: n, pos });
    return false;
  });
  const decos: Decoration[] = [];
  const seen = new Map<string, SpellIssue[]>();
  let t0 = now();
  for (const { node: n, pos } of blocks) {
    if (now() - t0 > budgetMs) {
      yield;
      t0 = now();
    }
    const text = n.textBetween(0, n.content.size, undefined, "￼");
    const issues = cache.get(text, ignore);
    seen.set(text, issues);
    for (const issue of issues) {
      const from = pos + 1 + issue.from;
      const to = pos + 1 + issue.to;
      // Bỏ qua chữ đã đánh dấu xóa.
      let deleted = false;
      doc.nodesBetween(from, to, (t) => {
        if (t.isText && t.marks.some((m) => m.type.name === "deletion")) deleted = true;
      });
      if (!deleted) decos.push(Decoration.inline(from, to, { class: "dx-spell", "data-spell": issue.word }, { word: issue.word }));
    }
  }
  // Chỉ giữ trong bộ đệm các đoạn còn tồn tại (bộ nhớ không phình theo thời gian).
  cache.map = seen;
  return DecorationSet.create(doc, decos);
}

/** Kiểm toàn bộ ngay (đồng bộ) — dùng cho kiểm thử/xuất. */
export function computeSpell(doc: PMNode, ignore: Set<string>, cache = new SpellCache()): DecorationSet {
  const g = spellSlices(doc, ignore, cache, Infinity);
  let r = g.next();
  while (!r.done) r = g.next();
  return r.value;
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

type IdleHandle = { cancel: () => void };
function onIdle(fn: () => void): IdleHandle {
  const w = globalThis as unknown as { requestIdleCallback?: (cb: () => void, o?: { timeout: number }) => number; cancelIdleCallback?: (h: number) => void };
  if (w.requestIdleCallback && w.cancelIdleCallback) {
    const h = w.requestIdleCallback(fn, { timeout: 200 });
    return { cancel: () => w.cancelIdleCallback!(h) };
  }
  const h = setTimeout(fn, 0);
  return { cancel: () => clearTimeout(h) };
}

/** Độ trễ sau lần gõ cuối trước khi kiểm lại (ms). */
export const SPELL_DEBOUNCE_MS = 400;

export const SpellCheck = Extension.create({
  name: "spellCheck",
  addProseMirrorPlugins() {
    const cache = new SpellCache();
    let cacheIgnore: Set<string> | null = null;
    return [
      new Plugin<SpellState>({
        key: spellKey,
        state: {
          // Không kiểm đồng bộ lúc mở (tài liệu dài sẽ chặn giao diện) — lần kiểm đầu chạy nền ngay sau đó.
          init: () => ({ enabled: true, ignore: loadDictionary(), decos: DecorationSet.empty, rev: 0 }),
          apply(tr, prev) {
            const m = tr.getMeta(spellKey) as (Partial<SpellState> & { recompute?: true; result?: DecorationSet }) | undefined;
            let next = prev;
            if (tr.docChanged) next = { ...next, decos: next.decos.map(tr.mapping, tr.doc) };
            if (!m) return next;
            if (m.result) return { ...next, decos: next.enabled ? m.result : DecorationSet.empty };
            const { recompute: _r, result: _x, ...patch } = m;
            next = { ...next, ...patch, rev: next.rev + 1 };
            if (!next.enabled) next.decos = DecorationSet.empty;
            else if (patch.ignore) {
              // Phản hồi tức thì: gỡ gạch chân của từ vừa bỏ qua, phần còn lại kiểm lại ở nền.
              const ig = patch.ignore;
              next.decos = next.decos.remove(next.decos.find(undefined, undefined, (spec) => ig.has(String(spec.word ?? "").normalize("NFC").toLocaleLowerCase("vi"))));
            }
            return next;
          },
        },
        props: {
          decorations(state) {
            return spellKey.getState(state)?.decos ?? null;
          },
        },
        view(view) {
          let timer: ReturnType<typeof setTimeout> | undefined;
          let job: IdleHandle | undefined;
          const cancel = () => {
            clearTimeout(timer);
            job?.cancel();
            job = undefined;
          };
          const start = () => {
            if (view.isDestroyed) return;
            const st = spellKey.getState(view.state);
            if (!st?.enabled) return;
            // Đang gõ dấu (IME/Unikey): đợi gõ xong.
            if (view.composing) return schedule(SPELL_DEBOUNCE_MS);
            if (cacheIgnore !== st.ignore) {
              cache.map.clear();
              cacheIgnore = st.ignore;
            }
            const doc = view.state.doc;
            const gen = spellSlices(doc, st.ignore, cache);
            const step = () => {
              job = undefined;
              if (view.isDestroyed || view.state.doc !== doc) return; // tài liệu đã đổi: update() đã hẹn lần mới
              const r = gen.next();
              if (r.done) view.dispatch(view.state.tr.setMeta(spellKey, { result: r.value }).setMeta("addToHistory", false));
              else job = onIdle(step);
            };
            job = onIdle(step);
          };
          const schedule = (delay: number) => {
            cancel();
            timer = setTimeout(start, delay);
          };
          schedule(0);
          return {
            update(v, prevState) {
              const a = spellKey.getState(v.state);
              const b = spellKey.getState(prevState);
              if (a && b && a.rev !== b.rev) schedule(0);
              else if (v.state.doc !== prevState.doc) schedule(SPELL_DEBOUNCE_MS);
            },
            destroy() {
              cancel();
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
