/**
 * Dàn trang trên màn hình soạn (chế độ trang) — cùng logic với bản PDF (wordpdf.ts):
 * - khối (đoạn, tiêu đề, mục danh sách, bảng…) không vừa phần còn lại của trang được đẩy sang trang sau bằng
 *   phần đệm (widget decoration — KHÔNG đổi tài liệu, không gọi host.changed);
 * - chú thích cuối trang của các tham chiếu nằm trong khối được in ở cuối trang chứa khối, có đường phân cách;
 *   chú thích không vừa (vùng chú thích tối đa ~60% trang) được chuyển sang trang sau với đường phân cách nối tiếp;
 * - ngắt trang (pageBreak) đưa khối kế tiếp sang đầu trang mới.
 * Đo một lần sau khi gõ (trì hoãn), đọc vị trí tất cả khối trong một lần dàn trang, chiều cao chú thích được nhớ đệm.
 * Khối cao hơn cả trang (bảng dài) không bị cắt: giữ nguyên và tràn sang trang sau như trước.
 */
import { Extension } from "@tiptap/react";
import type { Node as PMNode } from "@tiptap/pm/model";
import { Plugin, PluginKey } from "@tiptap/pm/state";
import { Decoration, DecorationSet, type EditorView } from "@tiptap/pm/view";

export interface Spacer {
  pos: number;
  h: number;
}

interface PagState {
  spacers: Spacer[];
  deco: DecorationSet;
}

export const paginationKey = new PluginKey<PagState>("tkPagination");

function build(doc: PMNode, spacers: Spacer[]): DecorationSet {
  return DecorationSet.create(
    doc,
    spacers.map((s, i) =>
      Decoration.widget(
        s.pos,
        () => {
          const el = document.createElement("div");
          el.className = "dx-pgsp";
          el.setAttribute("aria-hidden", "true");
          el.contentEditable = "false";
          el.style.height = `${s.h}px`;
          return el;
        },
        { side: -1, key: `pg${i}-${s.h}`, ignoreSelection: true },
      ),
    ),
  );
}

/** Phần đệm dàn trang (đặt qua meta `paginationKey` với mảng Spacer). */
export const Pagination = Extension.create({
  name: "tkPagination",
  addProseMirrorPlugins() {
    return [
      new Plugin<PagState>({
        key: paginationKey,
        state: {
          init: (_c, state) => ({ spacers: [], deco: DecorationSet.create(state.doc, []) }),
          apply(tr, v) {
            const next = tr.getMeta(paginationKey) as Spacer[] | undefined;
            if (next) return { spacers: next, deco: build(tr.doc, next) };
            if (!tr.docChanged || !v.spacers.length) return v;
            // Giữ phần đệm (đã ánh xạ) tới lần đo kế tiếp — tránh nhảy trang khi đang gõ.
            const spacers: Spacer[] = [];
            for (const s of v.spacers) {
              const r = tr.mapping.mapResult(s.pos, -1);
              if (!r.deleted) spacers.push({ pos: r.pos, h: s.h });
            }
            return { spacers, deco: v.deco.map(tr.mapping, tr.doc) };
          },
        },
        props: {
          decorations: (state) => paginationKey.getState(state)?.deco,
        },
      }),
    ];
  },
});

export interface Dims {
  w: number;
  h: number;
  mt: number;
  mb: number;
  ml: number;
  mr: number;
}

export interface NotePlaced {
  id: string;
  label: string;
  /** Phần tiếp theo của chú thích từ trang trước. */
  cont?: boolean;
}

export interface PageNotes {
  page: number;
  items: NotePlaced[];
  /** Chiều cao vùng chú thích (px, gồm đường phân cách). */
  height: number;
  /** Trang bắt đầu bằng chú thích chuyển tiếp (đường phân cách dài). */
  contSep: boolean;
}

export interface LayoutResult {
  pages: number;
  notes: PageNotes[];
  spacers: Spacer[];
  /** Trang của từng tham chiếu chú thích (mã → số trang, từ 1). */
  refPage: Record<string, number>;
}

interface Unit {
  pos: number;
  dom: HTMLElement;
  /** Khối sau ngắt trang. */
  forced: boolean;
  notes: { id: string; label: string }[];
}

const LIST_TYPES = new Set(["bulletList", "orderedList", "taskList", "blockquote"]);

/** Các đơn vị dàn trang theo thứ tự: khối cấp cao nhất; danh sách/trích dẫn tách theo mục con trực tiếp. */
function units(view: EditorView): Unit[] {
  const out: Unit[] = [];
  let forced = false;
  const visit = (node: PMNode, pos: number) => {
    if (LIST_TYPES.has(node.type.name) && node.childCount > 1) {
      node.forEach((child, off) => visit(child, pos + 1 + off));
      return;
    }
    if (node.type.name === "pageBreak") {
      forced = true;
      return;
    }
    const dom = view.nodeDOM(pos);
    if (!(dom instanceof HTMLElement)) return;
    const notes: Unit["notes"] = [];
    node.descendants((n) => {
      if (n.type.name === "noteRef") {
        const key = String(n.attrs.key);
        if (key.startsWith("fn:")) notes.push({ id: key.slice(3), label: String(n.attrs.label) });
      }
      return true;
    });
    out.push({ pos, dom, forced, notes });
    forced = false;
  };
  view.state.doc.forEach((node, off) => visit(node, off));
  return out;
}

export interface LayoutInput {
  view: EditorView;
  /** Phần tử trang (gốc tọa độ). */
  page: HTMLElement;
  dims: Dims;
  /** Chiều cao (px) của một chú thích khi in ở vùng chú thích; null = không có nội dung. */
  noteHeight: (id: string) => number | null;
  /** Chiều cao đường phân cách. */
  sepHeight: number;
}

/** Tính dàn trang từ vị trí hiện tại của các khối (đã trừ phần đệm cũ). */
export function computeLayout({ view, page, dims, noteHeight, sepHeight }: LayoutInput): LayoutResult {
  const st = paginationKey.getState(view.state);
  const old = st?.spacers ?? [];
  const us = units(view);
  const pr = page.getBoundingClientRect();
  const scale = page.offsetHeight ? pr.height / page.offsetHeight : 1;
  const tops = us.map((u) => {
    const r = u.dom.getBoundingClientRect();
    return { top: (r.top - pr.top) / scale, h: r.height / scale };
  });
  const { h: PH, mt, mb } = dims;
  const contentTop = (p: number) => p * PH + mt;
  const bottom = (p: number) => (p + 1) * PH - mb;
  const maxArea = (PH - mt - mb) * 0.6;
  const spacers: Spacer[] = [];
  const notes = new Map<number, PageNotes>();
  const refPage: Record<string, number> = {};
  const pageNotes = (p: number) => {
    let n = notes.get(p);
    if (!n) notes.set(p, (n = { page: p, items: [], height: 0, contSep: false }));
    return n;
  };
  let carry: NotePlaced[] = [];
  /** Đặt chú thích chuyển tiếp vào đầu trang p. */
  const flushCarry = (p: number) => {
    if (!carry.length) return;
    const pn = pageNotes(p);
    const pending = carry;
    carry = [];
    for (const c of pending) {
      const hh = noteHeight(c.id) ?? 0;
      const add = (pn.items.length ? 0 : sepHeight) + hh;
      if (pn.items.length && pn.height + add > maxArea) carry.push(c);
      else {
        pn.items.push({ ...c, cont: true });
        pn.height += add;
      }
    }
  };
  let oi = 0;
  let oldCum = 0;
  let add = 0;
  let pg = 0;
  let lastBottom = 0;
  const seen = new Set<string>();
  for (let k = 0; k < us.length; k++) {
    const u = us[k];
    while (oi < old.length && old[oi].pos <= u.pos) oldCum += old[oi++].h;
    const natural = tops[k].top - oldCum;
    const H = tops[k].h;
    let top = natural + add;
    while (top >= (pg + 1) * PH) {
      pg++;
      flushCarry(pg);
    }
    const fresh = u.notes.filter((n) => !seen.has(n.id) && noteHeight(n.id) !== null);
    const need = (p: number) => {
      const pn = notes.get(p);
      let area = pn?.height ?? 0;
      for (const n of fresh) area += (area ? 0 : sepHeight) + (noteHeight(n.id) ?? 0);
      return Math.min(area, maxArea);
    };
    const firstOnPage = top <= contentTop(pg) + 1;
    let move = false;
    if (u.forced && k > 0) move = true;
    else if (top < contentTop(pg)) {
      // Rơi vào lề trên (sau khối tràn trang): đưa xuống vùng nội dung.
      spacers.push({ pos: u.pos, h: Math.round(contentTop(pg) - top) });
      add += contentTop(pg) - top;
      top = contentTop(pg);
    } else if (!firstOnPage && top + H > bottom(pg) - need(pg)) move = true;
    if (move) {
      pg++;
      flushCarry(pg);
      const sp = contentTop(pg) - top;
      if (sp > 0) {
        spacers.push({ pos: u.pos, h: Math.round(sp) });
        add += sp;
        top = contentTop(pg);
      }
    }
    // Chú thích của khối: trên trang chứa khối (vừa vùng tối đa), phần còn lại chuyển trang sau.
    for (const n of fresh) {
      seen.add(n.id);
      refPage[n.id] = pg + 1;
      const pn = pageNotes(pg);
      const hh = noteHeight(n.id) ?? 0;
      const a = (pn.items.length ? 0 : sepHeight) + hh;
      if (!carry.length && (pn.height + a <= maxArea || !pn.items.length)) {
        pn.items.push({ id: n.id, label: n.label });
        pn.height += a;
      } else carry.push({ id: n.id, label: n.label });
    }
    lastBottom = Math.max(lastBottom, top + H);
  }
  let pages = Math.max(1, Math.floor(Math.max(0, lastBottom - 1) / PH) + 1);
  while (carry.length) {
    flushCarry(pages);
    pages++;
    if (pages > 5000) break;
  }
  for (const p of notes.keys()) pages = Math.max(pages, p + 1);
  return { pages, notes: [...notes.values()].filter((n) => n.items.length).sort((a, b) => a.page - b.page), spacers, refPage };
}

/** Hai danh sách phần đệm giống nhau (sai số 1px) — khỏi cập nhật để không lặp đo/dàn. */
export function sameSpacers(a: Spacer[], b: Spacer[]): boolean {
  return a.length === b.length && a.every((s, i) => s.pos === b[i].pos && Math.abs(s.h - b[i].h) <= 1);
}
