/**
 * Dàn trang trên màn hình soạn (chế độ trang) — cùng quy tắc với bản PDF (wordpdf.ts):
 * - khối không vừa phần còn lại của trang được đẩy sang trang sau bằng phần đệm (widget decoration — KHÔNG đổi tài
 *   liệu, không gọi host.changed, không vào lịch sử hoàn tác, không ra getHTML/sao chép/tìm kiếm/đếm từ);
 * - đoạn văn vắt qua cuối trang hoặc chạm vùng chú thích được **tách theo dòng**: các dòng vừa trang ở lại, phần đệm
 *   nội dòng (inline-block rộng 100%) đặt ở đầu dòng đầu tiên không vừa đẩy các dòng còn lại sang trang sau. Đoạn ngắn
 *   vẫn đẩy nguyên đoạn khi chỉ vừa < 2 dòng (cuối trang) hoặc < 3 dòng (chạm vùng chú thích, như PDF); giữ ≥ 2 dòng
 *   mỗi phía (mồ côi/góa) khi được;
 * - bảng dài được ngắt giữa các hàng (phần đệm là một hàng trống); hàng tiêu đề (hàng đầu toàn ô tiêu đề — w:tblHeader
 *   khi lưu) được lặp lại ở đầu trang sau (bản sao chỉ để xem, không sửa được);
 * - khối không tách được mà cao hơn trang: chú thích của các trang nó phủ được dời xuống sau khối (không chồng chữ);
 * - chú thích cuối trang của các tham chiếu được in ở cuối trang chứa tham chiếu (vùng ≤ 60 % trang), phần không vừa
 *   nối sang trang sau; ngắt trang (pageBreak) đưa khối kế tiếp sang đầu trang mới;
 * - đánh số chú thích lại mỗi trang (footnotePr/numRestart = eachPage): nhãn hiển thị qua node decoration.
 * Đo một lần sau khi gõ (trì hoãn), đọc vị trí mọi khối trong một lượt; số đo dòng/hàng nhớ theo nút ProseMirror (bất
 * biến) nên lần dàn sau chỉ đo lại khối vừa sửa.
 */
import { Extension } from "@tiptap/react";
import { DOMSerializer, type Node as PMNode } from "@tiptap/pm/model";
import { Plugin, PluginKey, TextSelection } from "@tiptap/pm/state";
import { Decoration, DecorationSet, type EditorView } from "@tiptap/pm/view";

export type SpacerKind = "block" | "line" | "row";

export interface Spacer {
  pos: number;
  /** Chiều cao khoảng trống (px). */
  h: number;
  /** block (mặc định): giữa hai khối; line: đầu một dòng trong đoạn; row: trước một hàng bảng. */
  kind?: SpacerKind;
  /** Bảng: lặp hàng tiêu đề (vị trí hàng tiêu đề trong tài liệu, chiều cao px) ngay sau khoảng trống. */
  rep?: { pos: number; h: number };
}

/** Độ dời thật của một phần đệm (khoảng trống + hàng tiêu đề lặp lại). */
export const spacerEffect = (s: Spacer): number => s.h + (s.rep?.h ?? 0);

interface PagMeta {
  spacers: Spacer[];
  /** Nhãn hiển thị của tham chiếu chú thích (mã → nhãn) khi đánh số lại mỗi trang. */
  labels?: Record<string, string>;
}

export interface PagState {
  spacers: Spacer[];
  labels: Record<string, string>;
  deco: DecorationSet;
}

export const paginationKey = new PluginKey<PagState>("tkPagination");

/** Phần đệm nội dòng thấp hơn mức này hiển thị dạng khối (độ dời chính xác; dòng cuối phần trên không căn đều). */
const LINE_BLOCK_BELOW = 32;

/** Số hiệu ổn định cho một nút ProseMirror (bất biến): nút đổi nội dung → nút mới → số hiệu mới. */
const nodeIds = new WeakMap<PMNode, number>();
let nextNodeId = 1;
function nodeId(n: PMNode | null | undefined): number {
  if (!n) return 0;
  let id = nodeIds.get(n);
  if (id === undefined) nodeIds.set(n, (id = nextNodeId++));
  return id;
}

/** Bảng chứa hàng ở vị trí `pos` (vị trí ngay trước hàng). */
function tableAt(doc: PMNode, pos: number): PMNode | null {
  try {
    const t = doc.resolve(pos).parent;
    return t.type.name === "table" ? t : null;
  } catch {
    return null;
  }
}

/** Chữ ký của phần đệm hàng: hàng đầu của bảng (số cột) + hàng tiêu đề lặp lại — đổi thì vẽ lại bản sao. */
function rowSig(doc: PMNode, s: Spacer): string {
  const t = tableAt(doc, s.pos);
  let rep: PMNode | null = null;
  if (s.rep) {
    try {
      rep = doc.nodeAt(s.rep.pos);
    } catch {
      rep = null;
    }
  }
  return `${nodeId(t?.firstChild)}/${nodeId(rep)}`;
}

function spacerDom(view: EditorView, s: Spacer, getPos: () => number | undefined): HTMLElement {
  const kind = s.kind ?? "block";
  const eff = spacerEffect(s);
  if (kind === "row") {
    const tr = document.createElement("tr");
    tr.className = "dx-pgsp is-row";
    tr.setAttribute("aria-hidden", "true");
    tr.dataset.h = String(eff);
    const td = document.createElement("td");
    td.className = "dx-pgsp-cell";
    const gap = document.createElement("div");
    gap.style.height = `${s.h}px`;
    td.appendChild(gap);
    tr.appendChild(td);
    // Vị trí hiện tại của widget (đã ánh xạ qua các lần sửa) — không dùng vị trí lúc tạo.
    let pos = s.pos;
    try {
      pos = getPos() ?? s.pos;
    } catch {
      pos = s.pos;
    }
    // Đúng số cột của bảng (colspan quá lớn làm bảng bố cục cố định sinh cột ảo).
    let cols = 0;
    const doc = view.state.doc;
    const tbl = tableAt(doc, pos);
    tbl?.firstChild?.forEach((c) => (cols += Number(c.attrs.colspan) || 1));
    td.colSpan = Math.max(1, cols || 1);
    if (!s.rep || !tbl) return tr;
    try {
      // Hàng tiêu đề = hàng đầu của chính bảng này (vị trí lưu có thể đã cũ).
      const $t = doc.resolve(pos);
      const tablePos = $t.before();
      const row = tbl.firstChild;
      if (!row || row.type.name !== "tableRow") return tr;
      // Bản sao hàng tiêu đề (chỉ xem): cùng bố cục cột với bảng gốc.
      const t = document.createElement("table");
      t.className = "dx-pgrep";
      const live = view.nodeDOM(tablePos) as HTMLElement | null;
      const cg = live?.querySelector?.("colgroup");
      if (cg) t.appendChild(cg.cloneNode(true));
      const tb = document.createElement("tbody");
      const clone = DOMSerializer.fromSchema(view.state.schema).serializeNode(row) as HTMLElement;
      // Bản sao không mang mã khối (data-tk-id) của hàng gốc.
      clone.querySelectorAll?.("[data-tk-id]").forEach((e) => e.removeAttribute("data-tk-id"));
      tb.appendChild(clone);
      t.appendChild(tb);
      td.appendChild(t);
    } catch {
      /* vị trí không còn hợp lệ: chỉ khoảng trống, lượt dàn trang sau vẽ lại */
    }
    return tr;
  }
  if (kind === "line") {
    const el = document.createElement("span");
    el.className = s.h < LINE_BLOCK_BELOW ? "dx-pgsp is-line is-blk" : "dx-pgsp is-line";
    el.setAttribute("aria-hidden", "true");
    el.dataset.h = String(eff);
    el.style.height = `${s.h}px`;
    return el;
  }
  const el = document.createElement("div");
  el.className = "dx-pgsp";
  el.setAttribute("aria-hidden", "true");
  el.dataset.h = String(eff);
  el.style.height = `${s.h}px`;
  return el;
}

/** Trang trí của một phần đệm. spec.tkSp giữ phần đệm (danh sách phần đệm luôn suy ra từ trang trí — không lệch nhau). */
function spacerDeco(doc: PMNode, s: Spacer): Decoration {
  // Khối đẩy sang trang: đệm trên (padding-top) của chính khối — không thêm phần tử không sửa được vào vùng soạn
  // (hàng trăm “đảo” contenteditable=false làm mỗi lần gõ chậm hơn ~25 ms ở tài liệu 400 trang).
  const n = (s.kind ?? "block") === "block" ? doc.nodeAt(s.pos) : null;
  if (n && n.isBlock) return Decoration.node(s.pos, s.pos + n.nodeSize, { class: "dx-pgpad", style: `padding-top:${s.h}px`, "data-pgh": String(s.h) }, { tkSpacer: true, tkSp: s });
  const sig = (s.kind ?? "block") === "row" ? rowSig(doc, s) : "";
  return Decoration.widget(s.pos, (view, getPos) => spacerDom(view, s, getPos), {
    side: -1,
    // Khóa gồm chữ ký nội dung (hàng tiêu đề, số cột): đổi thì ProseMirror vẽ lại thay vì dùng lại DOM cũ.
    key: `pg-${s.kind ?? "b"}-${s.h}-${s.rep ? s.rep.h : ""}-${sig}`,
    ignoreSelection: true,
    tkSpacer: true,
    tkSp: s,
    tkSig: sig,
  });
}

function build(doc: PMNode, spacers: Spacer[], labels: Record<string, string>): DecorationSet {
  const decos: Decoration[] = spacers.map((s) => spacerDeco(doc, s));
  if (Object.keys(labels).length)
    doc.descendants((n, pos) => {
      if (n.type.name === "noteRef") {
        const key = String(n.attrs.key);
        const lab = key.startsWith("fn:") ? labels[key.slice(3)] : undefined;
        if (lab !== undefined && lab !== String(n.attrs.label)) decos.push(Decoration.node(pos, pos + n.nodeSize, {}, { tkLabel: lab }));
      }
      return !n.isTextblock || n.childCount > 0;
    });
  return DecorationSet.create(doc, decos);
}

/**
 * Ánh xạ phần đệm qua một giao dịch sửa tài liệu. Danh sách phần đệm được suy ra từ chính các trang trí đã ánh xạ
 * (không ánh xạ riêng — hai cách ánh xạ lệch nhau khi Enter đầu đoạn bị đẩy, xóa đoạn, chèn khối đúng vị trí):
 * đệm trên không còn phủ đúng một khối bị bỏ; phần đệm hàng có bảng/hàng tiêu đề đổi được vẽ lại.
 */
export function mapPagination(v: PagState, tr: { mapping: import("@tiptap/pm/transform").Mapping; doc: PMNode }): PagState {
  let deco = v.deco.map(tr.mapping, tr.doc);
  const drop: Decoration[] = [];
  const redo: Spacer[] = [];
  const spacers: Spacer[] = [];
  for (const d of deco.find()) {
    const sp = (d.spec as { tkSp?: Spacer }).tkSp;
    if (!sp) continue;
    let s: Spacer = { ...sp, pos: d.from };
    if (s.rep) {
      const r = tr.mapping.mapResult(s.rep.pos, 1);
      s = r.deleted ? { pos: s.pos, h: s.h, ...(s.kind ? { kind: s.kind } : {}) } : { ...s, rep: { pos: r.pos, h: s.rep.h } };
    }
    if (d.from < d.to) {
      const n = tr.doc.nodeAt(d.from);
      if (!n || d.from + n.nodeSize !== d.to) {
        drop.push(d);
        continue;
      }
    } else if ((s.kind ?? "block") === "row" && rowSig(tr.doc, s) !== (d.spec as { tkSig?: string }).tkSig) {
      drop.push(d);
      redo.push(s);
    }
    spacers.push(s);
  }
  if (drop.length) deco = deco.remove(drop);
  if (redo.length) deco = deco.add(tr.doc, redo.map((s) => spacerDeco(tr.doc, s)));
  spacers.sort((a, b) => a.pos - b.pos);
  return { spacers, labels: v.labels, deco };
}

/** Phần đệm dàn trang (đặt qua meta `paginationKey` với { spacers, labels }). */
export const Pagination = Extension.create({
  name: "tkPagination",
  addProseMirrorPlugins() {
    return [
      new Plugin<PagState>({
        key: paginationKey,
        state: {
          init: (_c, state) => ({ spacers: [], labels: {}, deco: DecorationSet.create(state.doc, []) }),
          apply(tr, v) {
            const next = tr.getMeta(paginationKey) as PagMeta | Spacer[] | undefined;
            if (next) {
              const m = Array.isArray(next) ? { spacers: next } : next;
              const labels = m.labels ?? v.labels;
              return { spacers: m.spacers, labels, deco: build(tr.doc, m.spacers, labels) };
            }
            if (!tr.docChanged || (!v.spacers.length && !Object.keys(v.labels).length)) return v;
            // Giữ phần đệm (đã ánh xạ) tới lần đo kế tiếp — tránh nhảy trang khi đang gõ.
            return mapPagination(v, tr);
          },
        },
        props: {
          decorations: (state) => paginationKey.getState(state)?.deco,
          handleKeyDown: (view, e) => (e.key === "ArrowDown" || e.key === "ArrowUp") && !e.isComposing && !e.ctrlKey && !e.metaKey && !e.altKey && crossLineSpacer(view, e.key === "ArrowDown", e.shiftKey),
        },
      }),
    ];
  },
});

/**
 * Mũi tên lên/xuống qua phần đệm nội dòng (đoạn tách sang trang): trình duyệt không tự đưa con trỏ qua khối
 * không sửa được rộng 100% → tự chọn vị trí trên dòng bên kia gần nhất theo chiều ngang. false = để mặc định.
 */
export function crossLineSpacer(view: EditorView, down: boolean, extend: boolean): boolean {
  const st = paginationKey.getState(view.state);
  const sel = view.state.selection;
  if (!st || !(sel instanceof TextSelection)) return false;
  const head = sel.head;
  const $h = sel.$head;
  const start = $h.start();
  const end = $h.end();
  const lines = st.spacers.filter((s) => s.kind === "line" && s.pos > start && s.pos < end);
  if (!lines.length) return false;
  let cur;
  try {
    cur = view.coordsAtPos(head, down ? -1 : 1);
  } catch {
    return false;
  }
  const same = (a: { top: number; bottom: number }, b: { top: number; bottom: number }) => Math.min(a.bottom, b.bottom) - Math.max(a.top, b.top) > Math.min(a.bottom - a.top, b.bottom - b.top) * 0.5;
  for (const s of lines) {
    try {
      // Ký tự cuối dòng trước phần đệm (coordsAtPos(pos, -1) trả về chính khối phần đệm).
      const before = view.coordsAtPos(s.pos - 1, 1);
      const after = view.coordsAtPos(s.pos, 1); // đầu dòng sau phần đệm
      if (down ? !(head <= s.pos && same(cur, before) && !same(cur, after)) : !(head >= s.pos && same(cur, after))) continue;
      // Quét dòng bên kia, chọn vị trí gần cột hiện tại nhất.
      const row = down ? after : before;
      let best = s.pos;
      let bestD = Infinity;
      for (let i = down ? 0 : 1; i < 400; i++) {
        const p = down ? s.pos + i : s.pos - i;
        if (p < start || p > end) break;
        const c = view.coordsAtPos(p, down ? 1 : -1);
        if (!same(c, row)) break;
        const d = Math.abs(c.left - cur.left);
        if (d < bestD) {
          bestD = d;
          best = p;
        }
      }
      const anchor = extend ? sel.anchor : best;
      view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, anchor, best)).scrollIntoView());
      return true;
    } catch {
      return false;
    }
  }
  return false;
}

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
  /** Thứ tự tham chiếu chú thích trong tài liệu (mã). */
  order: string[];
  /** Số đoạn được tách theo dòng / bảng được ngắt giữa các hàng. */
  splits: { lines: number; rows: number };
}

/* ------------------------------ phần thuần (kiểm thử được) ------------------------------ */

/** Một dòng (đoạn) hoặc một hàng (bảng): tọa độ tương đối với đỉnh khối, chưa có phần đệm. */
export interface Part {
  top: number;
  bottom: number;
  /** Mã chú thích có tham chiếu nằm trong phần này. */
  notes: string[];
}

export interface PageGeom {
  /** Chiều cao trang, lề trên, lề dưới (px). */
  PH: number;
  mt: number;
  mb: number;
}

/** Trạng thái chú thích theo trang mà bộ tách cần (do computeLayout cung cấp). */
export interface Pager {
  /** Chiều cao vùng chú thích của trang p nếu thêm các chú thích `ids`. */
  need(p: number, ids: string[]): number;
  /** Đặt chú thích `ids` lên trang p. */
  place(p: number, ids: string[]): void;
  /** Bắt đầu trang p (đặt chú thích chuyển tiếp). */
  enter(p: number): void;
}

export interface SplitOpts {
  kind: "lines" | "rows";
  /** Đẩy nguyên khối sang trang sau được (khối không ở đầu trang, không cao hơn trang). */
  canMove: boolean;
  /** Bảng: số hàng tiêu đề ở đầu (không tính là “vừa trang” khi đứng một mình). */
  headerRows?: number;
  /** Bảng: chiều cao hàng tiêu đề lặp lại ở đầu mỗi trang sau (px). */
  repeat?: number;
}

export interface SplitBreak {
  /** Chỉ số phần đầu tiên sang trang mới. */
  index: number;
  /** Khoảng trống (px) đặt trước phần đó. */
  gap: number;
  /** Trang mới (từ 0). */
  page: number;
  /** Có lặp hàng tiêu đề sau khoảng trống. */
  rep: boolean;
}

export interface SplitPlan {
  breaks: SplitBreak[];
  /** Trang chứa phần cuối. */
  page: number;
  /** Đáy khối sau khi tách (tọa độ trang soạn, px). */
  bottom: number;
}

/** Số dòng tối thiểu ở lại trang khi đoạn chạm vùng chú thích (PDF: 48 pt ≈ 3 dòng) / chạm cuối trang (mồ côi). */
export const MIN_LINES_NOTES = 3;
export const MIN_LINES_PAGE = 2;
/** Số dòng tối thiểu sang trang sau (góa). */
export const MIN_WIDOW = 2;

/**
 * Tách khối (dòng của đoạn / hàng của bảng) qua các trang. `top`: đỉnh khối trên trang soạn; `page`: trang chứa đỉnh.
 * Trả về null khi không nên tách (đẩy nguyên khối hoặc để tràn như trước) — khi đó `pager` chưa bị đổi.
 */
export function planSplit(parts: Part[], H: number, top: number, page: number, g: PageGeom, pager: Pager, o: SplitOpts): SplitPlan | null {
  const n = parts.length;
  if (n < 2) return null;
  const contentTop = (p: number) => p * g.PH + g.mt;
  const bottom = (p: number) => (p + 1) * g.PH - g.mb;
  const idsOf = (a: number, b: number) => parts.slice(a, b).flatMap((x) => x.notes);
  const breaks: SplitBreak[] = [];
  let s = 0;
  let cur = top;
  let p = page;
  for (let guard = 0; guard < 100000; guard++) {
    const base = s === 0 ? 0 : parts[s].top;
    const all = idsOf(s, n);
    if (cur + H - base <= bottom(p) - pager.need(p, all) + 0.5) {
      pager.place(p, all);
      return { breaks, page: p, bottom: cur + H - base };
    }
    let m = 0;
    const acc: string[] = [];
    while (s + m < n) {
      const nx = acc.concat(parts[s + m].notes);
      const b = s + m === n - 1 ? H : parts[s + m].bottom;
      if (cur + b - base > bottom(p) - pager.need(p, nx) + 0.5) break;
      acc.push(...parts[s + m].notes);
      m++;
    }
    if (s + m >= n) {
      pager.place(p, all);
      return { breaks, page: p, bottom: cur + H - base };
    }
    const first = s === 0;
    const movable = first && o.canMove;
    const fit = m;
    if (o.kind === "lines") {
      const rem = n - s;
      // Phần tiếp theo không vừa vì vùng chú thích (không có chú thích thì vừa) → ngưỡng như PDF.
      const nb = s + m === n - 1 ? H : parts[s + m].bottom;
      const notesHit = cur + nb - base <= bottom(p) + 0.5;
      if (rem - m < MIN_WIDOW) m = rem - MIN_WIDOW;
      if (movable) {
        if (m < (notesHit ? MIN_LINES_NOTES : MIN_LINES_PAGE)) return null;
      } else if (m < 1) {
        m = fit;
        if (m < 1) {
          if (first) return null;
          m = 1;
        }
      }
    } else {
      const hdr = first ? (o.headerRows ?? 0) : 0;
      if (m <= hdr) {
        if (first) return null;
        m = Math.max(1, m);
      }
    }
    const k = s + m;
    pager.place(p, idsOf(s, k));
    const at = cur + parts[k].top - base;
    p++;
    pager.enter(p);
    const rep = o.kind === "rows" && !!o.repeat && k > (o.headerRows ?? 0);
    const gap = Math.max(0, contentTop(p) - at);
    breaks.push({ index: k, gap: Math.round(gap), page: p, rep });
    cur = Math.max(contentTop(p), at) + (rep ? (o.repeat ?? 0) : 0);
    s = k;
  }
  return null;
}

/** Gom các hình chữ nhật (thứ tự tài liệu) thành dòng: dòng mới khi không chồng theo chiều dọc với dòng đang gom. */
export function groupLines<T extends { top: number; bottom: number }>(rects: T[]): { top: number; bottom: number; first: T }[] {
  const lines: { top: number; bottom: number; first: T }[] = [];
  for (const r of rects) {
    if (r.bottom - r.top <= 0) continue;
    const cur = lines[lines.length - 1];
    const overlap = cur ? Math.min(cur.bottom, r.bottom) - Math.max(cur.top, r.top) : -1;
    if (cur && overlap > Math.min(cur.bottom - cur.top, r.bottom - r.top) * 0.3) {
      cur.top = Math.min(cur.top, r.top);
      cur.bottom = Math.max(cur.bottom, r.bottom);
    } else lines.push({ top: r.top, bottom: r.bottom, first: r });
  }
  return lines;
}

/**
 * Hộp dòng từ hộp chữ: ranh giới giữa hai dòng là trung điểm khoảng hở (chữ nằm giữa hộp dòng — nửa khoảng cách dòng
 * mỗi bên); dòng đầu bắt đầu ở 0, dòng cuối kết thúc ở `H`.
 */
export function lineBoxes(text: { top: number; bottom: number }[], H: number): { top: number; bottom: number }[] {
  return text.map((t, i) => ({
    top: i === 0 ? 0 : (text[i - 1].bottom + t.top) / 2,
    bottom: i === text.length - 1 ? Math.max(H, t.bottom) : (t.bottom + text[i + 1].top) / 2,
  }));
}

/** Nhãn chú thích khi đánh số lại mỗi trang: đếm theo trang của tham chiếu (dấu tùy chỉnh không chiếm số). */
export function pageLabels(order: string[], refPage: Record<string, number>, fmt: (n: number) => string, custom: Record<string, string> = {}): Record<string, string> {
  const counter = new Map<number, number>();
  const out: Record<string, string> = {};
  for (const id of order) {
    if (custom[id] !== undefined) continue;
    const pg = refPage[id] ?? 0;
    const k = (counter.get(pg) ?? 0) + 1;
    counter.set(pg, k);
    out[id] = fmt(k);
  }
  return out;
}

/* ------------------------------------ đo trên DOM ------------------------------------ */

interface NoteAt {
  id: string;
  label: string;
  /** Vị trí tham chiếu tương đối với vị trí khối. */
  off: number;
}

type UnitKind = "lines" | "rows" | "other";

interface Unit {
  pos: number;
  node: PMNode;
  dom: HTMLElement;
  /** Khối sau ngắt trang. */
  forced: boolean;
  notes: NoteAt[];
  kind: UnitKind;
}

/** Số đo dòng/hàng của một khối (tương đối với đỉnh khối, không có phần đệm). */
interface Measured {
  parts: Part[];
  H: number;
  /** Dòng → vị trí đầu dòng tương đối với vị trí khối (đã tính). */
  starts: Map<number, number>;
  /** Ranh giới đo được giữa dòng k-1 và k (để tìm đầu dòng). */
  bounds: number[];
  /** Hàng tiêu đề (bảng). */
  headerRows: number;
  /** Bề rộng khối lúc đo (px) — khối giữ nguyên nút nhưng đổi bề rộng (vào/ra trích dẫn, thụt lề cha) phải đo lại. */
  w?: number;
}

/**
 * Số đo trong bộ nhớ đệm còn dùng được: cùng bề rộng (±0,5 px) và cùng chiều cao tự nhiên (±2 px). Nút ProseMirror
 * được dùng lại nguyên vẹn khi bọc/bỏ bọc khối cha (setBlockquote, lift…) dù dòng đã ngắt khác.
 */
export function measuredValid(m: { w?: number; H: number }, w: number, H: number): boolean {
  return m.w !== undefined && Math.abs(m.w - w) <= 0.5 && Math.abs(m.H - H) <= 2;
}

/** Bộ nhớ đệm số đo theo nút (nút ProseMirror bất biến: khối không sửa giữ nguyên số đo). Xóa khi khổ trang/phông đổi. */
export interface LayoutCache {
  measured: WeakMap<PMNode, Measured>;
  notes: WeakMap<PMNode, NoteAt[]>;
}
export const newLayoutCache = (): LayoutCache => ({ measured: new WeakMap(), notes: new WeakMap() });

const LIST_TYPES = new Set(["bulletList", "orderedList", "taskList", "blockquote"]);
const LINE_TYPES = new Set(["paragraph", "listItem", "taskItem", "codeBlock"]);

function notesOf(node: PMNode, cache: LayoutCache): NoteAt[] {
  let n = cache.notes.get(node);
  if (n) return n;
  n = [];
  const out = n;
  node.descendants((c, off) => {
    if (c.type.name === "noteRef") {
      const key = String(c.attrs.key);
      if (key.startsWith("fn:")) out.push({ id: key.slice(3), label: String(c.attrs.label), off: off + 1 });
    }
    return true;
  });
  cache.notes.set(node, out);
  return out;
}

/** Mô tả nút của ProseMirror (API nội bộ, ổn định): duyệt thẳng thay vì `nodeDOM(pos)` (tìm tuyến tính mỗi lần → O(n²)). */
interface ViewDesc {
  node?: PMNode | null;
  dom: Node;
  children: ViewDesc[];
  size: number;
  border: number;
  widget?: unknown;
}

/** Các đơn vị dàn trang theo thứ tự: khối cấp cao nhất; danh sách/trích dẫn tách theo mục con trực tiếp. */
function units(view: EditorView, cache: LayoutCache): Unit[] {
  const out: Unit[] = [];
  let forced = false;
  const visit = (node: PMNode, pos: number, desc: ViewDesc | null) => {
    if (LIST_TYPES.has(node.type.name) && node.childCount > 1) {
      const kids = desc ? desc.children.filter((d) => d.node && !d.widget) : null;
      const byDesc = kids && kids.length === node.childCount;
      node.forEach((child, off, i) => visit(child, pos + 1 + off, byDesc ? kids[i] : null));
      return;
    }
    if (node.type.name === "pageBreak") {
      forced = true;
      return;
    }
    const dom = desc && desc.node === node ? desc.dom : view.nodeDOM(pos);
    if (!(dom instanceof HTMLElement)) return;
    const kind: UnitKind = node.type.name === "table" ? "rows" : LINE_TYPES.has(node.type.name) && node.textContent.length > 0 ? "lines" : "other";
    out.push({ pos, node, dom, forced, notes: notesOf(node, cache), kind });
    forced = false;
  };
  const root = (view as unknown as { docView?: ViewDesc }).docView;
  const top = root ? root.children.filter((d) => d.node && !d.widget) : null;
  const ok = !!top && top.length === view.state.doc.childCount;
  view.state.doc.forEach((node, off, i) => visit(node, off, ok ? top![i] : null));
  return out;
}

const MEASURE_CLASS = "tk-pgmeasure";

interface Piece {
  top: number;
  bottom: number;
  node: Node;
  /** Chỉ số mảnh (một nút chữ vắt qua nhiều dòng có nhiều mảnh). */
  frag: number;
}

/** Mảnh chữ / phần tử nội dòng nguyên khối trong khối (thứ tự tài liệu), tọa độ tương đối `origin`. */
function pieces(dom: HTMLElement, origin: number, scale: number): Piece[] {
  const out: Piece[] = [];
  const range = document.createRange();
  const walk = (el: Node) => {
    for (let c = el.firstChild; c; c = c.nextSibling) {
      if (c.nodeType === 3) {
        if (!c.nodeValue) continue;
        range.selectNodeContents(c);
        const rs = range.getClientRects();
        for (let i = 0; i < rs.length; i++) out.push({ top: (rs[i].top - origin) / scale, bottom: (rs[i].bottom - origin) / scale, node: c, frag: i });
      } else if (c instanceof HTMLElement) {
        if (c.classList.contains("dx-pgsp") || c.classList.contains("ProseMirror-separator") || c.classList.contains("ProseMirror-trailingBreak")) continue;
        if (c.tagName === "IMG" || c.contentEditable === "false") {
          const r = c.getBoundingClientRect();
          if (r.height > 0) out.push({ top: (r.top - origin) / scale, bottom: (r.bottom - origin) / scale, node: c, frag: 0 });
        } else walk(c);
      }
    }
  };
  walk(dom);
  return out;
}

/** Ẩn phần đệm bên trong khối khi đo (dòng/hàng ở vị trí tự nhiên). */
function natural<T>(dom: HTMLElement, f: () => T): T {
  const has = dom.classList.contains("dx-pgpad") || !!dom.querySelector(".dx-pgsp, .dx-pgpad");
  if (!has) return f();
  dom.classList.add(MEASURE_CLASS);
  try {
    return f();
  } finally {
    dom.classList.remove(MEASURE_CLASS);
  }
}

function measureLines(view: EditorView, u: Unit, scale: number): Measured | null {
  const r0 = u.dom.getBoundingClientRect();
  const H = r0.height / scale;
  const ps = pieces(u.dom, r0.top, scale);
  const groups = groupLines(ps);
  if (groups.length < 2) return null;
  const boxes = lineBoxes(groups, H);
  const parts: Part[] = boxes.map((b) => ({ top: b.top, bottom: b.bottom, notes: [] }));
  for (const n of u.notes) {
    const el = view.nodeDOM(u.pos + n.off);
    if (!(el instanceof HTMLElement)) continue;
    const r = el.getBoundingClientRect();
    const y = ((r.top + r.bottom) / 2 - r0.top) / scale;
    let k = 0;
    while (k + 1 < parts.length && parts[k + 1].top <= y) k++;
    parts[k].notes.push(n.id);
  }
  const m: Measured = { parts, H, starts: new Map(), bounds: boxes.map((b) => b.top), headerRows: 0 };
  // Đầu dòng: nút + độ lệch (giữ tham chiếu tới mảnh đầu để tìm vị trí khi cần).
  (m as Measured & { firsts: Piece[] }).firsts = groups.map((gr) => gr.first);
  return m;
}

/** Điểm ngắt: vị trí tương đối với khối; `block`: ngắt trước một đoạn (mục danh sách nhiều đoạn) → phần đệm khối. */
interface BreakAt {
  off: number;
  block: boolean;
}

/** Vị trí đầu dòng k — DOM phải đang ở trạng thái tự nhiên (natural). null: không xác định được (DOM đã vẽ lại…). */
function lineStart(view: EditorView, u: Unit, m: Measured, k: number, scale: number): BreakAt | null {
  const cached = m.starts.get(k);
  if (cached !== undefined) return cached < 0 ? { off: -cached, block: true } : { off: cached, block: false };
  const first = (m as Measured & { firsts?: Piece[] }).firsts?.[k];
  if (!first || !first.node.isConnected || !u.dom.contains(first.node)) return null;
  let pos: number | null = null;
  try {
    if (first.node.nodeType === 3) {
      const text = first.node as Text;
      let off = 0;
      if (first.frag > 0) {
        // Ký tự đầu tiên nằm dưới ranh giới dòng k-1 / k (tìm nhị phân theo vị trí ký tự).
        const r0 = u.dom.getBoundingClientRect().top;
        const limit = m.bounds[k];
        const range = document.createRange();
        const midY = (o: number) => {
          range.setStart(text, o);
          range.setEnd(text, o + 1);
          const r = range.getBoundingClientRect();
          return ((r.top + r.bottom) / 2 - r0) / scale;
        };
        let lo = 0;
        let hi = text.length - 1;
        while (lo < hi) {
          const mid = (lo + hi) >> 1;
          if (midY(mid) > limit) hi = mid;
          else lo = mid + 1;
        }
        off = lo;
        const c = text.data.charCodeAt(off);
        if (off > 0 && c >= 0xdc00 && c <= 0xdfff) off--;
      }
      pos = view.posAtDOM(text, off);
    } else {
      const el = first.node as HTMLElement;
      const parent = el.parentNode;
      if (parent) pos = view.posAtDOM(parent, Array.prototype.indexOf.call(parent.childNodes, el));
    }
  } catch {
    pos = null;
  }
  if (pos === null || pos <= u.pos || pos >= u.pos + u.node.nodeSize) return null;
  const $p = view.state.doc.resolve(pos);
  if (!$p.parent.inlineContent) return null;
  if ($p.parentOffset === 0) {
    // Dòng đầu của một đoạn con (mục danh sách nhiều đoạn): ngắt trước đoạn đó.
    const before = $p.before();
    if (before <= u.pos) return null;
    m.starts.set(k, -(before - u.pos));
    return { off: before - u.pos, block: true };
  }
  m.starts.set(k, pos - u.pos);
  return { off: pos - u.pos, block: false };
}

/**
 * Nhóm hàng không tách được (ô gộp dọc — rowspan): trả về chỉ số hàng bắt đầu mỗi nhóm. Chỉ ngắt trang ở ranh giới
 * nhóm — phần đệm (một hàng) chèn giữa nhóm sẽ bị ô gộp phủ lên và làm lệch cột.
 */
export function rowGroups(table: PMNode): number[] {
  const starts: number[] = [];
  let cover = 0; // hàng cuối (loại trừ) mà ô gộp dọc từ các hàng trước còn phủ
  table.forEach((row, _off, i) => {
    if (i >= cover) starts.push(i);
    row.forEach((c) => {
      const rs = Math.max(1, Number(c.attrs.rowspan) || 1);
      cover = Math.max(cover, i + rs);
    });
  });
  return starts;
}

function measureRows(u: Unit, scale: number): Measured | null {
  const table = u.dom.tagName === "TABLE" ? u.dom : u.dom.querySelector("table");
  if (!table) return null;
  const r0 = u.dom.getBoundingClientRect();
  const H = r0.height / scale;
  const trs = [...table.querySelectorAll(":scope > tbody > tr, :scope > thead > tr, :scope > tr")].filter((t) => !t.classList.contains("dx-pgsp")) as HTMLElement[];
  if (trs.length !== u.node.childCount || trs.length < 2) return null;
  const rows = trs.map((t) => {
    const r = t.getBoundingClientRect();
    return { top: (r.top - r0.top) / scale, bottom: (r.bottom - r0.top) / scale };
  });
  const offs: number[] = [];
  const ends: number[] = [];
  u.node.forEach((row, off) => {
    offs.push(off + 1);
    ends.push(off + 1 + row.nodeSize);
  });
  // Mỗi phần = một nhóm hàng (ô gộp dọc giữ nguyên nhóm trên một trang).
  const gs = rowGroups(u.node);
  if (gs.length < 2) return null;
  const parts: Part[] = [];
  const starts = new Map<number, number>();
  gs.forEach((g, k) => {
    const last = (gs[k + 1] ?? rows.length) - 1;
    starts.set(k, offs[g]);
    const notes: string[] = [];
    for (const n of u.notes) if (n.off > offs[g] && n.off < ends[last]) notes.push(n.id);
    parts.push({ top: rows[g].top, bottom: rows[last].bottom, notes });
  });
  let headerRows = 0;
  const r1 = u.node.firstChild;
  // Hàng tiêu đề lặp lại: một hàng toàn ô tiêu đề, không gộp dọc xuống hàng dưới.
  if (gs[1] === 1 && r1 && r1.childCount && Array.from({ length: r1.childCount }, (_, i) => r1.child(i)).every((c) => c.type.name === "tableHeader")) headerRows = 1;
  return { parts, H, starts, bounds: parts.map((p) => p.top), headerRows };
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
  /** Bộ nhớ đệm số đo (giữa các lần dàn trang). */
  cache?: LayoutCache;
}

/** Tính dàn trang từ vị trí hiện tại của các khối (đã trừ phần đệm cũ). */
export function computeLayout({ view, page, dims, noteHeight, sepHeight, cache = newLayoutCache() }: LayoutInput): LayoutResult {
  const st = paginationKey.getState(view.state);
  const old = st?.spacers ?? [];
  const us = units(view, cache);
  const pr = page.getBoundingClientRect();
  const scale = page.offsetHeight ? pr.height / page.offsetHeight : 1;
  // Một lượt đọc vị trí cho mọi khối.
  const rects = us.map((u) => {
    const r = u.dom.getBoundingClientRect();
    return { top: (r.top - pr.top) / scale, h: r.height / scale, w: r.width / scale };
  });
  const { h: PH, mt, mb } = dims;
  const geom: PageGeom = { PH, mt, mb };
  const contentH = PH - mt - mb;
  const contentTop = (p: number) => p * PH + mt;
  const bottom = (p: number) => (p + 1) * PH - mb;
  const maxArea = contentH * 0.6;
  const spacers: Spacer[] = [];
  /** Phần đệm khối (gộp khi cùng vị trí: một đệm trên cho mỗi khối). */
  const pushBlock = (pos: number, h: number) => {
    const last = spacers[spacers.length - 1];
    if (last && last.pos === pos && (last.kind ?? "block") === "block") last.h = Math.round(last.h + h);
    else spacers.push({ pos, h: Math.round(h) });
  };
  const notes = new Map<number, PageNotes>();
  const refPage: Record<string, number> = {};
  const order: string[] = [];
  const splits = { lines: 0, rows: 0 };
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
  const seen = new Set<string>();
  const labelOf = new Map<string, string>();
  const freshIds = (ids: string[]) => ids.filter((id, i) => !seen.has(id) && ids.indexOf(id) === i && noteHeight(id) !== null);
  const need = (p: number, ids: string[]) => {
    let area = notes.get(p)?.height ?? 0;
    for (const id of freshIds(ids)) area += (area ? 0 : sepHeight) + (noteHeight(id) ?? 0);
    return Math.min(area, maxArea);
  };
  const place = (p: number, ids: string[]) => {
    for (const id of freshIds(ids)) {
      seen.add(id);
      refPage[id] = p + 1;
      const label = labelOf.get(id) ?? id;
      const pn = pageNotes(p);
      const a = (pn.items.length ? 0 : sepHeight) + (noteHeight(id) ?? 0);
      if (!carry.length && (pn.height + a <= maxArea || !pn.items.length)) {
        pn.items.push({ id, label });
        pn.height += a;
      } else carry.push({ id, label });
    }
  };
  let pg = 0;
  const pager: Pager = {
    need,
    place,
    enter: (p) => {
      while (pg < p) flushCarry(++pg);
    },
  };
  let oi = 0;
  let oldCum = 0;
  let add = 0;
  let lastBottom = 0;
  for (let k = 0; k < us.length; k++) {
    const u = us[k];
    for (const n of u.notes) {
      if (!labelOf.has(n.id)) {
        labelOf.set(n.id, n.label);
        order.push(n.id);
      }
    }
    while (oi < old.length && old[oi].pos < u.pos) oldCum += spacerEffect(old[oi++]);
    // Phần đệm cũ của chính khối (đệm trên) và bên trong khối (dòng/hàng) — đỉnh khối không đổi, trừ khỏi chiều cao đo.
    let inner = 0;
    for (let j = oi; j < old.length && old[j].pos < u.pos + u.node.nodeSize; j++) inner += spacerEffect(old[j]);
    const natural0 = rects[k].top - oldCum;
    const H = Math.max(0, rects[k].h - inner);
    let top = natural0 + add;
    while (top >= (pg + 1) * PH) pager.enter(pg + 1);
    const ids = u.notes.map((n) => n.id);
    const firstOnPage = top <= contentTop(pg) + 1;
    let move = false;
    if (u.forced && k > 0) move = true;
    else if (top < contentTop(pg)) {
      // Rơi vào lề trên (sau khối tràn trang): đưa xuống vùng nội dung.
      pushBlock(u.pos, contentTop(pg) - top);
      add += contentTop(pg) - top;
      top = contentTop(pg);
    }
    if (!move && top + H > bottom(pg) - need(pg, ids) + 0.5 && u.kind !== "other") {
      // Tách theo dòng / theo hàng.
      const canMove = !(top <= contentTop(pg) + 1) && H <= contentH;
      const res = natural(u.dom, () => {
        const attempt = (m: Measured) => {
          // Thử trên bản sao trạng thái chú thích: chỉ giữ khi mọi điểm ngắt tìm được vị trí.
          const snapPg = pg;
          const snapNotes = new Map([...notes].map(([p, n]) => [p, { ...n, items: [...n.items] }]));
          const snapCarry = [...carry];
          const snapSeen = new Set(seen);
          const snapRef = { ...refPage };
          const repeat = u.kind === "rows" && m.headerRows ? m.parts[0].bottom - m.parts[0].top : 0;
          const plan = planSplit(m.parts, m.H, top, pg, geom, pager, { kind: u.kind === "rows" ? "rows" : "lines", canMove, headerRows: m.headerRows, repeat });
          if (!plan) return null;
          const at = plan.breaks.map((b): BreakAt | null => {
            if (u.kind !== "rows") return lineStart(view, u, m, b.index, scale);
            const off = m.starts.get(b.index);
            return off === undefined ? null : { off, block: false };
          });
          if (at.every((x) => x !== null)) return { plan, at: at as BreakAt[], repeat };
          pg = snapPg;
          notes.clear();
          for (const [p, n] of snapNotes) notes.set(p, n);
          carry = snapCarry;
          seen.clear();
          for (const x of snapSeen) seen.add(x);
          for (const key of Object.keys(refPage)) if (!(key in snapRef)) delete refPage[key];
          return undefined;
        };
        const fresh = () => {
          const m = u.kind === "rows" ? measureRows(u, scale) : measureLines(view, u, scale);
          if (m) m.w = rects[k].w;
          if (m) cache.measured.set(u.node, m);
          else cache.measured.delete(u.node);
          return m;
        };
        const hit = cache.measured.get(u.node);
        const cached = hit && measuredValid(hit, rects[k].w, H) ? hit : undefined;
        let m = cached ?? fresh();
        if (!m) return null;
        let r = attempt(m);
        if (r === undefined && cached) {
          // Số đo cũ trỏ tới DOM đã vẽ lại: đo lại một lần.
          m = fresh();
          r = m ? attempt(m) : null;
        }
        return r ?? null;
      });
      if (res) {
        res.plan.breaks.forEach((b, i) => {
          const at = res.at[i];
          const s: Spacer = { pos: u.pos + at.off, h: b.gap, kind: u.kind === "rows" ? "row" : at.block ? "block" : "line" };
          if (b.rep && res.repeat > 0) s.rep = { pos: u.pos + 1, h: Math.round(res.repeat) };
          spacers.push(s);
          add += spacerEffect(s);
        });
        if (res.plan.breaks.length) {
          if (u.kind === "rows") splits.rows++;
          else splits.lines++;
        }
        lastBottom = Math.max(lastBottom, res.plan.bottom);
        continue;
      }
    }
    if (!move && !firstOnPage && top + H > bottom(pg) - need(pg, ids) + 0.5) move = true;
    if (move) {
      pager.enter(pg + 1);
      const sp = contentTop(pg) - top;
      if (sp > 0) {
        pushBlock(u.pos, sp);
        add += sp;
        top = contentTop(pg);
      }
    }
    // Khối không tách được tràn qua trang: chú thích của các trang bị phủ dời xuống sau khối (không chồng chữ).
    const endPage = Math.floor(Math.max(0, top + H - 1) / PH);
    if (top + H > bottom(pg) + 0.5 && endPage > pg) {
      const moved: NotePlaced[] = [];
      for (let p = pg; p < endPage; p++) {
        const pn = notes.get(p);
        if (pn) {
          moved.push(...pn.items);
          notes.delete(p);
        }
      }
      carry = [...moved, ...carry];
      // Chú thích của chính khối: sau khối.
      for (const id of freshIds(ids)) {
        seen.add(id);
        refPage[id] = pg + 1;
        carry.push({ id, label: labelOf.get(id) ?? id });
      }
    } else place(pg, ids);
    lastBottom = Math.max(lastBottom, top + H);
  }
  let pages = Math.max(1, Math.floor(Math.max(0, lastBottom - 1) / PH) + 1);
  if (carry.length && pg < pages - 1) pager.enter(pages - 1);
  while (carry.length) {
    flushCarry(pages);
    pages++;
    if (pages > 20000) break;
  }
  for (const p of notes.keys()) pages = Math.max(pages, p + 1);
  return { pages, notes: [...notes.values()].filter((n) => n.items.length).sort((a, b) => a.page - b.page), spacers, refPage, order, splits };
}

/** Hai danh sách phần đệm giống nhau (sai số 1px) — khỏi cập nhật để không lặp đo/dàn. */
export function sameSpacers(a: Spacer[], b: Spacer[]): boolean {
  return a.length === b.length && a.every((s, i) => s.pos === b[i].pos && (s.kind ?? "block") === (b[i].kind ?? "block") && Math.abs(s.h - b[i].h) <= 1 && (s.rep?.pos ?? -1) === (b[i].rep?.pos ?? -1) && Math.abs((s.rep?.h ?? 0) - (b[i].rep?.h ?? 0)) <= 1);
}
