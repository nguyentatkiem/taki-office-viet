import { newId, schemeKey, type Deck, type Para, type Run, type Shape, type Slide, type ThemeModel, scaleTable } from "@taki/pptx-engine";

/** Thao tác thuần trên deck (bất biến): mỗi hàm trả về deck mới. */

export function updateSlide(deck: Deck, idx: number, fn: (s: Slide) => Slide): Deck {
  const slides = deck.slides.slice();
  slides[idx] = fn(slides[idx]);
  return { ...deck, slides };
}

export function updateShapes(deck: Deck, idx: number, ids: Set<string> | string[], fn: (s: Shape) => Shape): Deck {
  const set = ids instanceof Set ? ids : new Set(ids);
  return updateSlide(deck, idx, (s) => ({ ...s, shapes: s.shapes.map((sh) => (set.has(sh.id) && sh.editable ? fn(sh) : sh)) }));
}

export function cloneShape(s: Shape): Shape {
  return structuredClone(s);
}

export function newSlide(deck: Deck, layoutPath?: string): Slide {
  const { cx } = deck.size;
  const inch = 914400;
  return {
    key: newId("slide"),
    path: null,
    hidden: false,
    layoutPath,
    shapes: [
      {
        id: newId("sh"),
        kind: "text",
        name: "Tiêu đề",
        x: inch / 2,
        y: inch * 0.4,
        w: cx - inch,
        h: inch * 1.1,
        rot: 0,
        editable: true,
        anchor: "ctr",
        fill: null,
        defaultSz: 32,
        paragraphs: [{ runs: [{ text: "", sz: 32, b: true }] }],
      },
    ],
  };
}

export function duplicateSlide(s: Slide): Slide {
  const c = structuredClone(s);
  return { ...c, key: newId("slide"), path: null, source: s.path ?? s.source };
}

export function moveSlides(deck: Deck, keys: Set<string>, to: number): Deck {
  const moving = deck.slides.filter((s) => keys.has(s.key));
  const rest = deck.slides.filter((s) => !keys.has(s.key));
  const before = deck.slides.slice(0, to).filter((s) => !keys.has(s.key)).length;
  rest.splice(before, 0, ...moving);
  return { ...deck, slides: rest };
}

// ---------- căn chỉnh / phân bố / thứ tự lớp ----------
export type AlignMode = "left" | "center" | "right" | "top" | "middle" | "bottom";

export function bbox(shapes: Shape[]) {
  const x1 = Math.min(...shapes.map((s) => s.x));
  const y1 = Math.min(...shapes.map((s) => s.y));
  const x2 = Math.max(...shapes.map((s) => s.x + s.w));
  const y2 = Math.max(...shapes.map((s) => s.y + s.h));
  return { x: x1, y: y1, w: x2 - x1, h: y2 - y1 };
}

export function alignShapes(shapes: Shape[], mode: AlignMode, slideSize: { cx: number; cy: number }): Map<string, { x: number; y: number }> {
  const ref = shapes.length > 1 ? bbox(shapes) : { x: 0, y: 0, w: slideSize.cx, h: slideSize.cy };
  const out = new Map<string, { x: number; y: number }>();
  for (const s of shapes) {
    let { x, y } = s;
    if (mode === "left") x = ref.x;
    if (mode === "center") x = ref.x + (ref.w - s.w) / 2;
    if (mode === "right") x = ref.x + ref.w - s.w;
    if (mode === "top") y = ref.y;
    if (mode === "middle") y = ref.y + (ref.h - s.h) / 2;
    if (mode === "bottom") y = ref.y + ref.h - s.h;
    out.set(s.id, { x: Math.round(x), y: Math.round(y) });
  }
  return out;
}

export function distributeShapes(shapes: Shape[], axis: "h" | "v"): Map<string, { x: number; y: number }> {
  const out = new Map<string, { x: number; y: number }>();
  if (shapes.length < 3) return out;
  const sorted = shapes.slice().sort((a, b) => (axis === "h" ? a.x - b.x : a.y - b.y));
  const first = sorted[0];
  const last = sorted[sorted.length - 1];
  const total = sorted.reduce((n, s) => n + (axis === "h" ? s.w : s.h), 0);
  const span = axis === "h" ? last.x + last.w - first.x : last.y + last.h - first.y;
  const gap = (span - total) / (sorted.length - 1);
  let pos = axis === "h" ? first.x : first.y;
  for (const s of sorted) {
    out.set(s.id, axis === "h" ? { x: Math.round(pos), y: s.y } : { x: s.x, y: Math.round(pos) });
    pos += (axis === "h" ? s.w : s.h) + gap;
  }
  return out;
}

export type LayerMove = "front" | "back" | "forward" | "backward";

export function reorderLayers(shapes: Shape[], ids: Set<string>, move: LayerMove): Shape[] {
  const sel = shapes.filter((s) => ids.has(s.id));
  const rest = shapes.filter((s) => !ids.has(s.id));
  if (move === "front") return [...rest, ...sel];
  if (move === "back") return [...sel, ...rest];
  const arr = shapes.slice();
  if (move === "forward") {
    for (let i = arr.length - 2; i >= 0; i--) {
      if (ids.has(arr[i].id) && !ids.has(arr[i + 1].id)) [arr[i], arr[i + 1]] = [arr[i + 1], arr[i]];
    }
  } else {
    for (let i = 1; i < arr.length; i++) {
      if (ids.has(arr[i].id) && !ids.has(arr[i - 1].id)) [arr[i], arr[i - 1]] = [arr[i - 1], arr[i]];
    }
  }
  return arr;
}

// ---------- bắt dính (snap) ----------
export interface Guide {
  axis: "x" | "y";
  pos: number;
}

/** Bắt dính khung đang kéo vào mép/tâm slide và các shape khác. */
export function snapBox(box: { x: number; y: number; w: number; h: number }, others: Shape[], size: { cx: number; cy: number }, threshold: number) {
  const xs = [0, size.cx / 2, size.cx];
  const ys = [0, size.cy / 2, size.cy];
  for (const o of others) {
    xs.push(o.x, o.x + o.w / 2, o.x + o.w);
    ys.push(o.y, o.y + o.h / 2, o.y + o.h);
  }
  const best = (edges: number[], targets: number[]) => {
    let bestD = threshold + 1;
    let off = 0;
    let pos = 0;
    for (const e of edges)
      for (const t of targets) {
        const d = Math.abs(t - e);
        if (d < bestD) {
          bestD = d;
          off = t - e;
          pos = t;
        }
      }
    return bestD <= threshold ? { off, pos } : null;
  };
  const bx = best([box.x, box.x + box.w / 2, box.x + box.w], xs);
  const by = best([box.y, box.y + box.h / 2, box.y + box.h], ys);
  const guides: Guide[] = [];
  if (bx) guides.push({ axis: "x", pos: bx.pos });
  if (by) guides.push({ axis: "y", pos: by.pos });
  return { dx: bx?.off ?? 0, dy: by?.off ?? 0, guides };
}

// ---------- định dạng chữ ----------
export function allRuns(s: Shape): Run[] {
  return (s.paragraphs ?? []).flatMap((p) => p.runs);
}

export function mapRuns(s: Shape, fn: (r: Run) => Run): Shape {
  if (!s.paragraphs) return s;
  const paragraphs = s.paragraphs.map((p) => ({ ...p, runs: p.runs.length ? p.runs.map(fn) : [fn({ text: "" })] }));
  return { ...s, paragraphs };
}

export function mapParas(s: Shape, fn: (p: Para) => Para): Shape {
  if (!s.paragraphs) return s;
  return { ...s, paragraphs: (s.paragraphs.length ? s.paragraphs : [{ runs: [] }]).map(fn) };
}

/** Giá trị chung của một thuộc tính run trên các shape; undefined nếu hỗn hợp. */
export function commonRunValue<K extends keyof Run>(shapes: Shape[], key: K, fallback?: (s: Shape) => Run[K]): Run[K] | "mixed" | undefined {
  let val: Run[K] | undefined;
  let first = true;
  for (const s of shapes) {
    const runs = allRuns(s).filter((r) => r.text !== "\n");
    const list = runs.length ? runs : [{} as Run];
    for (const r of list) {
      const v = r[key] ?? fallback?.(s);
      if (first) {
        val = v;
        first = false;
      } else if (v !== val) return "mixed";
    }
  }
  return val;
}

export const EMU_PER_CM = 360000;
export const fmtCm = (emu: number) => (emu / EMU_PER_CM).toFixed(2).replace(".", ",");
export const parseCm = (s: string) => {
  const v = Number(s.replace(",", "."));
  return Number.isFinite(v) ? Math.round(v * EMU_PER_CM) : null;
};

// ---------- P1 · Thiết kế / chuyển trang ----------

export const SLIDE_SIZES = { "16:9": { cx: 12192000, cy: 6858000 }, "4:3": { cx: 9144000, cy: 6858000 } } as const;
export type SlideRatio = keyof typeof SLIDE_SIZES;

/** Các đối tượng sửa được nằm (một phần) ngoài khung slide mới. */
export function overflowingShapes(deck: Deck, size: { cx: number; cy: number }): number {
  let n = 0;
  for (const s of deck.slides) for (const sh of s.shapes) if (sh.editable && (sh.x + sh.w > size.cx + 1 || sh.y + sh.h > size.cy + 1 || sh.x < -1 || sh.y < -1)) n++;
  return n;
}

/**
 * Đổi kích thước slide. "scale": co giãn vị trí/kích thước mọi đối tượng theo tỉ lệ (layout/master co giãn khi lưu);
 * "keep": giữ nguyên đối tượng (có thể tràn ra ngoài — UI cảnh báo trước).
 */
export function resizeDeck(deck: Deck, size: { cx: number; cy: number }, mode: "scale" | "keep"): Deck {
  const fx = size.cx / deck.size.cx;
  const fy = size.cy / deck.size.cy;
  // Con của nhóm dùng tọa độ slide tuyệt đối → co giãn cùng tỉ lệ để hiển thị khớp với tệp đã lưu.
  const scale = (sh: Shape): Shape => {
    const n: Shape = { ...sh, x: Math.round(sh.x * fx), y: Math.round(sh.y * fy), w: Math.round(sh.w * fx), h: Math.round(sh.h * fy), children: sh.children?.map(scale) };
    // Bảng: độ rộng cột/chiều cao hàng thật nằm trong a:tbl → co giãn cùng khung.
    if (sh.table && sh.editable) n.table = scaleTable(sh.table, fx, fy);
    return n;
  };
  const slides =
    mode === "keep"
      ? deck.slides
      : deck.slides.map((s) => ({
          ...s,
          // Mọi đối tượng (kể cả nhóm/không sửa được) co giãn cùng tỉ lệ; khi lưu, nhóm chỉ đổi off/ext ngoài cùng.
          shapes: s.shapes.map(scale),
        }));
  return { ...deck, size: { ...size }, sizeMode: mode, slides };
}

/** Áp dụng thay đổi cho slide hiện tại hoặc mọi slide. */
export function mapSlides(deck: Deck, idx: number, all: boolean, fn: (s: Slide) => Slide): Deck {
  return all ? { ...deck, slides: deck.slides.map(fn) } : updateSlide(deck, idx, fn);
}

/** Bỏ tham chiếu theme (schemeClr / +mj) của run khi người dùng đã đổi màu/phông trực tiếp. */
export function dropStaleRefs(paras: Para[], theme: ThemeModel | undefined): Para[] {
  if (!theme) return paras;
  return paras.map((p) => ({
    ...p,
    runs: p.runs.map((r) => {
      if (!r.colorRef && !r.fontRef) return r;
      const n = { ...r };
      const exp = r.colorRef ? theme.colors[schemeKey(r.colorRef)] : undefined;
      if (r.colorRef && exp && r.color && r.color.toUpperCase() !== exp.toUpperCase()) delete n.colorRef;
      if (r.fontRef && r.font && r.font !== (r.fontRef === "+mj" ? theme.major : theme.minor)) delete n.fontRef;
      return n;
    }),
  }));
}


/**
 * Bỏ hiệu ứng theo đoạn trỏ tới đoạn không còn (sau khi sửa chữ, số đoạn giảm). Trả nguyên `deck` nếu không đổi.
 * (Chèn/xóa đoạn ở giữa không ánh xạ lại được chính xác: hiệu ứng giữ chỉ số đoạn như PowerPoint.)
 */
export function pruneStaleParaAnims(deck: Deck): Deck {
  let changed = false;
  const slides = deck.slides.map((sl) => {
    if (!sl.anims?.some((a) => a.para !== undefined)) return sl;
    const count = new Map(sl.shapes.map((s) => [s.id, s.paragraphs?.length ?? 0]));
    const anims = sl.anims.filter((a) => a.para === undefined || a.para < (count.get(a.target) ?? 0));
    if (anims.length === sl.anims.length) return sl;
    changed = true;
    return { ...sl, anims };
  });
  return changed ? { ...deck, slides } : deck;
}
