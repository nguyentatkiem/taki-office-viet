import { createContext, useContext, useMemo, type CSSProperties, type ReactNode } from "react";
import { EMU_PER_PX, iterateSplittable, textUnitRanges, themedSlide, type CellBorder, type Deck, type Para, type Run, type Shape, type Slide, type TableCell, type TableModel } from "@taki/pptx-engine";
import { ChartView } from "./chart";

export const px = (emu: number) => emu / EMU_PER_PX;
/** pt → px ở 96 dpi. */
export const ptPx = (pt: number) => (pt * 96) / 72;

const FALLBACK_FONTS = `"Segoe UI", "Noto Sans", Arial, "Helvetica Neue", sans-serif`;

export function fontStack(f?: string) {
  return f ? `"${f.replace(/"/g, "")}", ${FALLBACK_FONTS}` : FALLBACK_FONTS;
}

export function runStyle(r: Run, s: Shape): CSSProperties {
  const deco = [r.u ? "underline" : "", r.strike ? "line-through" : ""].filter(Boolean).join(" ");
  return {
    fontWeight: r.b ? 700 : undefined,
    fontStyle: r.i ? "italic" : undefined,
    textDecoration: deco || undefined,
    fontSize: ptPx(r.sz ?? s.defaultSz ?? 18),
    color: "#" + (r.color ?? s.defaultColor ?? "000000"),
    fontFamily: r.font ? fontStack(r.font) : undefined,
    backgroundColor: r.highlight ? "#" + r.highlight : undefined,
  };
}

export function paraStyle(p: Para, s: Shape): CSSProperties {
  const firstSz = p.runs.find((r) => r.sz)?.sz ?? s.defaultSz ?? 18;
  return {
    textAlign: p.align === "ctr" ? "center" : p.align === "r" ? "right" : p.align === "just" ? "justify" : "left",
    lineHeight: (p.lineSpacing ?? 1) * 1.2,
    marginTop: p.spaceBefore ? ptPx(p.spaceBefore) : 0,
    marginBottom: p.spaceAfter ? ptPx(p.spaceAfter) : 0,
    paddingLeft: p.bullet ? ptPx(firstSz) * 1.1 + (p.level ?? 0) * 36 : (p.level ?? 0) * 36,
    textIndent: p.bullet ? -ptPx(firstSz) * 1.1 : undefined,
    minHeight: ptPx(firstSz) * 1.2 * (p.lineSpacing ?? 1),
    fontSize: ptPx(firstSz),
    margin: 0,
  };
}

export function bulletText(p: Para, index: number): string {
  if (!p.bullet) return "";
  return p.bullet === "num" ? `${index}.` : "•";
}

/**
 * Chạy chữ theo từ/chữ cái (chỉ khi trình chiếu và xem trước): cho biết đoạn `para` của hình `shapeId` cần tách
 * thành phần tử nào. Không có Provider (soạn, ảnh thu nhỏ, xuất PDF) → không tách; mô hình tài liệu không đổi.
 */
export const AnimSplitContext = createContext<((shapeId: string, para: number) => "wd" | "lt" | undefined) | null>(null);

/** Một mảnh chữ sau khi tách: `unit` = phần tử (null: khoảng trắng); `word` = từ chứa phần tử (để hiệu ứng theo từ chạy đúng khi hình đã tách theo chữ cái). */
export interface SplitPiece {
  run: number;
  text: string;
  unit: number | null;
  word: number | null;
}

/**
 * Các mảnh của một đoạn khi tách theo từ/chữ cái: mỗi lượt chữ (run) cắt theo ranh giới phần tử của CẢ đoạn
 * (từ trải qua hai run vẫn là một phần tử — hai mảnh cùng `unit`). `unit` null: khoảng trắng.
 */
export function splitParaRuns(p: Para, type: "wd" | "lt"): SplitPiece[][] {
  const full = p.runs.map((r) => r.text).join("");
  const ranges = textUnitRanges(full, type);
  const words = type === "wd" ? ranges : textUnitRanges(full, "wd");
  const out: SplitPiece[][] = [];
  let off = 0;
  let u = 0;
  let w = 0;
  const wordAt = (at: number): number | null => {
    while (w < words.length && words[w][1] <= at) w++;
    return words[w] && words[w][0] <= at ? w : null;
  };
  p.runs.forEach((r, ri) => {
    const pieces: SplitPiece[] = [];
    const end = off + r.text.length;
    let at = off;
    while (at < end) {
      while (u < ranges.length && ranges[u][1] <= at) u++;
      const rg = ranges[u];
      if (!rg || rg[0] >= end) {
        pieces.push({ run: ri, text: full.slice(at, end), unit: null, word: null });
        break;
      }
      if (rg[0] > at) {
        pieces.push({ run: ri, text: full.slice(at, rg[0]), unit: null, word: null });
        at = rg[0];
      }
      const stop = Math.min(end, rg[1]);
      pieces.push({ run: ri, text: full.slice(at, stop), unit: u, word: type === "wd" ? u : wordAt(at) });
      at = stop;
    }
    out.push(pieces);
    off = end;
  });
  return out;
}

/** Một run đã tách: phần tử là inline-block (để dời/phóng/xoay được); chữ cái của cùng một từ không bị ngắt dòng. */
function SplitRun({ pieces, style, type }: { pieces: SplitPiece[]; style: CSSProperties; type: "wd" | "lt" }) {
  const nodes: ReactNode[] = [];
  let word: ReactNode[] = [];
  const flush = () => {
    if (word.length) nodes.push(<span key={`w${nodes.length}`} style={{ whiteSpace: "nowrap" }}>{word}</span>);
    word = [];
  };
  pieces.forEach((pc, k) => {
    if (pc.unit === null) {
      flush();
      nodes.push(pc.text);
      return;
    }
    // inline-block không nhận gạch chân/gạch ngang của phần tử cha → đặt lại trên từng phần tử.
    const el = <span key={k} data-anim-u={pc.unit} data-anim-w={pc.word ?? undefined} style={{ display: "inline-block", whiteSpace: "pre", textDecoration: style.textDecoration }}>{pc.text}</span>;
    if (type === "lt") word.push(el);
    else nodes.push(el);
  });
  flush();
  return <span style={style}>{nodes}</span>;
}

export function ParagraphsView({ shape, placeholder }: { shape: Shape; placeholder?: string }) {
  const split = useContext(AnimSplitContext);
  const paras = shape.paragraphs ?? [];
  // Tách một lần cho mỗi (chữ của hình, kiểu tách) — màn hình người trình bày vẽ lại mỗi giây. Quá MAX_ITERATE_UNITS → không tách (theo đoạn).
  const splits = useMemo(() => {
    if (!split) return null;
    const ok = { wd: iterateSplittable(shape, "wd"), lt: iterateSplittable(shape, "lt") };
    return paras.map((p, i) => {
      const type = split(shape.id, i);
      return type && ok[type] ? { type, pieces: splitParaRuns(p, type) } : null;
    });
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [split, shape.id, shape.paragraphs]);
  const empty = !paras.some((p) => p.runs.some((r) => r.text.trim()));
  if (empty && placeholder) {
    return <div className="ps-placeholder" style={{ fontSize: ptPx(shape.defaultSz ?? 18), textAlign: paras[0]?.align === "ctr" ? "center" : undefined }}>{placeholder}</div>;
  }
  let num = 0;
  return (
    <>
      {paras.map((p, i) => {
        num = p.bullet === "num" ? num + 1 : 0;
        const b = bulletText(p, num);
        const type = splits?.[i]?.type;
        const pieces = splits?.[i]?.pieces ?? null;
        return (
          <p key={i} data-para={i} style={paraStyle(p, shape)}>
            {b && <span style={{ display: "inline-block", width: ptPx(p.runs.find((r) => r.sz)?.sz ?? shape.defaultSz ?? 18) * 1.1, textIndent: 0, ...runStyle(p.runs[0] ?? { text: "" }, shape), textDecoration: "none", backgroundColor: undefined }}>{b}</span>}
            {p.runs.map((r, j) => (r.text === "\n" ? <br key={j} /> : pieces ? <SplitRun key={j} pieces={pieces[j]} style={runStyle(r, shape)} type={type!} /> : <span key={j} style={runStyle(r, shape)}>{r.text}</span>))}
            {!p.runs.some((r) => r.text) && <br />}
          </p>
        );
      })}
    </>
  );
}

export function shapeBoxStyle(s: Shape): CSSProperties {
  const flips = `${s.flipH ? " scaleX(-1)" : ""}${s.flipV ? " scaleY(-1)" : ""}`;
  return {
    position: "absolute",
    left: px(s.x),
    top: px(s.y),
    width: Math.max(1, px(s.w)),
    height: Math.max(1, px(s.h)),
    transform: s.rot || flips ? `rotate(${s.rot}deg)${flips}` : undefined,
  };
}

/** Dời một shape (và mọi con) theo dx/dy — để vẽ con của nhóm tương đối với khung nhóm. */
function shiftShape(s: Shape, dx: number, dy: number): Shape {
  return { ...s, x: s.x + dx, y: s.y + dy, children: s.children?.map((c) => shiftShape(c, dx, dy)) };
}

/** Nền hiển thị của ô: nền đặt trực tiếp > nền do kiểu bảng; null = trong suốt. */
export function cellBackground(c: TableCell): string | undefined {
  if (c.fill === null) return undefined;
  return c.fill ? "#" + c.fill : c.styleFill ? "#" + c.styleFill : undefined;
}

function borderCss(b: CellBorder | null | undefined): string | undefined {
  if (b === undefined) return undefined;
  if (b === null) return "none";
  return `${Math.max(1, px(b.width)).toFixed(2)}px solid #${b.color}`;
}

/** Hình "giả" để vẽ đoạn trong ô theo mặc định của ô (chữ trắng đậm ở hàng tiêu đề có kiểu bảng). */
export function cellShape(c: TableCell): Shape {
  return { id: "tbl", kind: "text", name: "", x: 0, y: 0, w: 0, h: 0, rot: 0, editable: false, defaultSz: 18, defaultColor: c.styleColor ?? "000000", paragraphs: c.styleBold || c.styleItalic ? c.paras.map((p) => ({ ...p, runs: p.runs.map((r) => ({ ...r, ...(r.b === undefined && c.styleBold ? { b: true } : {}), ...(r.i === undefined && c.styleItalic ? { i: true } : {}) })) })) : c.paras };
}

export function TableView({ table, width, height, selected, renderCell }: {
  table: TableModel;
  width: number;
  height: number;
  /** Ô đang chọn (r,c đã nằm trong vùng chọn). */
  selected?: (r: number, c: number) => boolean;
  /** Thay nội dung ô (ô đang sửa). */
  renderCell?: (r: number, c: number, cell: TableCell) => ReactNode | null;
}) {
  const totalW = table.cols.reduce((a, b) => a + b, 0) || 1;
  const totalH = table.rows.reduce((a, r) => a + r.h, 0) || 1;
  return (
    <table className="ps-table" style={{ width, height: Math.max(height, px(totalH)) }}>
      <colgroup>
        {table.cols.map((c, i) => (
          <col key={i} style={{ width: `${(c / totalW) * 100}%` }} />
        ))}
      </colgroup>
      <tbody>
        {table.rows.map((r, ri) => (
          <tr key={ri} style={{ height: px(r.h) }}>
            {r.cells.map((c, ci) => {
              if (c.merged) return null;
              const custom = renderCell?.(ri, ci, c);
              return (
                <td
                  key={ci}
                  data-r={ri}
                  data-c={ci}
                  className={selected?.(ri, ci) ? "is-cell-sel" : undefined}
                  colSpan={c.span}
                  rowSpan={c.rowSpan}
                  style={{
                    background: cellBackground(c),
                    verticalAlign: c.anchor === "ctr" ? "middle" : c.anchor === "b" ? "bottom" : "top",
                    borderLeft: borderCss(c.borders?.l !== undefined ? c.borders.l : c.styleBorders?.l),
                    borderRight: borderCss(c.borders?.r !== undefined ? c.borders.r : c.styleBorders?.r),
                    borderTop: borderCss(c.borders?.t !== undefined ? c.borders.t : c.styleBorders?.t),
                    borderBottom: borderCss(c.borders?.b !== undefined ? c.borders.b : c.styleBorders?.b),
                  }}
                >
                  {custom ?? <ParagraphsView shape={cellShape(c)} />}
                </td>
              );
            })}
          </tr>
        ))}
      </tbody>
    </table>
  );
}

export function ShapeView({ shape, placeholder, children }: { shape: Shape; placeholder?: string; children?: ReactNode }) {
  const s = shape;
  const box = shapeBoxStyle(s);
  if (s.kind === "group" && s.children?.length) {
    return (
      <div style={box} data-shape={s.id}>
        {s.children.map((c) => (
          <ShapeView key={c.id} shape={shiftShape(c, -s.x, -s.y)} />
        ))}
      </div>
    );
  }
  if (s.kind === "chart" && s.chart) {
    return (
      <div style={{ ...box, background: "transparent" }} data-shape={s.id}>
        <ChartView chart={s.chart} width={px(s.w)} height={px(s.h)} />
      </div>
    );
  }
  if (s.kind === "table" && s.table) {
    return (
      <div style={{ ...box, overflow: "visible" }} data-shape={s.id}>
        <TableView table={s.table} width={px(s.w)} height={px(s.h)} />
      </div>
    );
  }
  if (s.media) {
    return (
      <div style={box} data-shape={s.id} className="ps-media">
        {s.image?.dataUri && !/x-emf|x-wmf|tiff/.test(s.image.dataUri.slice(0, 30)) ? (
          <img src={s.image.dataUri} alt={s.name || ""} draggable={false} style={{ width: "100%", height: "100%", display: "block", objectFit: "fill" }} />
        ) : (
          <div className="ps-media-empty" />
        )}
        <span className="ps-media-badge" aria-hidden="true">{s.media.kind === "video" ? "▶" : "♪"}</span>
        <span className="ps-media-label">{s.media.kind === "video" ? "Video" : "Âm thanh"} · phát khi trình chiếu</span>
      </div>
    );
  }
  if (s.kind === "line") {
    const w = Math.max(1, px(s.w));
    const h = Math.max(1, px(s.h));
    const sw = Math.max(1, px(s.line?.width ?? 12700));
    return (
      <div style={{ ...box, transform: s.rot ? `rotate(${s.rot}deg)` : undefined, overflow: "visible" }} data-shape={s.id}>
        <svg width={w} height={h} style={{ overflow: "visible", position: "absolute", inset: 0 }}>
          <line x1={s.flipH ? w : 0} y1={s.flipV ? h : 0} x2={s.flipH ? 0 : w} y2={s.flipV ? 0 : h} stroke={"#" + (s.line?.color ?? "000000")} strokeWidth={sw} />
        </svg>
      </div>
    );
  }
  if (s.kind === "image") {
    return (
      <div style={box} data-shape={s.id}>
        {s.image?.dataUri && !/x-emf|x-wmf|tiff/.test(s.image.dataUri.slice(0, 30)) ? (
          <img src={s.image.dataUri} alt={s.name || ""} draggable={false} style={{ width: "100%", height: "100%", display: "block", objectFit: "fill" }} />
        ) : (
          <div className="ps-unsupported"><span>{s.label ?? "Ảnh không hiển thị được (được giữ khi lưu)"}</span></div>
        )}
      </div>
    );
  }
  if (!s.editable && s.kind !== "rect" && s.kind !== "ellipse" && s.kind !== "text") {
    return (
      <div style={box} data-shape={s.id} className="ps-unsupported">
        <span>{s.label ?? "Đối tượng"}: chưa hỗ trợ sửa (được giữ nguyên khi lưu)</span>
      </div>
    );
  }
  const fill = s.fill ? "#" + s.fill : "transparent";
  const border = s.line ? `${Math.max(1, px(s.line.width))}px solid #${s.line.color}` : undefined;
  const inner: CSSProperties = {
    position: "absolute",
    inset: 0,
    background: fill,
    border,
    borderRadius: s.kind === "ellipse" ? "50%" : undefined,
  };
  const textBox: CSSProperties = {
    position: "absolute",
    inset: 0,
    padding: "3.8px 9.6px",
    display: "flex",
    flexDirection: "column",
    justifyContent: s.anchor === "ctr" ? "center" : s.anchor === "b" ? "flex-end" : "flex-start",
    overflow: "visible",
    fontFamily: fontStack(s.defaultFont),
    wordWrap: "break-word",
    whiteSpace: "pre-wrap",
    color: "#" + (s.defaultColor ?? "000000"),
  };
  return (
    <div style={box} data-shape={s.id}>
      <div style={inner} />
      <div style={textBox}>{children ?? <ParagraphsView shape={s} placeholder={placeholder} />}</div>
    </div>
  );
}

export function slideBackground(slide: Slide): CSSProperties {
  if (slide.backgroundImage?.dataUri) return { backgroundColor: "#" + (slide.background ?? "FFFFFF"), backgroundImage: `url("${slide.backgroundImage.dataUri}")`, backgroundSize: "100% 100%" };
  return { background: "#" + (slide.background ?? "FFFFFF") };
}

export function SlideView({ slide, deck, placeholder, renderShape }: { slide: Slide; deck: Deck; placeholder?: string; renderShape?: (s: Shape) => ReactNode | undefined }) {
  // Màu/phông lấy từ theme được giải theo theme hiện tại của deck.
  const sl = useMemo(() => themedSlide(slide, deck.theme), [slide, deck.theme]);
  return (
    <div className="ps-slide" style={{ width: px(deck.size.cx), height: px(deck.size.cy), ...slideBackground(sl) }}>
      {sl.underlay?.map((s) => <ShapeView key={s.id} shape={s} />)}
      {sl.shapes.map((s) => renderShape?.(s) ?? <ShapeView key={s.id} shape={s} placeholder={placeholder} />)}
    </div>
  );
}

/** Slide thu nhỏ: render thật rồi scale. */
export function ScaledSlide({ slide, deck, width, className, style }: { slide: Slide; deck: Deck; width: number; className?: string; style?: CSSProperties }) {
  const scale = width / px(deck.size.cx);
  return (
    <div style={{ width, height: px(deck.size.cy) * scale, overflow: "hidden", position: "relative" }}>
      <div className={className} style={{ ...style, position: "absolute", inset: 0 }}>
        <div style={{ transform: `scale(${scale})`, transformOrigin: "0 0", position: "absolute", top: 0, left: 0 }}>
          <SlideView slide={slide} deck={deck} />
        </div>
      </div>
    </div>
  );
}
