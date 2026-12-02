import type { EditorView } from "@codemirror/view";

/** Phạm vi gửi cho Trợ lý AI (AG-05): đúng vùng chọn, hoặc khối liền mạch quanh con trỏ khi chưa chọn gì. */
export interface AiRange {
  from: number;
  to: number;
  text: string;
  label: string;
}

export function captureRange(view: EditorView): AiRange | null {
  const st = view.state;
  const sel = st.selection.main;
  let from = sel.from;
  let to = sel.to;
  if (sel.empty) {
    // Khối = các dòng không trống liền kề dòng con trỏ.
    let a = st.doc.lineAt(sel.head);
    let b = a;
    if (!a.text.trim()) return null;
    while (a.number > 1 && st.doc.line(a.number - 1).text.trim()) a = st.doc.line(a.number - 1);
    while (b.number < st.doc.lines && st.doc.line(b.number + 1).text.trim()) b = st.doc.line(b.number + 1);
    from = a.from;
    to = b.to;
  }
  const text = st.sliceDoc(from, to);
  if (!text.trim()) return null;
  const l1 = st.doc.lineAt(from).number;
  const l2 = st.doc.lineAt(to).number;
  return { from, to, text, label: l1 === l2 ? `Dòng ${l1}` : `Dòng ${l1}–${l2} (${l2 - l1 + 1} dòng)` };
}

/** Tài liệu đã đổi ở phạm vi này kể từ lúc gửi (kể cả sửa phía trên làm lệch vị trí) → không áp dụng. */
export function rangeIsStale(view: EditorView | null, r: AiRange): boolean {
  if (!view) return true;
  return r.to > view.state.doc.length || view.state.sliceDoc(r.from, r.to) !== r.text;
}

/** Áp dụng đề xuất như MỘT giao dịch (một bước hoàn tác). */
export function applyRange(view: EditorView, r: AiRange, text: string): boolean {
  if (rangeIsStale(view, r)) return false;
  view.dispatch({ changes: { from: r.from, to: r.to, insert: text }, selection: { anchor: r.from, head: r.from + text.length }, userEvent: "input.ai", scrollIntoView: true });
  view.focus();
  return true;
}

/** AG-07: một mục hàng loạt = một khối dòng liền mạch (ngăn bằng dòng trống) trong vùng chọn hoặc cả tệp. */
export interface AiBlock extends AiRange {
  id: string;
}

/**
 * Tách khối để chạy AI hàng loạt. Khối mã rào (```/~~~) bị bỏ qua — không gửi mã cho lệnh văn bản.
 * Khối chỉ cắt theo dòng trống; vùng chọn được mở rộng tới trọn khối.
 */
export function captureBlocks(view: EditorView, opts: { skipFences?: boolean; skipHtmlRaw?: boolean } = {}): { blocks: AiBlock[]; whole: boolean } {
  const st = view.state;
  const sel = st.selection.main;
  const whole = sel.empty;
  const lo = whole ? 0 : st.doc.lineAt(sel.from).number;
  let hi = whole ? st.doc.lines + 1 : st.doc.lineAt(sel.to).number;
  // Vùng chọn kết thúc ở ĐẦU dòng (chọn cả đoạn bằng Shift+↓): dòng đó không thuộc vùng chọn.
  if (!whole && sel.to > sel.from && st.doc.lineAt(sel.to).from === sel.to && hi > lo) hi--;
  const blocks: AiBlock[] = [];
  let start = -1;
  // Rào mã Markdown (CommonMark): đóng bằng CÙNG ký tự, dài ≥ rào mở, sau đó chỉ khoảng trắng.
  let fence: { ch: string; len: number } | null = null;
  // HTML: không gửi script/style/chú thích (thường chứa mã, khóa, ghi chú nội bộ).
  let raw: RegExp | null = null;
  const flush = (endLine: number) => {
    if (start < 0) return;
    const a = st.doc.line(start);
    const b = st.doc.line(endLine);
    if (b.number >= lo && a.number <= hi) {
      const text = st.sliceDoc(a.from, b.to);
      if (text.trim()) blocks.push({ id: `l${a.number}`, from: a.from, to: b.to, text, label: a.number === b.number ? `Dòng ${a.number}` : `Dòng ${a.number}–${b.number}` });
    }
    start = -1;
  };
  for (let n = 1; n <= st.doc.lines; n++) {
    const line = st.doc.line(n).text;
    if (opts.skipFences) {
      if (fence) {
        flush(n - 1);
        const c = /^ {0,3}(`+|~+)\s*$/.exec(line);
        if (c && c[1][0] === fence.ch && c[1].length >= fence.len) fence = null;
        continue;
      }
      const m = /^ {0,3}(`{3,}|~{3,})/.exec(line);
      if (m) {
        flush(n - 1);
        fence = { ch: m[1][0], len: m[1].length };
        continue;
      }
    }
    if (opts.skipHtmlRaw) {
      if (raw) {
        flush(n - 1);
        if (raw.test(line)) raw = null;
        continue;
      }
      const open = /<(script|style)\b|<!--/i.exec(line);
      if (open) {
        flush(n - 1);
        const rest = line.slice(open.index);
        const close = open[1] ? new RegExp(`</${open[1]}\\s*>`, "i") : /-->/;
        if (!close.test(rest.slice(open[0].length))) raw = close;
        continue;
      }
    }
    if (!line.trim()) flush(n - 1);
    else if (start < 0) start = n;
  }
  flush(st.doc.lines);
  return { blocks, whole };
}

/** Áp các khối đã chấp nhận trong MỘT giao dịch (một bước hoàn tác); khối đã đổi trong lúc chờ bị bỏ qua. */
export function applyBlocks(view: EditorView, blocks: AiBlock[], accepted: { id: string; text: string }[]): { skipped: number } {
  const byId = new Map(blocks.map((b) => [b.id, b]));
  const changes: { from: number; to: number; insert: string }[] = [];
  let skipped = 0;
  for (const a of accepted) {
    const b = byId.get(a.id);
    if (!b || rangeIsStale(view, b)) {
      skipped++;
      continue;
    }
    changes.push({ from: b.from, to: b.to, insert: a.text });
  }
  if (changes.length) view.dispatch({ changes, userEvent: "input.ai", scrollIntoView: true });
  return { skipped };
}
