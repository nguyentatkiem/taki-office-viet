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
