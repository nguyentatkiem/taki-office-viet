import type { EditorView } from "@codemirror/view";
import { EditorSelection } from "@codemirror/state";

/** Các lệnh chèn Markdown — mỗi lệnh là một giao dịch (một bước hoàn tác). */

export function wrap(view: EditorView, before: string, after: string, placeholder: string) {
  const tr = view.state.changeByRange((range) => {
    const text = view.state.sliceDoc(range.from, range.to) || placeholder;
    const insert = before + text + after;
    return {
      changes: { from: range.from, to: range.to, insert },
      range: EditorSelection.range(range.from + before.length, range.from + before.length + text.length),
    };
  });
  view.dispatch(view.state.update(tr, { scrollIntoView: true, userEvent: "input" }));
  view.focus();
}

function selectedLines(view: EditorView) {
  const lines = new Set<number>();
  for (const r of view.state.selection.ranges) {
    const a = view.state.doc.lineAt(r.from).number;
    const b = view.state.doc.lineAt(r.to).number;
    for (let i = a; i <= b; i++) lines.add(i);
  }
  return [...lines].map((n) => view.state.doc.line(n));
}

/** Bật/tắt tiền tố dòng (danh sách, task, quote). */
export function toggleLinePrefix(view: EditorView, prefix: string, pattern: RegExp) {
  const lines = selectedLines(view);
  const allHave = lines.every((l) => pattern.test(l.text));
  const changes = lines.map((l, i) => {
    const m = pattern.exec(l.text);
    if (allHave && m) return { from: l.from, to: l.from + m[0].length, insert: "" };
    const p = prefix === "1. " ? `${i + 1}. ` : prefix;
    const strip = /^(\s*)([-*+]\s+\[[ xX]\]\s+|[-*+]\s+|\d+[.)]\s+|>\s?)/.exec(l.text);
    return { from: l.from + (strip?.[1].length ?? 0), to: l.from + (strip ? strip[0].length : 0), insert: p };
  });
  view.dispatch({ changes, userEvent: "input" });
  view.focus();
}

/** Đặt cấp heading (0 = đoạn văn thường). */
export function setHeading(view: EditorView, level: number) {
  const changes = selectedLines(view).map((l) => {
    const m = /^#{1,6}\s+/.exec(l.text);
    return { from: l.from, to: l.from + (m ? m[0].length : 0), insert: level ? "#".repeat(level) + " " : "" };
  });
  view.dispatch({ changes, userEvent: "input" });
  view.focus();
}

export function currentHeading(view: EditorView | null): number {
  if (!view) return 0;
  const l = view.state.doc.lineAt(view.state.selection.main.head);
  const m = /^(#{1,6})\s/.exec(l.text);
  return m ? m[1].length : 0;
}

/** Chèn khối riêng (bảng, code) sau dòng hiện tại, có dòng trống bao quanh. */
export function insertBlock(view: EditorView, block: string, selectFrom = 0, selectLen = 0) {
  const line = view.state.doc.lineAt(view.state.selection.main.head);
  const atEmpty = line.text.trim() === "";
  const pos = atEmpty ? line.from : line.to;
  const lead = atEmpty ? "" : "\n\n";
  const insert = lead + block + "\n";
  const start = pos + lead.length + selectFrom;
  view.dispatch({ changes: { from: pos, to: atEmpty ? line.to : pos, insert }, selection: EditorSelection.range(start, start + selectLen), scrollIntoView: true, userEvent: "input" });
  view.focus();
}

export const TABLE_TEMPLATE = "| Cột 1 | Cột 2 | Cột 3 |\n| --- | --- | --- |\n| Ô | Ô | Ô |\n| Ô | Ô | Ô |";
