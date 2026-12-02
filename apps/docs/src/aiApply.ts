/**
 * Áp dụng văn bản đề xuất (Trợ lý AI) lên một vùng mà KHÔNG làm mất định dạng: so khớp theo từ giữa
 * chữ gốc và chữ mới, chỉ sửa phần khác. Từ không đổi giữ nguyên mark (đậm, nghiêng, liên kết, nhận xét…);
 * ảnh/trường trộn nằm trong vùng được giữ tại chỗ; từ mới mang mark của ký tự đứng trước.
 * Ngắt đoạn ("\n\n") được ánh xạ thành tách/nối đoạn. Toàn bộ là một transaction (một bước hoàn tác).
 */
import { diffArrays } from "diff";
import type { Transaction } from "@tiptap/pm/state";
import type { Mark, Node as PMNode } from "@tiptap/pm/model";

interface Tok {
  key: string;
  from: number;
  to: number;
}

const TOKEN = /\n{2,}|\s+|[^\s]+/g;

function keyOf(s: string): string {
  return /\n\s*\n/.test(s) ? "\n\n" : /^\s+$/.test(s) ? " " : s;
}

/** Token của vùng [from, to) trong tài liệu, kèm vị trí. Ảnh/trường không thành token (được giữ nguyên). */
export function rangeTokens(doc: PMNode, from: number, to: number): Tok[] {
  const out: Tok[] = [];
  let prevEnd: number | null = null;
  doc.nodesBetween(from, to, (n, pos) => {
    if (!n.isTextblock) return true;
    const start = Math.max(from, pos + 1);
    const end = Math.min(to, pos + 1 + n.content.size);
    if (prevEnd !== null) out.push({ key: "\n\n", from: prevEnd, to: start });
    n.forEach((child, offset) => {
      if (!child.isText) return;
      const cFrom = pos + 1 + offset;
      const text = child.text ?? "";
      for (const m of text.matchAll(TOKEN)) {
        const a = cFrom + (m.index ?? 0);
        const b = a + m[0].length;
        const s = Math.max(a, start);
        const e = Math.min(b, end);
        if (e <= s) continue;
        const piece = text.slice(s - cFrom, e - cFrom);
        // Ghép với token liền trước nếu cùng là một từ bị tách bởi mark (vd. "Xin" đậm + "chào" thường).
        const last = out[out.length - 1];
        const isSpace = /^\s+$/.test(piece);
        if (last && last.to === s && last.key !== "\n\n" && /^\s+$/.test(last.key) === isSpace) {
          last.key = keyOf(last.key + piece);
          last.to = e;
        } else out.push({ key: keyOf(piece), from: s, to: e });
      }
    });
    prevEnd = end;
    return false;
  });
  return out;
}

function marksAt(tr: Transaction, pos: number): readonly Mark[] {
  const $p = tr.doc.resolve(pos);
  const n = $p.nodeBefore?.isText ? $p.nodeBefore : $p.nodeAfter?.isText ? $p.nodeAfter : null;
  return (n?.marks ?? []).filter((m) => m.type.name !== "insertion" && m.type.name !== "deletion");
}

type Op = { kind: "del"; from: number; to: number } | { kind: "ins"; at: number; tokens: string[] };

/** Ghi các thay đổi tối thiểu biến chữ trong [from, to) thành `text` vào `tr`. */
export function applyTextDiff(tr: Transaction, from: number, to: number, text: string): Transaction {
  const old = rangeTokens(tr.doc, from, to);
  const neu = (text.replace(/\r\n?/g, "\n").trim().match(TOKEN) ?? []).map(keyOf);
  const parts = diffArrays(
    old.map((t) => t.key),
    neu,
  );
  const ops: Op[] = [];
  let i = 0;
  for (const p of parts) {
    const n = p.value.length;
    if (p.removed) {
      ops.push({ kind: "del", from: old[i].from, to: old[i + n - 1].to });
      i += n;
    } else if (p.added) {
      ops.push({ kind: "ins", at: i > 0 ? old[i - 1].to : (old[0]?.from ?? from), tokens: p.value });
    } else i += n;
  }
  // Áp từ cuối lên đầu để vị trí phía trước không bị xê dịch. Cùng vị trí: xóa trước, chèn sau.
  const key = (o: Op) => (o.kind === "del" ? o.from : o.at);
  ops.sort((a, b) => key(b) - key(a) || (a.kind === "del" ? -1 : 1));
  for (const o of ops) {
    if (o.kind === "del") {
      tr.delete(o.from, o.to);
      continue;
    }
    let at = o.at;
    for (const t of o.tokens) {
      if (t === "\n\n") {
        tr.split(at);
        at += 2;
        continue;
      }
      const marks = marksAt(tr, at);
      tr.insert(at, tr.doc.type.schema.text(t, marks));
      at += t.length;
    }
  }
  return tr;
}

/**
 * Vùng [from, to) có bị transaction chạm vào không — kể cả bước chỉ đổi định dạng (AddMark/RemoveMark,
 * đổi thuộc tính nút) vốn không dời vị trí. Trả về vùng đã ánh xạ qua transaction.
 */
export function rangeTouched(tr: Transaction, from: number, to: number): { touched: boolean; from: number; to: number } {
  let f = from;
  let t = to;
  let touched = false;
  for (const st of tr.steps) {
    const s = st as unknown as { from?: number; to?: number; pos?: number };
    if (typeof s.from === "number" && typeof s.to === "number") {
      if ((s.from < t && s.to > f) || (s.from === s.to && s.from > f && s.from < t)) touched = true;
    } else if (typeof s.pos === "number" && s.pos >= f && s.pos < t) touched = true;
    st.getMap().forEach((a, b) => {
      if (a < t && b > f) touched = true;
    });
    f = st.getMap().map(f, 1);
    t = st.getMap().map(t, -1);
  }
  return { touched, from: f, to: t };
}
