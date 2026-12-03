// @vitest-environment happy-dom
import { Editor } from "@tiptap/core";
import StarterKit from "@tiptap/starter-kit";
import { Table } from "@tiptap/extension-table";
import { TableRow } from "@tiptap/extension-table-row";
import { TableCell } from "@tiptap/extension-table-cell";
import { TableHeader } from "@tiptap/extension-table-header";
import { afterEach, describe, expect, it } from "vitest";
import { measuredValid, paginationKey, Pagination, rowGroups, type Spacer } from "../src/pagination";
import { NoteEditsAttr, NoteRef } from "../src/extensions";

let editor: Editor | null = null;
afterEach(() => {
  editor?.destroy();
  editor = null;
});
const mk = (content: string) => new Editor({ extensions: [StarterKit, Table, TableRow, TableHeader, TableCell, NoteRef, NoteEditsAttr, Pagination], content });
const posOf = (ed: Editor, pred: (n: import("@tiptap/pm/model").Node) => boolean, nth = 0) => {
  let found = -1;
  let k = 0;
  ed.state.doc.descendants((n, p) => {
    if (found < 0 && pred(n) && k++ === nth) found = p;
    return found < 0;
  });
  return found;
};

describe("dàn trang W3b — lỗi rà soát: danh sách phần đệm khớp trang trí, bản sao tiêu đề, ô gộp dọc", () => {
  it("deleting the block that carries a padding-top spacer: spacer list keeps a phantom entry but the node decoration is gone", () => {
    editor = mk("<p>Một</p><p>Hai bị đẩy sang trang</p><p>Ba</p>");
    const p2 = posOf(editor, (n) => n.type.name === "paragraph", 1);
    const sz = editor.state.doc.nodeAt(p2)!.nodeSize;
    editor.view.dispatch(editor.state.tr.setMeta(paginationKey, { spacers: [{ pos: p2, h: 300 }] }).setMeta("addToHistory", false));
    expect(editor.view.dom.querySelector("p.dx-pgpad")?.textContent).toBe("Hai bị đẩy sang trang");
    editor.view.dispatch(editor.state.tr.delete(p2, p2 + sz));
    const st = paginationKey.getState(editor.state)!;
    // DOM: no padding anywhere now
    expect(editor.view.dom.querySelector(".dx-pgpad")).toBeNull();
    expect(st.deco.find().length).toBe(0);
    // ...but computeLayout reads st.spacers as "old" and subtracts 300 px from "Ba" (pos p2 now = "Ba")
    expect(st.spacers).toEqual([]);
  });

  it("repeated header copy is a keyed widget: after editing the header text and re-laying out with same h, the copy stays stale", () => {
    editor = mk("<table><tr><th><p>Mục</p></th><th><p>Số</p></th></tr><tr><td><p>A</p></td><td><p>1</p></td></tr><tr><td><p>B</p></td><td><p>2</p></td></tr></table><p>Hết.</p>");
    const hdr = posOf(editor, (n) => n.type.name === "tableRow", 0);
    const row3 = posOf(editor, (n) => n.type.name === "tableRow", 2);
    const sp = (r3: number): Spacer[] => [{ pos: r3, h: 120, kind: "row", rep: { pos: hdr, h: 30 } }];
    editor.view.dispatch(editor.state.tr.setMeta(paginationKey, { spacers: sp(row3) }).setMeta("addToHistory", false));
    const copy = () => editor!.view.dom.querySelector("tr.dx-pgsp table.dx-pgrep th")?.textContent;
    expect(copy()).toBe("Mục");
    // User edits header cell text: "Mục" -> "Hạng mục"
    const t = posOf(editor, (n) => n.isText && n.text === "Mục");
    editor.view.dispatch(editor.state.tr.insertText("Hạng m", t, t + 1));
    // Next layout pass: same geometry, new positions
    const row3b = posOf(editor, (n) => n.type.name === "tableRow", 2);
    editor.view.dispatch(editor.state.tr.setMeta(paginationKey, { spacers: sp(row3b) }).setMeta("addToHistory", false));
    expect(editor.state.doc.firstChild!.firstChild!.firstChild!.textContent).toBe("Hạng mục");
    expect(copy()).toBe("Hạng mục");
  });

  it("bản sao hàng tiêu đề được vẽ lại ngay khi sửa tiêu đề (không cần lượt dàn trang mới)", () => {
    editor = mk("<table><tr><th><p>Mục</p></th><th><p>Số</p></th></tr><tr><td><p>A</p></td><td><p>1</p></td></tr><tr><td><p>B</p></td><td><p>2</p></td></tr></table><p>Hết.</p>");
    const hdr = posOf(editor, (n) => n.type.name === "tableRow", 0);
    const row3 = posOf(editor, (n) => n.type.name === "tableRow", 2);
    editor.view.dispatch(editor.state.tr.setMeta(paginationKey, { spacers: [{ pos: row3, h: 120, kind: "row", rep: { pos: hdr, h: 30 } }] }).setMeta("addToHistory", false));
    const t = posOf(editor, (n) => n.isText && n.text === "Mục");
    editor.view.dispatch(editor.state.tr.insertText("Hạng m", t, t + 1));
    expect(editor.view.dom.querySelector("tr.dx-pgsp table.dx-pgrep th")?.textContent).toBe("Hạng mục");
    // Sửa ô thường (không phải tiêu đề) không vẽ lại phần đệm.
    const el = editor.view.dom.querySelector("tr.dx-pgsp");
    const a = posOf(editor, (n) => n.isText && n.text === "A");
    editor.view.dispatch(editor.state.tr.insertText("Á", a, a + 1));
    expect(editor.view.dom.querySelector("tr.dx-pgsp")).toBe(el);
    expect(paginationKey.getState(editor.state)!.spacers[0].pos).toBe(posOf(editor, (n) => n.type.name === "tableRow", 2));
  });

  it("row spacer keeps stale colSpan after a column is added (same key -> widget reused)", () => {
    editor = mk("<table><tr><th><p>Mục</p></th><th><p>Số</p></th></tr><tr><td><p>A</p></td><td><p>1</p></td></tr><tr><td><p>B</p></td><td><p>2</p></td></tr></table><p>Hết.</p>");
    const row3 = () => posOf(editor!, (n) => n.type.name === "tableRow", 2);
    editor.view.dispatch(editor.state.tr.setMeta(paginationKey, { spacers: [{ pos: row3(), h: 120, kind: "row" }] }).setMeta("addToHistory", false));
    const td = () => editor!.view.dom.querySelector("tr.dx-pgsp > td") as HTMLTableCellElement;
    expect(td().colSpan).toBe(2);
    editor.commands.setTextSelection(4);
    editor.commands.addColumnAfter();
    expect(editor.state.doc.firstChild!.firstChild!.childCount).toBe(3);
    editor.view.dispatch(editor.state.tr.setMeta(paginationKey, { spacers: [{ pos: row3(), h: 120, kind: "row" }] }).setMeta("addToHistory", false));
    expect(td().colSpan).toBe(3);
  });

  it("ô gộp dọc: chỉ ngắt trang ở ranh giới nhóm hàng (không chèn hàng đệm vào giữa rowspan)", () => {
    editor = mk('<table><tr><td rowspan="2"><p>Gộp</p></td><td><p>a</p></td></tr><tr><td><p>b</p></td></tr><tr><td><p>c</p></td><td><p>d</p></td></tr></table>');
    // Hàng 0–1 là một nhóm (ô "Gộp" phủ 2 hàng): chỉ ngắt được trước hàng 0 và hàng 2.
    expect(rowGroups(editor.state.doc.firstChild!)).toEqual([0, 2]);
    editor.destroy();
    editor = mk('<table><tr><th><p>Đầu</p></th><th><p>Đầu</p></th></tr><tr><td><p>a</p></td><td rowspan="3"><p>Gộp</p></td></tr><tr><td><p>b</p></td></tr><tr><td><p>c</p></td></tr><tr><td><p>d</p></td><td><p>e</p></td></tr></table>');
    expect(rowGroups(editor.state.doc.firstChild!)).toEqual([0, 1, 4]);
    editor.destroy();
    editor = mk("<table><tr><td><p>a</p></td></tr><tr><td><p>b</p></td></tr></table>");
    expect(rowGroups(editor.state.doc.firstChild!)).toEqual([0, 1]);
  });
});

describe("dàn trang W3b — bộ nhớ đệm số đo", () => {
  it("bọc đoạn vào trích dẫn giữ nguyên nút ProseMirror nhưng đổi bề rộng → số đo cũ không còn dùng", () => {
    editor = mk("<p>Đoạn một khá dài</p><p>Đoạn hai khá dài</p>");
    const p0 = editor.state.doc.child(0);
    const p1 = editor.state.doc.child(1);
    editor.commands.selectAll();
    editor.commands.setBlockquote();
    const bq = editor.state.doc.child(0);
    expect(bq.type.name).toBe("blockquote");
    // ProseMirror dùng lại chính các nút đoạn → khóa theo nút không đủ; bộ nhớ đệm kiểm thêm bề rộng/chiều cao.
    expect(bq.child(0) === p0 && bq.child(1) === p1).toBe(true);
    const m = { w: 600, H: 120 };
    expect(measuredValid(m, 600, 120)).toBe(true);
    expect(measuredValid(m, 600.3, 121)).toBe(true);
    expect(measuredValid(m, 560, 120)).toBe(false); // hẹp hơn (thụt lề trích dẫn)
    expect(measuredValid(m, 600, 150)).toBe(false); // ngắt dòng khác
    expect(measuredValid({ H: 120 }, 600, 120)).toBe(false); // số đo cũ không có bề rộng
  });
});

describe("dàn trang W3b — chèn khối đúng vị trí khối bị đẩy", () => {
  it("inserting a block exactly at a padded block's position: spacer list moves to the new node, padding stays on the old one", () => {
    editor = mk("<p>Một</p><p>Hai bị đẩy</p>");
    const p2 = posOf(editor, (n) => n.type.name === "paragraph", 1);
    editor.view.dispatch(editor.state.tr.setMeta(paginationKey, { spacers: [{ pos: p2, h: 300 }] }).setMeta("addToHistory", false));
    editor.view.dispatch(editor.state.tr.insert(p2, editor.schema.nodes.paragraph.create(null, editor.schema.text("Mới"))));
    const st = paginationKey.getState(editor.state)!;
    const padded = editor.view.dom.querySelector(".dx-pgpad")?.textContent;
    const listed = editor.state.doc.nodeAt(st.spacers[0].pos)?.textContent;
    expect(listed).toBe(padded);
  });
});

describe("dàn trang W3b — Enter đầu đoạn bị đẩy", () => {
  it("Enter at the start of a padded (pushed) paragraph", () => {
    editor = mk("<p>Một</p><p>Hai bị đẩy</p>");
    const p2 = posOf(editor, (n) => n.type.name === "paragraph", 1);
    editor.view.dispatch(editor.state.tr.setMeta(paginationKey, { spacers: [{ pos: p2, h: 300 }] }).setMeta("addToHistory", false));
    editor.commands.setTextSelection(p2 + 1);
    editor.commands.splitBlock();
    const st = paginationKey.getState(editor.state)!;
    const padded = [...editor.view.dom.querySelectorAll(".dx-pgpad")].map((e) => e.textContent);
    const listed = st.spacers.map((s) => editor!.state.doc.nodeAt(s.pos)?.textContent);
    expect(listed).toEqual(padded);
  });
});
