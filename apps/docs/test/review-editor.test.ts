// @vitest-environment happy-dom
import { Editor } from "@tiptap/core";
import StarterKit from "@tiptap/starter-kit";
import Underline from "@tiptap/extension-underline";
import { TextSelection } from "@tiptap/pm/state";
import { afterEach, describe, expect, it } from "vitest";
import { exportDocx, importDocx } from "@taki/docx-engine";
import {
  addCommentRange,
  anchoredCommentIds,
  CommentMark,
  commentAnchor,
  DeletionMark,
  headingEntries,
  InsertionMark,
  listChanges,
  MergeField,
  removeCommentIds,
  resolveChanges,
  setTrack,
  TocNode,
  TrackChanges,
  updateAllTocs,
} from "../src/review";

let editor: Editor | null = null;
afterEach(() => {
  editor?.destroy();
  editor = null;
});

function make(content: string) {
  editor = new Editor({
    extensions: [StarterKit, Underline, CommentMark, InsertionMark, DeletionMark, TocNode, MergeField, TrackChanges.configure({ author: "Lan" })],
    content,
  });
  return editor;
}

/** Vị trí ngay sau chuỗi `needle` trong một khối chữ (chữ có thể bị tách thành nhiều nút do mark). */
function posAfter(ed: Editor, needle: string): number {
  let found = -1;
  ed.state.doc.descendants((n, pos) => {
    if (found >= 0) return false;
    if (!n.isTextblock) return true;
    const i = n.textContent.indexOf(needle);
    if (i >= 0) found = pos + 1 + i + needle.length;
    return false;
  });
  if (found < 0) throw new Error(`không thấy ${needle}`);
  return found;
}

function text(ed: Editor) {
  return ed.state.doc.textContent;
}

describe("theo dõi thay đổi trong editor", () => {
  it("gõ thêm được đánh dấu chèn, có tác giả", () => {
    const ed = make("<p>Xin chào</p>");
    setTrack(ed, { enabled: true, author: "Lan" });
    const p = posAfter(ed, "Xin chào");
    ed.view.dispatch(ed.state.tr.insertText(" bạn", p));
    const ch = listChanges(ed.state.doc);
    expect(ch).toHaveLength(1);
    expect(ch[0]).toMatchObject({ kind: "insertion", author: "Lan", text: " bạn" });
    expect(ed.getHTML()).toMatch(/<ins data-author="Lan" data-date="[^"]+" class="dx-ins"> bạn<\/ins>/);
  });

  it("Backspace không xóa hẳn mà đánh dấu xóa, con trỏ lùi về trước", () => {
    const ed = make("<p>Hà Nội</p>");
    setTrack(ed, { enabled: true, author: "Lan" });
    const end = posAfter(ed, "Hà Nội");
    ed.view.dispatch(ed.state.tr.setSelection(TextSelection.create(ed.state.doc, end)));
    ed.view.dispatch(ed.state.tr.delete(end - 1, end));
    expect(text(ed)).toBe("Hà Nội");
    expect(listChanges(ed.state.doc)).toMatchObject([{ kind: "deletion", text: "i" }]);
    expect(ed.state.selection.from).toBe(end - 1);
    // Backspace lần nữa: tiếp tục lùi
    ed.view.dispatch(ed.state.tr.delete(end - 2, end - 1));
    expect(listChanges(ed.state.doc)).toMatchObject([{ kind: "deletion", text: "ội" }]);
  });

  it("xóa chữ chính mình vừa chèn thì xóa hẳn", () => {
    const ed = make("<p>abc</p>");
    setTrack(ed, { enabled: true, author: "Lan" });
    const p = posAfter(ed, "abc");
    ed.view.dispatch(ed.state.tr.insertText("XY", p));
    ed.view.dispatch(ed.state.tr.setSelection(TextSelection.create(ed.state.doc, p + 2)));
    ed.view.dispatch(ed.state.tr.delete(p + 1, p + 2));
    expect(text(ed)).toBe("abcX");
    expect(listChanges(ed.state.doc)).toMatchObject([{ kind: "insertion", text: "X" }]);
  });

  it("gõ đè lên vùng chọn: chữ cũ đánh dấu xóa, chữ mới đánh dấu chèn", () => {
    const ed = make("<p>hiệu quả cao</p>");
    setTrack(ed, { enabled: true, author: "Lan" });
    const to = posAfter(ed, "hiệu quả");
    const from = to - "hiệu quả".length;
    ed.view.dispatch(ed.state.tr.setSelection(TextSelection.create(ed.state.doc, from, to)));
    ed.view.dispatch(ed.state.tr.insertText("hiện đại", from, to));
    const kinds = listChanges(ed.state.doc).map((c) => `${c.kind}:${c.text}`);
    expect(kinds).toEqual(["deletion:hiệu quả", "insertion:hiện đại"]);
    expect(text(ed)).toBe("hiệu quảhiện đại cao");
  });

  it("tắt theo dõi thì sửa bình thường", () => {
    const ed = make("<p>abc</p>");
    ed.view.dispatch(ed.state.tr.insertText("d", posAfter(ed, "abc")));
    expect(listChanges(ed.state.doc)).toHaveLength(0);
  });

  it("chấp nhận / từ chối từng mục và tất cả (một bước hoàn tác)", () => {
    const ed = make(`<p>A<ins data-author="X" data-date="2026-01-01T00:00:00Z">B</ins><del data-author="X" data-date="2026-01-01T00:00:00Z">C</del>D</p>`);
    const ch = listChanges(ed.state.doc);
    expect(ch.map((c) => c.kind)).toEqual(["insertion", "deletion"]);
    resolveChanges(ed, [ch[0]], "reject");
    expect(text(ed)).toBe("ACD");
    expect(listChanges(ed.state.doc).map((c) => c.kind)).toEqual(["deletion"]);
    ed.commands.undo();
    expect(text(ed)).toBe("ABCD");
    resolveChanges(ed, listChanges(ed.state.doc), "accept");
    expect(text(ed)).toBe("ABD");
    expect(listChanges(ed.state.doc)).toHaveLength(0);
    ed.commands.undo();
    expect(text(ed)).toBe("ABCD");
  });
});

describe("nhận xét trong editor", () => {
  it("thêm, chồng lấn, gỡ nhận xét; vị trí neo", () => {
    const ed = make("<p>Một hai ba bốn</p>");
    const a = posAfter(ed, "Một ") ;
    addCommentRange(ed, "c1", a, posAfter(ed, "hai ba"));
    addCommentRange(ed, "c2", posAfter(ed, "hai "), posAfter(ed, "ba bốn"));
    expect([...anchoredCommentIds(ed.state.doc)].sort()).toEqual(["c1", "c2"]);
    expect(commentAnchor(ed.state.doc, "c1")?.text).toBe("hai ba");
    expect(ed.getHTML()).toContain('data-comment-ids="c1,c2"');
    removeCommentIds(ed, ["c1"]);
    expect([...anchoredCommentIds(ed.state.doc)]).toEqual(["c2"]);
    expect(commentAnchor(ed.state.doc, "c2")?.text).toBe("ba bốn");
  });
});

describe("mục lục và trường trộn", () => {
  it("TOC lưu đề mục; cập nhật theo yêu cầu", () => {
    const ed = make(`<div data-toc="true" data-entries="[]"></div><h1>Mục tiêu</h1><h2>Chi tiết</h2><h4>Bỏ qua</h4>`);
    expect(headingEntries(ed.state.doc)).toEqual([
      { level: 1, text: "Mục tiêu" },
      { level: 2, text: "Chi tiết" },
    ]);
    expect(updateAllTocs(ed)).toBe(1);
    expect(ed.getHTML()).toContain("data-entries=\"[{&quot;level&quot;:1,&quot;text&quot;:&quot;Mục tiêu&quot;}");
  });
  it("getHTML (dùng cho Xuất PDF/In) chứa tiêu đề và các dòng mục lục; đọc lại không nhân đôi", () => {
    const ed = make(`<div data-toc="true" data-entries="[]"></div><h1>Mục tiêu</h1><h2>Chi tiết &amp; lịch</h2>`);
    updateAllTocs(ed);
    const html = ed.getHTML();
    expect(html).toContain('<div class="dx-toc-head"><strong>Mục lục</strong></div>');
    expect(html).toContain('<div class="dx-toc-row lvl-1">Mục tiêu</div>');
    expect(html).toContain('<div class="dx-toc-row lvl-2">Chi tiết &amp; lịch</div>');
    const ed2 = make(html);
    expect(ed2.getHTML()).toBe(html);
  });
  it("trường trộn giữ tên khi đọc/ghi HTML", () => {
    const ed = make(`<p>Kính gửi <span data-merge="Họ tên">«Họ tên»</span></p>`);
    expect(ed.getHTML()).toContain('<span data-merge="Họ tên" class="dx-merge">«Họ tên»</span>');
  });
});

describe("vòng lưu DOCX từ editor", () => {
  it("nhận xét + thay đổi + mục lục giữ nguyên sau lưu và mở lại", async () => {
    const ed = make(`<div data-toc="true" data-entries="[]"></div><h1>Kế hoạch</h1><p>Triển khai <del data-author="Lan" data-date="2026-01-15T10:00:00Z">cũ</del><ins data-author="Lan" data-date="2026-01-15T10:00:00Z">mới</ins> trong 8 tuần.</p>`);
    updateAllTocs(ed);
    addCommentRange(ed, "c1", posAfter(ed, "Triển khai "), posAfter(ed, "Triển khai cũmới"));
    const bytes = await exportDocx(ed.getHTML(), { comments: [{ id: "c1", author: "Lan", initials: "L", date: "2026-01-15T10:00:00Z", text: "Xem lại thời hạn" }] });
    const back = await importDocx(bytes);
    expect(back.comments).toHaveLength(1);
    expect(back.comments[0].text).toBe("Xem lại thời hạn");
    const ed2 = make(back.html);
    const ch = listChanges(ed2.state.doc);
    expect(ch.map((c) => `${c.kind}:${c.text}:${c.author}`)).toEqual(["deletion:cũ:Lan", "insertion:mới:Lan"]);
    expect(commentAnchor(ed2.state.doc, back.comments[0].id)?.text).toBe("cũmới");
  });
});
