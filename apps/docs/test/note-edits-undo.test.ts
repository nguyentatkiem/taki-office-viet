// @vitest-environment happy-dom
import { Editor } from "@tiptap/core";
import StarterKit from "@tiptap/starter-kit";
import { undo, redo } from "@tiptap/pm/history";
import { afterEach, describe, expect, it } from "vitest";
import { docNoteEdits, NoteEditsAttr, NoteRef } from "../src/extensions";

let editor: Editor | null = null;
afterEach(() => {
  editor?.destroy();
  editor = null;
});

describe("sửa chú thích cuối trang trong lịch sử hoàn tác", () => {
  it("setDocAttribute tkNotes: hoàn tác/làm lại được, không đổi HTML", () => {
    editor = new Editor({ extensions: [StarterKit, NoteRef, NoteEditsAttr], content: "<p>Doanh thu quý một.</p>" });
    const html = editor.getHTML();
    let updates = 0;
    editor.on("update", () => updates++);
    expect(docNoteEdits(editor.state.doc)).toEqual({});
    editor.view.dispatch(editor.state.tr.setDocAttribute("tkNotes", { "2": ["Chú thích hai: đã sửa."] }));
    expect(docNoteEdits(editor.state.doc)).toEqual({ "2": ["Chú thích hai: đã sửa."] });
    expect(updates).toBe(1); // onUpdate → host.changed()
    expect(editor.getHTML()).toBe(html);
    expect(undo(editor.state, editor.view.dispatch)).toBe(true);
    expect(docNoteEdits(editor.state.doc)).toEqual({});
    expect(redo(editor.state, editor.view.dispatch)).toBe(true);
    expect(docNoteEdits(editor.state.doc)["2"]).toEqual(["Chú thích hai: đã sửa."]);
  });
});
