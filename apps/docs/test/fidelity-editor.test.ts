// @vitest-environment happy-dom
import { Editor } from "@tiptap/core";
import StarterKit from "@tiptap/starter-kit";
import Underline from "@tiptap/extension-underline";
import TextAlign from "@tiptap/extension-text-align";
import TextStyle from "@tiptap/extension-text-style";
import Color from "@tiptap/extension-color";
import Highlight from "@tiptap/extension-highlight";
import FontFamily from "@tiptap/extension-font-family";
import Table from "@tiptap/extension-table";
import TableRow from "@tiptap/extension-table-row";
import TableCell from "@tiptap/extension-table-cell";
import TableHeader from "@tiptap/extension-table-header";
import { TextSelection } from "@tiptap/pm/state";
import JSZip from "jszip";
import { afterEach, describe, expect, it } from "vitest";
import { exportDocx, importDocx, modelSource, snapshotBlocks } from "@taki/docx-engine";
import { DocImage, DocLink, FontSize, Indent, NoteRef, PageBreak, ParagraphStyle, SourceId } from "../src/extensions";
import { CommentMark, DeletionMark, InsertionMark, MergeField, TocNode } from "../src/review";
import { richDocx } from "../../../packages/docx-engine/test/rich-fixture";

let editor: Editor | null = null;
afterEach(() => {
  editor?.destroy();
  editor = null;
});

function make(content: string) {
  editor = new Editor({
    extensions: [
      StarterKit.configure({ heading: { levels: [1, 2, 3, 4, 5, 6] } }),
      Underline,
      TextAlign.configure({ types: ["heading", "paragraph"] }),
      TextStyle,
      Color,
      Highlight.configure({ multicolor: true }),
      FontFamily,
      FontSize,
      Indent,
      ParagraphStyle,
      PageBreak,
      SourceId,
      NoteRef,
      DocLink,
      DocImage,
      Table,
      TableRow,
      TableHeader,
      TableCell,
      CommentMark,
      InsertionMark,
      DeletionMark,
      TocNode,
      MergeField,
    ],
    content,
  });
  return editor;
}

async function blocks(bytes: Uint8Array): Promise<string[]> {
  const xml = (await (await JSZip.loadAsync(bytes)).file("word/document.xml")!.async("string")) as string;
  return modelSource(xml)!.blocks.map((b) => b.xml);
}

/** Vị trí ngay sau `needle` trong tài liệu. */
function posAfter(ed: Editor, needle: string): number {
  let found = -1;
  ed.state.doc.descendants((n, pos) => {
    if (found >= 0 || !n.isText) return found < 0;
    const i = (n.text ?? "").indexOf(needle);
    if (i >= 0) found = pos + i + needle.length;
    return false;
  });
  return found;
}

describe("trình soạn Word: lưu đè giữ định dạng qua Tiptap", () => {
  it("mã khối và tham chiếu chú thích sống qua Tiptap; mở-lưu không sửa giữ mọi khối", async () => {
    const src = await richDocx();
    const r = await importDocx(src, { fidelity: true });
    const ed = make(r.html);
    const html = ed.getHTML();
    expect(html).toMatch(/data-tk-id="tk\w+_B\d+"/);
    expect(html).toMatch(/data-tk-table="tk\w+_B\d+"/);
    expect(html).toContain('data-tk-opaque="fn:1"');
    const snap = snapshotBlocks(html);
    const out = await exportDocx(ed.getHTML(), { source: r.source, snapshot: snap, pageSize: r.page?.pageSize, landscape: r.page?.landscape, margins: r.page?.margins });
    expect(await blocks(out)).toEqual(await blocks(src));
  });

  it("gõ thêm chữ và Enter tách đoạn: chỉ đoạn đó đổi, đoạn mới thừa hưởng định dạng đoạn", async () => {
    const src = await richDocx();
    const r = await importDocx(src, { fidelity: true });
    const ed = make(r.html);
    const snap = snapshotBlocks(ed.getHTML());
    const at = posAfter(ed, "Đoạn giãn dòng kép,");
    ed.view.dispatch(ed.state.tr.setSelection(TextSelection.create(ed.state.doc, at)));
    ed.commands.splitBlock();
    ed.view.dispatch(ed.state.tr.insertText("Thêm"));
    const out = await exportDocx(ed.getHTML(), { source: r.source, snapshot: snap, pageSize: r.page?.pageSize, landscape: r.page?.landscape, margins: r.page?.margins });
    const a = await blocks(src);
    const b = await blocks(out);
    expect(b.length).toBe(a.length + 1);
    const changed = a.findIndex((x) => x.includes("Đoạn giãn dòng kép"));
    for (let i = 0; i < a.length; i++) if (i !== changed) expect(b[i > changed ? i + 1 : i]).toBe(a[i]);
    expect(b[changed + 1]).toContain('<w:spacing w:line="480"/>');
    expect(b[changed + 1]).toContain("Thêm phông");
    expect(b[changed + 1]).toContain('<w:highlight w:val="yellow"/>');
  });

  it("dán HTML có data-tk-id (từ lần mở khác) không ghi đè khối gốc", async () => {
    const src = await richDocx();
    const r = await importDocx(src, { fidelity: true });
    const ed = make(r.html);
    const snap = snapshotBlocks(ed.getHTML());
    ed.commands.insertContentAt(ed.state.doc.content.size, '<p data-tk-id="tkzzzz_B1">Khối lạ</p>');
    const out = await exportDocx(ed.getHTML(), { source: r.source, snapshot: snap, pageSize: r.page?.pageSize, landscape: r.page?.landscape, margins: r.page?.margins });
    const xml = (await (await JSZip.loadAsync(out)).file("word/document.xml")!.async("string")) as string;
    expect(xml).toContain("Khối lạ");
    expect(await blocks(out)).toEqual(expect.arrayContaining(await blocks(src)));
  });
});
