// @vitest-environment happy-dom
import { Editor } from "@tiptap/core";
import StarterKit from "@tiptap/starter-kit";
import Underline from "@tiptap/extension-underline";
import TextAlign from "@tiptap/extension-text-align";
import TextStyle from "@tiptap/extension-text-style";
import Table from "@tiptap/extension-table";
import TableRow from "@tiptap/extension-table-row";
import TableCell from "@tiptap/extension-table-cell";
import TableHeader from "@tiptap/extension-table-header";
import { Slice } from "@tiptap/pm/model";
import { TextSelection } from "@tiptap/pm/state";
import { afterEach, describe, expect, it } from "vitest";
import { exportDocx, importDocx, snapshotBlocks } from "@taki/docx-engine";
import { Indent, LockedBlock, NoteRef, ParagraphStyle, SourceId, stripSourceIds } from "../src/extensions";
import { docXml, mkDocx, P, SECT, texts } from "../../../packages/docx-engine/test/mini-docx";

let editor: Editor | null = null;
afterEach(() => {
  editor?.destroy();
  editor = null;
});

function make(content: string) {
  editor = new Editor({
    extensions: [StarterKit, Underline, TextAlign.configure({ types: ["heading", "paragraph"], defaultAlignment: "start" }), TextStyle, Indent, ParagraphStyle, SourceId, NoteRef, LockedBlock, Table, TableRow, TableHeader, TableCell],
    content,
  });
  return editor;
}

type Imp = Awaited<ReturnType<typeof importDocx>>;
async function save(ed: Editor, r: Imp, snap: ReturnType<typeof snapshotBlocks>) {
  return docXml(await exportDocx(ed.getHTML(), { source: r.source, snapshot: snap, pageSize: r.page?.pageSize, landscape: r.page?.landscape, margins: r.page?.margins }));
}
async function open(src: Uint8Array) {
  const r = await importDocx(src, { fidelity: true });
  const ed = make(r.html);
  return { r, ed, snap: snapshotBlocks(ed.getHTML()) };
}
function block(ed: Editor, needle: string): { pos: number; size: number } {
  let out = { pos: -1, size: 0 };
  ed.state.doc.descendants((n, pos) => {
    if (out.pos >= 0) return false;
    if (n.isTextblock && n.textContent.includes(needle)) {
      out = { pos, size: n.nodeSize };
      return false;
    }
    return true;
  });
  return out;
}
function posAfter(ed: Editor, needle: string): number {
  const b = block(ed, needle);
  const node = ed.state.doc.nodeAt(b.pos)!;
  return b.pos + 1 + node.textContent.indexOf(needle) + needle.length;
}
/** Thứ tự đoạn kèm dấu [S] cho đoạn mang ngắt section. */
function layout(xml: string): string[] {
  const body = xml.slice(xml.indexOf("<w:body>"));
  return [...body.matchAll(/<w:p\b[\s\S]*?<\/w:p>|<w:p\/>/g)].map((m) => (/<w:sectPr\b/.test(m[0]) ? "[S]" : "") + texts(m[0]).join(""));
}
const twoSect = () =>
  mkDocx(P("Một") + `<w:p><w:pPr>${SECT()}</w:pPr><w:r><w:t>Hai cuối section 1</w:t></w:r></w:p>` + P("Ba section 2") + P("Bốn") + SECT(' w:orient="landscape"').replace('w:w="11906" w:h="16838"', 'w:w="16838" w:h="11906"'));

describe("hồi quy rà soát · trình soạn Word lưu đè", () => {
  it("dời một đoạn của section 2 lên đầu: không nhân đôi ngắt section", async () => {
    const { r, ed, snap } = await open(await twoSect());
    const { pos, size } = block(ed, "Bốn");
    const slice = ed.state.doc.slice(pos, pos + size);
    ed.view.dispatch(ed.state.tr.delete(pos, pos + size));
    ed.view.dispatch(ed.state.tr.insert(0, slice.content));
    const xml = await save(ed, r, snap);
    expect((xml.match(/<w:sectPr\b/g) ?? []).length).toBe(2);
    expect(layout(xml)).toEqual(["Bốn", "Một", "[S]Hai cuối section 1", "Ba section 2"]);
  });

  it("bản sao (chưa sửa) của đoạn mang ngắt section dán lên đầu: ngắt section ở lại đoạn gốc", async () => {
    const { r, ed, snap } = await open(await twoSect());
    const { pos, size } = block(ed, "Hai cuối");
    ed.view.dispatch(ed.state.tr.insert(0, ed.state.doc.slice(pos, pos + size).content));
    expect(layout(await save(ed, r, snap))).toEqual(["Hai cuối section 1", "Một", "[S]Hai cuối section 1", "Ba section 2", "Bốn"]);
  });

  it("dán từ clipboard bỏ mã khối (bản dán là nội dung mới)", async () => {
    const { ed } = await open(await twoSect());
    const { pos, size } = block(ed, "Hai cuối");
    const stripped = stripSourceIds(ed.state.doc.slice(pos, pos + size).content);
    let ids = 0;
    stripped.descendants((n) => void (n.attrs.tkId && ids++));
    expect(ids).toBe(0);
    expect(new Slice(stripped, 0, 0).content.childCount).toBe(1);
  });

  it("tách đoạn cuối section: ngắt section thuộc nửa sau (đoạn cuối của section)", async () => {
    const { r, ed, snap } = await open(await twoSect());
    ed.view.dispatch(ed.state.tr.setSelection(TextSelection.create(ed.state.doc, posAfter(ed, "Hai"))));
    ed.commands.splitBlock();
    expect(layout(await save(ed, r, snap))).toEqual(["Một", "Hai", "[S] cuối section 1", "Ba section 2", "Bốn"]);
  });

  it("chọn tất cả rồi gõ: không để lại đoạn ngắt section trống (trang trắng thừa)", async () => {
    const { r, ed, snap } = await open(await twoSect());
    ed.commands.selectAll();
    ed.commands.insertContent("Nội dung mới");
    const xml = await save(ed, r, snap);
    expect(layout(xml)).toEqual(["Nội dung mới"]);
    expect((xml.match(/<w:sectPr\b/g) ?? []).length).toBe(1);
  });

  it("bật trích dẫn cho đoạn chưa sửa chữ: lưu có thụt lề + viền trích dẫn", async () => {
    const { r, ed, snap } = await open(await twoSect());
    ed.view.dispatch(ed.state.tr.setSelection(TextSelection.create(ed.state.doc, posAfter(ed, "Một"))));
    expect(ed.commands.toggleBlockquote()).toBe(true);
    const p = /<w:p\b(?:(?!<\/w:p>)[\s\S])*?Một<\/w:t>[\s\S]*?<\/w:p>/.exec(await save(ed, r, snap))![0];
    expect(p).toMatch(/<w:pBdr>/);
    expect(p).toMatch(/<w:ind w:left="567"\/>/);
  });

  it("đổi danh sách chấm → số và hạ cấp mục: đánh số/cấp theo bản mới", async () => {
    const numbering = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/></w:lvl><w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="o"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;
    const li = (t: string) => P(t, '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>');
    const src = await mkDocx(
      P("Đầu") + li("Mục một") + li("Mục hai") + li("Mục ba") + P("Cuối") + SECT(),
      { "word/numbering.xml": numbering },
      `<Relationship Id="rIdN" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>`,
      `<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>`,
    );
    {
      const { r, ed, snap } = await open(src);
      ed.view.dispatch(ed.state.tr.setSelection(TextSelection.create(ed.state.doc, posAfter(ed, "Mục một"))));
      expect(ed.commands.toggleOrderedList()).toBe(true);
      const xml = await save(ed, r, snap);
      const nums = [...xml.matchAll(/<w:numId w:val="(\d+)"\/>/g)].map((m) => m[1]);
      expect(nums.length).toBe(3);
      expect(nums.every((n) => n !== "1")).toBe(true);
    }
    {
      const { r, ed, snap } = await open(src);
      ed.view.dispatch(ed.state.tr.setSelection(TextSelection.create(ed.state.doc, posAfter(ed, "Mục hai"))));
      expect(ed.commands.sinkListItem("listItem")).toBe(true);
      const xml = await save(ed, r, snap);
      const p2 = /<w:p\b(?:(?!<\/w:p>)[\s\S])*?Mục hai[\s\S]*?<\/w:p>/.exec(xml)![0];
      expect(p2).toContain('<w:ilvl w:val="1"/>');
      // Mục một và ba không đổi → chép nguyên.
      expect(xml).toContain(li("Mục một"));
      expect(xml).toContain(li("Mục ba"));
    }
  });
});
