// @vitest-environment happy-dom
/** Hộp sửa chú thích có định dạng: HTML chú thích gốc → trình soạn thu gọn → các đoạn NotePara → HTML hiển thị/in. */
import { Editor } from "@tiptap/core";
import { afterEach, describe, expect, it } from "vitest";
import { docToNoteParas, initialNoteHtml, noteExtensions, noteParasHtml, noteParasPrintHtml, noteParasText } from "../src/NoteEditor";
import { footnoteBody } from "../src/NotesLayer";

let ed: Editor | null = null;
afterEach(() => {
  ed?.destroy();
  ed = null;
});

describe("chú thích có định dạng (trình soạn)", () => {
  it("HTML gốc (định dạng theo thuộc tính style) → các run; đoạn thuần → chuỗi; bỏ nhãn", () => {
    const print = {
      footnotes: { "4": ["Nguồn: Tổng cục Ví Dụ."] },
      footnotesHtml: { "4": '<p style="margin:0"><sup class="tk-fnlabel"></sup> Nguồn: <span style="font-weight:bold">Tổng cục</span> <span style="font-style:italic">Ví Dụ</span> m<sup>2</sup>.</p><p>Hai.</p>' },
    } as never;
    const html = initialNoteHtml("4", print, {});
    expect(html).not.toContain("tk-fnlabel");
    ed = new Editor({ extensions: noteExtensions(), content: html });
    const paras = docToNoteParas(ed.state.doc);
    expect(paras[1]).toBe("Hai.");
    const runs = paras[0] as { t: string; b?: boolean; i?: boolean; sup?: boolean }[];
    expect(runs.find((r) => r.t === "Tổng cục")?.b).toBe(true);
    expect(runs.find((r) => r.t === "Ví Dụ")?.i).toBe(true);
    expect(runs.find((r) => r.t === "2")?.sup).toBe(true);
    expect(noteParasText(paras)[0]).toBe("Nguồn: Tổng cục Ví Dụ m2.");
  });

  it("khứ hồi: các đoạn đã sửa → HTML → trình soạn → cùng các đoạn; liên kết javascript: bị bỏ", () => {
    const paras = [[{ t: "Đậm", b: true }, { t: " và " }, { t: "liên kết", href: "https://vidu.example/" }, { t: " x" }, { t: "i", sub: true }], "Dòng <hai> & ba"];
    const html = noteParasHtml(paras as never);
    expect(html).toContain("&lt;hai&gt; &amp; ba");
    ed = new Editor({ extensions: noteExtensions(), content: html });
    expect(docToNoteParas(ed.state.doc)).toEqual(paras);
    expect(noteParasHtml([[{ t: "x", href: "javascript:alert(1)" }]])).not.toContain("javascript");
    expect(noteParasPrintHtml(["a"])).toBe('<p><sup class="tk-fnlabel"></sup> a</p>');
  });

  it("vùng chú thích trên trang soạn hiển thị chữ đậm của bản đã sửa", () => {
    const h = footnoteBody("4", "3", undefined, { "4": [[{ t: "Đậm", b: true }]] });
    expect(h).toContain('<sup class="dx-fnlab">3</sup> <strong>Đậm</strong>');
    // Bản sửa cũ (chữ thuần) vẫn hiển thị.
    expect(footnoteBody("4", "3", undefined, { "4": ["Thuần"] })).toContain("Thuần");
  });
});
