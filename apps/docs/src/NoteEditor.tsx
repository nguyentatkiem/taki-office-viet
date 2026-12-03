/**
 * Hộp sửa chú thích cuối trang có định dạng: trình soạn TipTap thu gọn (đoạn + đậm/nghiêng/gạch chân/chỉ số trên-dưới/
 * liên kết). Kết quả là các đoạn `NotePara` (chuỗi khi đoạn không có định dạng riêng, các run khi có) — lưu trong thuộc
 * tính `tkNotes` của tài liệu (có hoàn tác) và ghi vào word/footnotes.xml với w:rPr từng run (`editFootnotesXml`).
 */
import { useRef, useState, type CSSProperties } from "react";
import { EditorContent, Mark, useEditor } from "@tiptap/react";
import type { Node as PMNode } from "@tiptap/pm/model";
import StarterKit from "@tiptap/starter-kit";
import Underline from "@tiptap/extension-underline";
import { Button, Modal, escapeHtml } from "@taki/ui";
import type { NotePara, NoteRun, PrintInfo } from "@taki/docx-engine";

const NoteSup = Mark.create({
  name: "tkSup",
  excludes: "tkSub",
  parseHTML: () => [{ tag: "sup" }, { style: "vertical-align=super" }],
  renderHTML: () => ["sup", 0],
  addKeyboardShortcuts() {
    return { "Mod-.": () => this.editor.commands.toggleMark(this.name) };
  },
});

const NoteSub = Mark.create({
  name: "tkSub",
  excludes: "tkSup",
  parseHTML: () => [{ tag: "sub" }, { style: "vertical-align=sub" }],
  renderHTML: () => ["sub", 0],
  addKeyboardShortcuts() {
    return { "Mod-,": () => this.editor.commands.toggleMark(this.name) };
  },
});

const NoteLink = Mark.create({
  name: "tkLink",
  inclusive: false,
  addAttributes: () => ({ href: { default: null, parseHTML: (el) => (el as HTMLElement).getAttribute("href") } }),
  parseHTML: () => [{ tag: "a[href]" }],
  renderHTML: ({ HTMLAttributes }) => ["a", { href: HTMLAttributes.href, rel: "noopener noreferrer", class: "dx-note-link" }, 0],
});

/** Phần mở rộng của trình soạn chú thích thu gọn. */
export const noteExtensions = () => [
  StarterKit.configure({ heading: false, bulletList: false, orderedList: false, listItem: false, blockquote: false, codeBlock: false, code: false, horizontalRule: false, strike: false, hardBreak: false, dropcursor: false, gapcursor: false }),
  Underline,
  NoteSup,
  NoteSub,
  NoteLink,
];

const okHref = (h: string) => /^(https?:\/\/|mailto:)/i.test(h.trim());

/** HTML của một run (thoát ký tự; liên kết chỉ http/https/mailto). */
function runHtml(r: NoteRun): string {
  let h = escapeHtml(r.t);
  if (r.sup) h = `<sup>${h}</sup>`;
  if (r.sub) h = `<sub>${h}</sub>`;
  if (r.u) h = `<u>${h}</u>`;
  if (r.i) h = `<em>${h}</em>`;
  if (r.b) h = `<strong>${h}</strong>`;
  if (r.href && okHref(r.href)) h = `<a href="${escapeHtml(r.href)}">${h}</a>`;
  return h;
}

/** HTML các đoạn chú thích đã sửa; `lead` (nhãn) đặt đầu đoạn đầu. */
export function noteParasHtml(paras: NotePara[], lead = ""): string {
  const list = paras.length ? paras : [""];
  return list.map((p, i) => `<p>${i === 0 && lead ? `${lead} ` : ""}${typeof p === "string" ? escapeHtml(p) : p.map(runHtml).join("")}</p>`).join("");
}

/** Chữ thuần của các đoạn (bản PDF dự phòng, so sánh). */
export function noteParasText(paras: NotePara[]): string[] {
  return paras.map((p) => (typeof p === "string" ? p : p.map((r) => r.t).join("")));
}

/** HTML in (PDF/In) của chú thích đã sửa: nhãn ở `sup.tk-fnlabel` như bản dựng từ footnotes.xml. */
export function noteParasPrintHtml(paras: NotePara[]): string {
  return noteParasHtml(paras, '<sup class="tk-fnlabel"></sup>');
}

/** Nội dung ban đầu của hộp sửa: bản đã sửa, hoặc HTML đầy đủ của chú thích gốc (bỏ nhãn), hoặc chữ thuần. */
export function initialNoteHtml(id: string, print: PrintInfo | undefined, edits: Record<string, NotePara[]>): string {
  if (edits[id]) return noteParasHtml(edits[id]);
  const html = print?.footnotesHtml?.[id];
  if (html !== undefined) return html.replace(/<sup class="tk-fnlabel"><\/sup>\s*/g, "");
  return noteParasHtml(print?.footnotes?.[id] ?? []);
}

const sameFmt = (a: NoteRun, b: NoteRun) => !!a.b === !!b.b && !!a.i === !!b.i && !!a.u === !!b.u && !!a.sup === !!b.sup && !!a.sub === !!b.sub && (a.href ?? "") === (b.href ?? "");

/** Tài liệu của trình soạn thu gọn → các đoạn (đoạn không định dạng → chuỗi; bỏ đoạn trống đầu/cuối). */
export function docToNoteParas(doc: PMNode): NotePara[] {
  const out: NotePara[] = [];
  doc.descendants((block) => {
    if (!block.isTextblock) return true;
    const runs: NoteRun[] = [];
    block.forEach((t) => {
      if (!t.isText || !t.text) return;
      const r: NoteRun = { t: t.text };
      for (const m of t.marks) {
        if (m.type.name === "bold") r.b = true;
        else if (m.type.name === "italic") r.i = true;
        else if (m.type.name === "underline") r.u = true;
        else if (m.type.name === "tkSup") r.sup = true;
        else if (m.type.name === "tkSub") r.sub = true;
        else if (m.type.name === "tkLink" && m.attrs.href && okHref(String(m.attrs.href))) r.href = String(m.attrs.href).trim();
      }
      const last = runs[runs.length - 1];
      if (last && sameFmt(last, r)) last.t += r.t;
      else runs.push(r);
    });
    const plain = runs.every((r) => !r.b && !r.i && !r.u && !r.sup && !r.sub && !r.href);
    out.push(plain ? runs.map((r) => r.t).join("").replace(/\s+$/, "") : runs);
    return false;
  });
  const empty = (p: NotePara) => (typeof p === "string" ? !p.trim() : !p.some((r) => r.t.trim()));
  while (out.length && empty(out[0])) out.shift();
  while (out.length && empty(out[out.length - 1])) out.pop();
  return out;
}

type Fmt = "bold" | "italic" | "underline" | "tkSup" | "tkSub";
const TOOLS: { mark: Fmt; label: string; title: string; style?: CSSProperties }[] = [
  { mark: "bold", label: "Đ", title: "Đậm (Ctrl+B)", style: { fontWeight: 700 } },
  { mark: "italic", label: "N", title: "Nghiêng (Ctrl+I)", style: { fontStyle: "italic" } },
  { mark: "underline", label: "G", title: "Gạch chân (Ctrl+U)", style: { textDecoration: "underline" } },
  { mark: "tkSup", label: "x²", title: "Chỉ số trên (Ctrl+.)" },
  { mark: "tkSub", label: "x₂", title: "Chỉ số dưới (Ctrl+,)" },
];

/** Hộp sửa chú thích (định dạng từng chữ được giữ). */
export function NoteEditDialog({ id, label, initialHtml, onSave, onClose }: { id: string; label: string; initialHtml: string; onSave: (paras: NotePara[]) => void; onClose: () => void }) {
  const [, setTick] = useState(0);
  const [href, setHref] = useState("https://");
  /** Các đoạn lúc mở hộp (để biết người dùng có thật sự sửa không). */
  const initial = useRef<string | null>(null);
  const editor = useEditor({
    extensions: noteExtensions(),
    content: initialHtml || "<p></p>",
    autofocus: "end",
    editorProps: {
      attributes: { class: "dx-note-rich", role: "textbox", "aria-multiline": "true", "aria-label": `Nội dung chú thích ${id}`, lang: "vi", spellcheck: "false" },
      // Không mở liên kết khi bấm trong hộp sửa.
      handleClickOn: (_v, _p, _n, _np, e) => {
        if ((e.target as HTMLElement).closest("a")) e.preventDefault();
        return false;
      },
    },
    onCreate: ({ editor: ed }) => {
      initial.current = JSON.stringify(docToNoteParas(ed.state.doc));
    },
    onTransaction: () => setTick((t) => t + 1),
  });
  const apply = () => {
    if (!editor) return;
    const paras = docToNoteParas(editor.state.doc);
    // Không đổi gì → không ghi bản sửa (không đánh dấu tài liệu đã đổi).
    if (JSON.stringify(paras) === initial.current) onClose();
    else onSave(paras);
  };
  const active = (m: Fmt | "tkLink") => !!editor?.isActive(m);
  return (
    <Modal
      title={`Sửa chú thích cuối trang ${label}`}
      onClose={onClose}
      footer={
        <>
          <Button onClick={onClose}>Hủy</Button>
          <Button variant="primary" disabled={!editor} onClick={apply}>
            Áp dụng
          </Button>
        </>
      }
    >
      <div className="dx-note-tools" role="toolbar" aria-label="Định dạng chú thích">
        {TOOLS.map((t) => (
          <button
            key={t.mark}
            type="button"
            className={`dx-hf-seg${active(t.mark) ? " is-on" : ""}`}
            title={t.title}
            aria-label={t.title}
            aria-pressed={active(t.mark)}
            style={t.style}
            disabled={!editor}
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => editor?.chain().focus().toggleMark(t.mark).run()}
          >
            {t.label}
          </button>
        ))}
        <input className="tk-input dx-note-href" value={href} onChange={(e) => setHref(e.target.value)} aria-label="Địa chỉ liên kết" placeholder="https://…" spellCheck={false} />
        <button
          type="button"
          className="dx-hf-seg"
          title="Gắn liên kết cho phần chữ đang chọn (http, https, mailto)"
          disabled={!editor || !okHref(href) || !!editor?.state.selection.empty}
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => editor?.chain().focus().setMark("tkLink", { href: href.trim() }).run()}
        >
          Gắn liên kết
        </button>
        <button type="button" className="dx-hf-seg" title="Bỏ liên kết" disabled={!editor || !active("tkLink")} onMouseDown={(e) => e.preventDefault()} onClick={() => editor?.chain().focus().extendMarkRange("tkLink").unsetMark("tkLink").run()}>
          Bỏ liên kết
        </button>
      </div>
      <EditorContent editor={editor} className="dx-note-rich-wrap" />
      <p className="dx-note-hint">Enter: đoạn mới. Định dạng từng chữ (đậm, nghiêng, gạch chân, chỉ số, liên kết) được giữ khi lưu; kiểu đoạn và dấu tham chiếu của chú thích giữ nguyên.</p>
    </Modal>
  );
}
