import { useEffect, useImperativeHandle, useRef, forwardRef } from "react";
import { basicSetup } from "codemirror";
import { EditorView, keymap } from "@codemirror/view";
import { Compartment, EditorState, type Extension } from "@codemirror/state";
import { indentWithTab, redo, undo } from "@codemirror/commands";
import { openSearchPanel } from "@codemirror/search";

/** Khung soạn mã nguồn CodeMirror 6 dùng chung cho HTML và Markdown. */
export interface SourcePaneHandle {
  view: EditorView | null;
  getText(): string;
  /** Thay toàn bộ văn bản bằng một giao dịch (một bước hoàn tác). */
  replaceAll(text: string): void;
  undo(): void;
  redo(): void;
  find(): void;
  focus(): void;
  scrollToLine(line: number): void;
}

const theme = EditorView.theme({
  "&": { height: "100%", fontSize: "var(--src-font, 13.5px)", backgroundColor: "var(--surface)", color: "var(--text)" },
  ".cm-scroller": { fontFamily: "var(--font-mono)", lineHeight: "1.55" },
  ".cm-gutters": { backgroundColor: "var(--surface-2)", color: "var(--text-3)", borderRight: "1px solid var(--border)" },
  ".cm-activeLine": { backgroundColor: "color-mix(in srgb, var(--accent) 6%, transparent)" },
  ".cm-activeLineGutter": { backgroundColor: "color-mix(in srgb, var(--accent) 10%, transparent)" },
  "&.cm-focused .cm-cursor": { borderLeftColor: "var(--text)" },
  "&.cm-focused .cm-selectionBackground, .cm-selectionBackground, ::selection": { backgroundColor: "color-mix(in srgb, var(--accent) 28%, transparent) !important" },
  ".cm-panels": { backgroundColor: "var(--surface-2)", color: "var(--text)", borderColor: "var(--border)" },
  ".cm-panels input, .cm-panels button": { fontFamily: "var(--font-ui)" },
  ".cm-searchMatch": { backgroundColor: "color-mix(in srgb, #f5c400 35%, transparent)" },
  ".cm-searchMatch-selected": { backgroundColor: "color-mix(in srgb, #f58a00 45%, transparent)" },
});

export const SourcePane = forwardRef<SourcePaneHandle, {
  initial: string;
  language: Extension;
  readOnly: boolean;
  onChange: (text: string) => void;
  onScrollLine?: (line: number) => void;
  /** Vị trí con trỏ (1-based) cho thanh trạng thái. */
  onCursor?: (line: number, col: number) => void;
  label: string;
}>(function SourcePane({ initial, language, readOnly, onChange, onScrollLine, onCursor, label }, ref) {
  const host = useRef<HTMLDivElement>(null);
  const viewRef = useRef<EditorView | null>(null);
  const cb = useRef({ onChange, onScrollLine, onCursor });
  cb.current = { onChange, onScrollLine, onCursor };
  const roComp = useRef(new Compartment());

  useEffect(() => {
    const view = new EditorView({
      parent: host.current!,
      state: EditorState.create({
        doc: initial,
        extensions: [
          basicSetup,
          keymap.of([indentWithTab]),
          language,
          theme,
          EditorView.lineWrapping,
          roComp.current.of([EditorState.readOnly.of(readOnly), EditorView.editable.of(!readOnly)]),
          EditorView.contentAttributes.of({ "aria-label": label, spellcheck: "false" }),
          EditorView.updateListener.of((u) => {
            if (u.docChanged) cb.current.onChange(u.state.doc.toString());
            if (u.docChanged || u.selectionSet) {
              const head = u.state.selection.main.head;
              const line = u.state.doc.lineAt(head);
              cb.current.onCursor?.(line.number, head - line.from + 1);
            }
          }),
          EditorView.domEventHandlers({
            scroll: (_e, v) => {
              const top = v.lineBlockAtHeight(v.scrollDOM.scrollTop);
              cb.current.onScrollLine?.(v.state.doc.lineAt(top.from).number - 1);
            },
          }),
        ],
      }),
    });
    viewRef.current = view;
    return () => {
      view.destroy();
      viewRef.current = null;
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  useEffect(() => {
    viewRef.current?.dispatch({ effects: roComp.current.reconfigure([EditorState.readOnly.of(readOnly), EditorView.editable.of(!readOnly)]) });
  }, [readOnly]);

  useImperativeHandle(ref, () => ({
    get view() {
      return viewRef.current;
    },
    getText: () => viewRef.current?.state.doc.toString() ?? initial,
    replaceAll: (text) => {
      const v = viewRef.current;
      if (!v) return;
      v.dispatch({ changes: { from: 0, to: v.state.doc.length, insert: text } });
    },
    undo: () => viewRef.current && undo(viewRef.current),
    redo: () => viewRef.current && redo(viewRef.current),
    find: () => viewRef.current && openSearchPanel(viewRef.current),
    focus: () => viewRef.current?.focus(),
    scrollToLine: (line) => {
      const v = viewRef.current;
      if (!v) return;
      const l = v.state.doc.line(Math.min(Math.max(1, line + 1), v.state.doc.lines));
      v.dispatch({ selection: { anchor: l.from }, effects: EditorView.scrollIntoView(l.from, { y: "start" }) });
    },
  }));

  return <div className="hx-source" ref={host} />;
});
