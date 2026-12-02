/** Gắn <WordEditor> thật (React + happy-dom) để test hồi quy lưu đè — dữ liệu hư cấu. */
import { act, createElement, createRef } from "react";
import { createRoot } from "react-dom/client";
import { readFileSync } from "node:fs";
import path from "node:path";
import JSZip from "jszip";
import { WordEditor } from "../src/WordEditor";
(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;

export const notes: string[] = [];
export const host = {
  changed() {},
  notify(m: string) {
    notes.push(m);
  },
  setStatus() {},
  confirm: async () => true,
  command() {},
  saveOutput: async () => true,
  kv: { get: async () => null, set: async () => undefined },
};
const tick = (ms = 30) => new Promise((r) => setTimeout(r, ms));

/** Tệp mẫu nhiều tính năng (sinh bởi fixtures/mk-review-hand.py). */
export function handDocx(): Uint8Array {
  return new Uint8Array(readFileSync(path.resolve(__dirname, "../../../packages/docx-engine/test/fixtures/review-hand.docx")));
}

export interface Mounted {
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  ed: any;
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  ref: { current: any };
  div: HTMLElement;
  doc: Record<string, unknown>;
  render: (d: Record<string, unknown>) => Promise<void>;
  save: () => Promise<Uint8Array>;
  unmount: () => Promise<void>;
}

export async function mount(bytes: Uint8Array | null): Promise<Mounted> {
  const doc = { docId: "d" + Math.random(), format: "docx", displayName: "a.docx", bytes, readOnly: false, warnings: [] as string[] };
  const div = document.createElement("div");
  document.body.appendChild(div);
  const root = createRoot(div);
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  const ref = createRef<any>();
  const render = async (d: Record<string, unknown>) => {
    await act(async () => root.render(createElement(WordEditor as never, { ref, doc: d, host, active: true } as never)));
    for (let i = 0; i < 15; i++) await act(async () => void (await tick()));
  };
  await render(doc);
  for (let i = 0; i < 80 && !div.querySelector(".ProseMirror"); i++) await act(async () => void (await tick()));
  await act(async () => void (await tick()));
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  const ed = (div.querySelector(".ProseMirror") as any).editor;
  return {
    ed,
    ref,
    div,
    doc,
    render,
    save: () => ref.current.serialize(),
    unmount: () => act(async () => root.unmount()),
  };
}

// eslint-disable-next-line @typescript-eslint/no-explicit-any
export function posAfter(ed: any, needle: string): number {
  let found = -1;
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  ed.state.doc.descendants((n: any, pos: number) => {
    if (found >= 0 || !n.isText) return found < 0;
    const i = (n.text ?? "").indexOf(needle);
    if (i >= 0) found = pos + i + needle.length;
    return false;
  });
  return found;
}

export async function partXml(bytes: Uint8Array, name = "word/document.xml"): Promise<string> {
  return (await (await JSZip.loadAsync(bytes)).file(name)!.async("string")) as string;
}
