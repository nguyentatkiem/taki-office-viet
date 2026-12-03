// @vitest-environment happy-dom
// Hồi quy tự kiểm tra 0.7: Ctrl+V không được dán vào slide phía sau hộp thoại hoặc khi đang trình chiếu. Dữ liệu hư cấu.
import { act, createElement, createRef } from "react";
import { createRoot } from "react-dom/client";
import JSZip from "jszip";
import { afterEach, describe, expect, it } from "vitest";
import { loadPptx, type Shape } from "@taki/pptx-engine";
import { SlidesEditor } from "../src/SlidesEditor";
import { TAKI_CLIP_MIME, encodeSystemClip, shapeClipboard, slideClipboard } from "../src/clipboard";
import { fixture } from "../../../packages/pptx-engine/test/anim-fixture";

(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));
// happy-dom không có Web Animations: giả lập tối thiểu để xem trước chạy được.
const EP = Element.prototype as unknown as { animate?: unknown };
if (!EP.animate) EP.animate = () => ({ cancel() {}, finished: Promise.resolve() });

interface Handle {
  serialize(): Promise<Uint8Array>;
}
let cleanups: (() => Promise<void>)[] = [];
afterEach(async () => {
  for (const c of cleanups.splice(0)) await c();
  shapeClipboard.set(null as never);
  slideClipboard.set(null as never);
});

async function mount() {
  const bytes = await fixture();
  const log = { changed: 0, notes: [] as string[] };
  const host = { changed: () => log.changed++, notify: (m: string) => log.notes.push(m), setStatus: () => {}, confirm: async () => true, command: () => {}, saveOutput: async () => true };
  const ref = createRef<Handle>();
  const el = document.createElement("div");
  document.body.appendChild(el);
  const root = createRoot(el);
  await act(async () =>
    root.render(createElement(SlidesEditor as never, { ref, doc: { docId: "x", format: "pptx", displayName: "a.pptx", bytes, readOnly: false, warnings: [] }, host, active: true })),
  );
  await act(async () => {
    await sleep(500);
  });
  let alive = true;
  const unmount = async () => {
    if (!alive) return;
    alive = false;
    await act(async () => root.unmount());
    el.remove();
  };
  cleanups.push(unmount);
  return { el, ref, log, unmount };
}

const stage = (el: HTMLElement) => el.querySelector(".ps-stage") as HTMLElement;
const btn = (el: HTMLElement, text: string) =>
  [...el.querySelectorAll("button")].find((b) => (b.getAttribute("aria-label") ?? "").includes(text) || (b.textContent ?? "").includes(text)) as HTMLButtonElement | undefined;
const click = async (b: Element | undefined | null) => {
  if (!b) throw new Error("không thấy nút");
  await act(async () => {
    (b as HTMLElement).click();
    await sleep(30);
  });
};
const tab = (el: HTMLElement, name: string) => [...el.querySelectorAll(".ps-tab")].find((t) => t.textContent?.includes(name));
const shapeTexts = (el: HTMLElement) => [...stage(el).querySelectorAll("[data-shape]")].map((s) => s.textContent ?? "");

/** Gửi sự kiện dán (Chromium gửi tới body; trình biên tập xét phần tử đang focus). */
async function paste(focus: HTMLElement, data: Record<string, string>) {
  focus.focus();
  const ev = new Event("paste", { bubbles: true, cancelable: true }) as ClipboardEvent;
  Object.defineProperty(ev, "clipboardData", { value: { getData: (t: string) => data[t] ?? "", files: [] } });
  await act(async () => {
    document.body.dispatchEvent(ev);
    await sleep(50);
  });
}
const textShape = (id: string, text: string): Shape => ({ id, kind: "text", name: text, x: 914400, y: 914400, w: 3000000, h: 600000, rot: 0, editable: true, fill: null, paragraphs: [{ runs: [{ text }] }] }) as Shape;
const SIZE = { cx: 9144000, cy: 6858000 };

describe("dán từ bảng tạm hệ thống: chặn khi có hộp thoại / trình chiếu", () => {
  it("hộp thoại biểu đồ đang mở: không thêm hình, không đánh dấu đã sửa", async () => {
    const m = await mount();
    const ins = tab(m.el, "Chèn");
    if (ins) await click(ins);
    await click(btn(m.el, "Biểu đồ ▾"));
    await click([...m.el.querySelectorAll("button[role=menuitem]")].find((b) => b.textContent?.includes("Biểu đồ")));
    const dlg = m.el.querySelector(".ps-chart-dialog") as HTMLElement;
    expect(dlg).toBeTruthy();
    const n0 = shapeTexts(m.el).length;
    const c0 = m.log.changed;
    await paste(dlg.querySelector("button") as HTMLElement, { "text/plain": "DÁN SAU HỘP THOẠI" });
    expect(shapeTexts(m.el).length).toBe(n0);
    expect(m.log.changed).toBe(c0);
    expect(m.el.querySelector(".ps-chart-dialog")).toBeTruthy();
  });
  it("đang trình chiếu: không thêm hộp chữ vào bản trình bày", async () => {
    const m = await mount();
    const c0 = m.log.changed;
    const ts = tab(m.el, "Trình chiếu");
    if (ts) await click(ts);
    await click(btn(m.el, "Từ đầu"));
    const pr = m.el.querySelector(".ps-present") as HTMLElement;
    expect(pr).toBeTruthy();
    await paste(pr, { "text/plain": "DÁN KHI TRÌNH CHIẾU" });
    expect(m.log.changed).toBe(c0);
    const deck = (await loadPptx(await m.ref.current!.serialize())).deck;
    expect(deck.slides.flatMap((s) => s.shapes.map((x) => x.paragraphs?.[0]?.runs[0]?.text ?? "")).filter((t) => t.includes("TRÌNH CHIẾU"))).toEqual([]);
  });
  it("vẫn dán bình thường khi không có hộp thoại", async () => {
    const m = await mount();
    const n0 = shapeTexts(m.el).length;
    await paste(stage(m.el), { "text/plain": "DÁN BÌNH THƯỜNG" });
    expect(shapeTexts(m.el).length).toBe(n0 + 1);
  });
});
