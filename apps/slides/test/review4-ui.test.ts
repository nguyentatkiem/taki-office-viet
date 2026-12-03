// @vitest-environment happy-dom
// Hồi quy rà soát lượt 4 (trình biên tập PowerPoint): dán từ bảng tạm, dừng xem trước hoạt ảnh, xóa hình kích hoạt. Dữ liệu hư cấu.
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

describe("Rà soát lượt 4 — dán trong trình biên tập", () => {
  it("#3 bản trong bộ nhớ cũ (mã lần chép khác) không được dùng: giải mã JSON trên bảng tạm", async () => {
    const m = await mount();
    shapeClipboard.set({ source: {}, shapes: [textShape("old", "BẢN CŨ")], copyId: "cu" });
    const { json } = encodeSystemClip({ kind: "shapes", size: SIZE, copyId: "moi", shapes: [textShape("n1", "BẢN MỚI")] });
    await paste(stage(m.el), { [TAKI_CLIP_MIME]: json, "text/plain": "BẢN MỚI" });
    const t = shapeTexts(m.el).join("|");
    expect(t).toContain("BẢN MỚI");
    expect(t).not.toContain("BẢN CŨ");
  });
  it("#3 dán slide: bản slide cũ trong bộ nhớ (mã khác) bị bỏ qua", async () => {
    const m = await mount();
    slideClipboard.set({ source: {}, slides: [{ key: "o", path: null, hidden: false, shapes: [textShape("o1", "SLIDE CŨ")] }], copyId: "cu" });
    const { json } = encodeSystemClip({ kind: "slides", size: SIZE, copyId: "moi", slides: [{ key: "n", path: null, hidden: false, shapes: [textShape("n1", "SLIDE MỚI")] }] });
    await paste(m.el.querySelector(".ps-thumbs") as HTMLElement, { [TAKI_CLIP_MIME]: json });
    expect(m.el.querySelectorAll(".ps-thumb").length).toBe(2);
    const t = shapeTexts(m.el).join("|");
    expect(t).toContain("SLIDE MỚI");
    expect(t).not.toContain("SLIDE CŨ");
  });
  it("#4 bảng tạm chỉ có chữ: tạo hộp chữ (mỗi dòng một đoạn), không dán đối tượng cũ trong bộ nhớ", async () => {
    const m = await mount();
    shapeClipboard.set({ source: {}, shapes: [textShape("old", "BẢN CŨ")], copyId: "cu" });
    const n0 = shapeTexts(m.el).length;
    await paste(stage(m.el), { "text/plain": "Dòng một\r\nDòng hai" });
    const t = shapeTexts(m.el);
    expect(t.length).toBe(n0 + 1);
    expect(t.join("|")).not.toContain("BẢN CŨ");
    const sl = (await loadPptx(await m.ref.current!.serialize())).deck.slides[0];
    const box = sl.shapes.find((s) => s.paragraphs?.[0]?.runs[0]?.text === "Dòng một");
    expect(box?.paragraphs?.map((p) => p.runs.map((r) => r.text).join(""))).toEqual(["Dòng một", "Dòng hai"]);
  });
  it("#4 bảng tạm trống: không làm gì", async () => {
    const m = await mount();
    shapeClipboard.set({ source: {}, shapes: [textShape("old", "BẢN CŨ")], copyId: "cu" });
    const c0 = m.log.changed;
    await paste(stage(m.el), { "text/plain": "   " });
    expect(m.log.changed).toBe(c0);
  });
  it("#5 bản chép quá lớn (đánh dấu, mã khác bản trong bộ nhớ): cảnh báo, không dán ảnh HTML thay cho slide", async () => {
    const m = await mount();
    const big = textShape("b", "x".repeat(17 * 1024 * 1024));
    const { json, oversize } = encodeSystemClip({ kind: "shapes", size: SIZE, copyId: "khac", shapes: [big] });
    expect(oversize).toBe(true);
    const png = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
    const c0 = m.log.changed;
    await paste(stage(m.el), { [TAKI_CLIP_MIME]: json, "text/html": `<img src="${png}">` });
    expect(m.log.changed).toBe(c0);
    expect(m.log.notes.some((n) => n.includes("quá lớn"))).toBe(true);
  });
});

describe("Rà soát lượt 4 — dừng xem trước hoạt ảnh", () => {
  async function startPreview(m: Awaited<ReturnType<typeof mount>>) {
    await click(tab(m.el, "Hoạt ảnh"));
    await click(btn(m.el, "Xem trước"));
    expect(stage(m.el).getAttribute("data-anim-scope")).toBeTruthy();
    expect(btn(m.el, "Dừng")).toBeTruthy();
  }
  const stopped = (m: Awaited<ReturnType<typeof mount>>) => {
    expect(m.el.querySelector("[data-anim-scope]")).toBeNull();
    expect(btn(m.el, "Dừng")).toBeFalsy();
  };
  it("#6 sửa slide (nhân bản → slide mới cùng mã hình) dừng xem trước", async () => {
    const m = await mount();
    await startPreview(m);
    await click(btn(m.el, "Nhân bản slide"));
    stopped(m);
  });
  it("#6 đổi slide dừng xem trước", async () => {
    const m = await mount();
    await click(btn(m.el, "Nhân bản slide"));
    await click(m.el.querySelectorAll(".ps-thumb-card")[0]);
    await startPreview(m);
    const thumbs = m.el.querySelector(".ps-thumbs") as HTMLElement;
    await act(async () => {
      thumbs.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", bubbles: true, cancelable: true }));
      await sleep(30);
    });
    stopped(m);
  });
  it("#6 đóng trình biên tập dừng xem trước (gỡ style tạm)", async () => {
    const m = await mount();
    await startPreview(m);
    const st = stage(m.el);
    await m.unmount();
    expect(st.getAttribute("data-anim-scope")).toBeNull();
    expect(st.querySelector("style")).toBeNull();
  });
});

describe("Rà soát lượt 4 — xóa hình kích hoạt", () => {
  it("#7 xóa hình kích hoạt bỏ cả hiệu ứng 'khi bấm vào hình' trỏ tới nó (không ghi interactiveSeq mồ côi)", async () => {
    const m = await mount();
    const before = (await loadPptx(await m.ref.current!.serialize())).deck.slides[0];
    const trig = before.anims!.find((a) => a.onShape)!.onShape!;
    const el = stage(m.el).querySelector(`[data-shape="${trig}"]`) as HTMLElement;
    await act(async () => {
      el.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, button: 0 }));
      el.dispatchEvent(new PointerEvent("pointerup", { bubbles: true, button: 0 }));
      await sleep(30);
    });
    await act(async () => {
      stage(m.el).dispatchEvent(new KeyboardEvent("keydown", { key: "Delete", bubbles: true, cancelable: true }));
      await sleep(30);
    });
    const out = await m.ref.current!.serialize();
    const after = (await loadPptx(out)).deck.slides[0];
    expect(after.shapes.some((s) => s.id === trig)).toBe(false);
    expect(after.anims!.some((a) => a.onShape)).toBe(false);
    const xml = await (await JSZip.loadAsync(out)).file("ppt/slides/slide1.xml")!.async("string");
    expect(xml).not.toContain("interactiveSeq");
  });
});
