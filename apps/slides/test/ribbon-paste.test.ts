// @vitest-environment happy-dom
// Nút Dán trên ruy-băng đọc bảng tạm hệ thống qua Main (window.taki.clipboard.readForPaste) và đi CÙNG đường dán với Ctrl+V:
// kiểm lược đồ chặt (decodeSystemClip), ảnh từ HTML (imageFromHtml), văn bản → hộp chữ; chặn khi có hộp thoại/trình chiếu. Dữ liệu hư cấu.
import { act, createElement, createRef } from "react";
import { createRoot } from "react-dom/client";
import { afterEach, describe, expect, it, vi } from "vitest";
import { loadPptx, type Shape } from "@taki/pptx-engine";
import { SlidesEditor, sliceChars } from "../src/SlidesEditor";
import { encodeSystemClip, shapeClipboard, slideClipboard } from "../src/clipboard";
import { fixture } from "../../../packages/pptx-engine/test/anim-fixture";

(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));
const EP = Element.prototype as unknown as { animate?: unknown };
if (!EP.animate) EP.animate = () => ({ cancel() {}, finished: Promise.resolve() });

type Payload = { taki?: string; image?: Uint8Array; html?: string; text?: string; tooLarge?: string[] };
const W = window as unknown as { taki?: { clipboard: { readForPaste: () => Promise<unknown> } } };
function bridge(r: { ok: true; value: Payload } | { ok: false; error: unknown }) {
  const fn = vi.fn(async () => r);
  W.taki = { clipboard: { readForPaste: fn } };
  return fn;
}

interface Handle {
  serialize(): Promise<Uint8Array>;
}
const cleanups: (() => Promise<void>)[] = [];
afterEach(async () => {
  for (const c of cleanups.splice(0)) await c();
  shapeClipboard.set(null as never);
  slideClipboard.set(null as never);
  delete W.taki;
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
  cleanups.push(async () => {
    await act(async () => root.unmount());
    el.remove();
  });
  return { el, ref, log };
}
const stage = (el: HTMLElement) => el.querySelector(".ps-stage") as HTMLElement;
const btn = (el: HTMLElement, text: string) => [...el.querySelectorAll("button")].find((b) => (b.getAttribute("aria-label") ?? "").includes(text) || (b.textContent ?? "").includes(text)) as HTMLButtonElement | undefined;
const click = async (b: Element | undefined | null) => {
  if (!b) throw new Error("không thấy nút");
  await act(async () => {
    (b as HTMLElement).click();
    await sleep(60);
  });
};
const tab = (el: HTMLElement, name: string) => [...el.querySelectorAll(".ps-tab")].find((t) => t.textContent?.includes(name));
const shapes = (el: HTMLElement) => [...stage(el).querySelectorAll("[data-shape]")];
const pasteBtn = (el: HTMLElement) => [...el.querySelectorAll("button.ps-big")].find((b) => b.textContent?.includes("Dán")) as HTMLButtonElement;
const box = (o: Partial<Shape>): Shape => ({ id: "b1", kind: "rect", name: "Khối cam", x: 914400, y: 914400, w: 2000000, h: 800000, rot: 0, editable: true, fill: "FF8800", line: { color: "1F4E79", width: 12700 }, paragraphs: [{ runs: [{ text: "Khối dán từ cửa sổ khác" }] }], ...o }) as Shape;
const SIZE = { cx: 9144000, cy: 6858000 };

describe("sliceChars — cắt không tách cặp thay thế", () => {
  it("emoji ở ranh giới bị bỏ nguyên vẹn, chuỗi ngắn giữ nguyên", () => {
    expect(sliceChars("ab😀", 3)).toBe("ab");
    expect(sliceChars("ab😀", 4)).toBe("ab😀");
    expect(sliceChars("abc", 2)).toBe("ab");
    expect(sliceChars("Việt", 10)).toBe("Việt");
  });
});

describe("nút Dán trên ruy-băng → bảng tạm hệ thống (qua Main)", () => {
  it("dữ liệu Taki từ cửa sổ khác: dán hình giữ màu nền/viền (qua decodeSystemClip)", async () => {
    const m = await mount();
    const json = encodeSystemClip({ kind: "shapes", size: SIZE, copyId: "khac", shapes: [box({})] }).json.replace(/"origin":"[^"]+"/, '"origin":"cua-so-khac"');
    const fn = bridge({ ok: true, value: { taki: json } });
    const n0 = shapes(m.el).length;
    await click(pasteBtn(m.el));
    expect(fn).toHaveBeenCalledTimes(1);
    expect(shapes(m.el).length).toBe(n0 + 1);
    const deck = (await loadPptx(await m.ref.current!.serialize())).deck;
    const s = deck.slides[0].shapes.find((x) => x.paragraphs?.[0]?.runs[0]?.text === "Khối dán từ cửa sổ khác");
    expect(s?.fill).toBe("FF8800");
    expect(s?.line?.color).toBe("1F4E79");
  });
  it("dữ liệu Taki sai lược đồ (ảnh tham chiếu ngoài) bị từ chối như Ctrl+V", async () => {
    const m = await mount();
    const bad = JSON.stringify({ v: 1, app: "taki-slides", origin: "x", copyId: "c", kind: "shapes", size: SIZE, shapes: [{ ...box({ kind: "image" }), image: { dataUri: "https://example.invalid/a.png" } }] });
    bridge({ ok: true, value: { taki: bad, text: "dự phòng" } });
    const n0 = shapes(m.el).length;
    const c0 = m.log.changed;
    await click(pasteBtn(m.el));
    expect(shapes(m.el).length).toBe(n0);
    expect(m.log.changed).toBe(c0);
    expect(m.log.notes.some((n) => n.startsWith("Không dán được"))).toBe(true);
  });
  it("chỉ có văn bản → hộp chữ mới", async () => {
    const m = await mount();
    bridge({ ok: true, value: { text: "Ghi chú dán từ ứng dụng khác" } });
    await click(pasteBtn(m.el));
    expect(shapes(m.el).some((s) => s.textContent?.includes("Ghi chú dán từ ứng dụng khác"))).toBe(true);
  });
  it("dữ liệu/ảnh quá lớn → báo, không dán gì", async () => {
    const m = await mount();
    bridge({ ok: true, value: { tooLarge: ["image"], text: "x" } });
    const n0 = shapes(m.el).length;
    await click(pasteBtn(m.el));
    expect(shapes(m.el).length).toBe(n0);
    expect(m.log.notes.some((n) => n.includes("quá lớn"))).toBe(true);
  });
  it("review #6: Main trả về rỗng → không dán lại đối tượng cũ trong bộ nhớ; Main từ chối → báo, không dán", async () => {
    const m = await mount();
    shapeClipboard.set({ source: {}, shapes: [box({ id: "mem", paragraphs: [{ runs: [{ text: "Trong cửa sổ" }] }] })] });
    const stale = () => shapes(m.el).filter((s) => s.textContent?.includes("Trong cửa sổ")).length;
    const c0 = m.log.changed;
    bridge({ ok: true, value: {} });
    await click(pasteBtn(m.el));
    expect(stale()).toBe(0);
    bridge({ ok: false, error: { code: "PERMISSION_DENIED" } });
    await click(pasteBtn(m.el));
    expect(stale()).toBe(0);
    expect(m.log.changed).toBe(c0);
    expect(m.log.notes.some((n) => n.includes("Không đọc được bảng tạm"))).toBe(true);
  });
  it("review #6: chỉ khi không có cầu nối hoặc lời gọi ném lỗi → bảng tạm trong cửa sổ", async () => {
    const m = await mount();
    shapeClipboard.set({ source: {}, shapes: [box({ id: "mem", paragraphs: [{ runs: [{ text: "Trong cửa sổ" }] }] })] });
    const stale = () => shapes(m.el).filter((s) => s.textContent?.includes("Trong cửa sổ")).length;
    W.taki = { clipboard: { readForPaste: vi.fn(async () => { throw new Error("ipc"); }) } };
    await click(pasteBtn(m.el));
    expect(stale()).toBe(1);
    delete W.taki;
    await click(pasteBtn(m.el));
    expect(stale()).toBe(2);
  });
  it("review #7: văn bản/HTML bị Main bỏ vì quá lớn → báo người dùng", async () => {
    const m = await mount();
    const n0 = shapes(m.el).length;
    bridge({ ok: true, value: { tooLarge: ["text"] } });
    await click(pasteBtn(m.el));
    bridge({ ok: true, value: { tooLarge: ["html"] } });
    await click(pasteBtn(m.el));
    expect(shapes(m.el).length).toBe(n0);
    expect(m.log.notes.filter((n) => n.includes("quá lớn")).length).toBe(2);
  });
  it("nhấn đúp Dán: lần thứ hai bị bỏ khi lần đầu chưa đọc xong (không dán hai lần)", async () => {
    const m = await mount();
    let release!: () => void;
    const gate = new Promise<void>((r) => (release = r));
    const fn = vi.fn(async () => {
      await gate;
      return { ok: true, value: { text: "Dán một lần" } };
    });
    W.taki = { clipboard: { readForPaste: fn } };
    await act(async () => {
      pasteBtn(m.el).click();
      pasteBtn(m.el).click();
      await sleep(10);
      release();
      await sleep(60);
    });
    expect(fn).toHaveBeenCalledTimes(1);
    expect(shapes(m.el).filter((s) => s.textContent?.includes("Dán một lần")).length).toBe(1);
  });
  it("review #2: đang sửa chữ + bảng tạm có cả Taki và văn bản → chèn văn bản vào ô đang sửa", async () => {
    const m = await mount();
    // Chọn rồi nhấn đúp hộp có chữ để vào chế độ sửa chữ.
    let editor: HTMLElement | null = null;
    for (const shape of shapes(m.el)) {
      if (!shape.textContent?.trim()) continue;
      shape.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, button: 0 }));
      await act(async () => {
        await sleep(20);
      });
      const s2 = stage(m.el).querySelector(".ps-sel") as HTMLElement | null;
      if (!s2) continue;
      await act(async () => {
        s2.dispatchEvent(new MouseEvent("dblclick", { bubbles: true }));
        await sleep(30);
      });
      editor = m.el.querySelector(".ps-inline-edit");
      if (editor) break;
    }
    expect(editor).toBeTruthy();
    editor!.focus();
    // happy-dom chưa cài isContentEditable cho phần tử contenteditable.
    if (!editor!.isContentEditable) Object.defineProperty(editor!, "isContentEditable", { value: true });
    const calls: [string, string][] = [];
    const orig = document.execCommand;
    document.execCommand = ((cmd: string, _u: boolean, v: string) => (calls.push([cmd, v]), true)) as typeof document.execCommand;
    try {
      const json = encodeSystemClip({ kind: "shapes", size: SIZE, copyId: "khac", shapes: [box({})] }).json;
      bridge({ ok: true, value: { taki: json, text: "Chữ thường 😀" } });
      const n0 = shapes(m.el).length;
      await click(pasteBtn(m.el));
      expect(calls).toEqual([["insertText", "Chữ thường 😀"]]);
      expect(shapes(m.el).length).toBe(n0);
    } finally {
      document.execCommand = orig;
    }
  });
  it("đang trình chiếu: không đọc bảng tạm, không dán", async () => {
    const m = await mount();
    const fn = bridge({ ok: true, value: { text: "KHÔNG ĐƯỢC DÁN" } });
    const ts = tab(m.el, "Trình chiếu");
    if (ts) await click(ts);
    await click(btn(m.el, "Từ đầu"));
    expect(m.el.querySelector(".ps-present")).toBeTruthy();
    const c0 = m.log.changed;
    // Ruy-băng nằm phía sau màn trình chiếu; gọi trực tiếp nút để chắc chắn bộ chặn hoạt động.
    const home = tab(m.el, "Trang đầu") ?? tab(m.el, "Trang chủ");
    if (home) (home as HTMLElement).click();
    await act(async () => {
      await sleep(30);
    });
    const b = pasteBtn(m.el);
    expect(b).toBeTruthy();
    await click(b);
    expect(fn).not.toHaveBeenCalled();
    expect(m.log.changed).toBe(c0);
  });
  it("hộp thoại biểu đồ đang mở: không đọc bảng tạm, không dán", async () => {
    const m = await mount();
    const fn = bridge({ ok: true, value: { text: "KHÔNG ĐƯỢC DÁN" } });
    const ins = tab(m.el, "Chèn");
    if (ins) await click(ins);
    await click(btn(m.el, "Biểu đồ ▾"));
    await click([...m.el.querySelectorAll("button[role=menuitem]")].find((b) => b.textContent?.includes("Biểu đồ")));
    expect(m.el.querySelector(".ps-chart-dialog")).toBeTruthy();
    const home = [...m.el.querySelectorAll(".ps-tab")][0] as HTMLElement;
    await click(home);
    const c0 = m.log.changed;
    await click(pasteBtn(m.el));
    expect(fn).not.toHaveBeenCalled();
    expect(m.log.changed).toBe(c0);
  });
});

describe("menu thả xuống của ribbon không bị khung ribbon cắt", () => {
  it("menu Biểu đồ / Hình dạng / Bảng đặt position: fixed ngay dưới nút", async () => {
    const m = await mount();
    const ins = tab(m.el, "Chèn");
    if (ins) await click(ins);
    await click(btn(m.el, "Biểu đồ ▾"));
    const menu = m.el.querySelector(".ps-menu") as HTMLElement;
    expect(menu).toBeTruthy();
    expect(menu.style.position).toBe("fixed");
    expect(menu.style.top).toMatch(/^\d+px$/);
    expect(menu.style.left).toMatch(/^\d+px$/);
  });
});
