// @vitest-environment happy-dom
// Chạy chữ theo từ/chữ cái khi trình chiếu và xem trước (tách lúc vẽ, không đổi mô hình); tùy chọn trong ngăn hoạt ảnh;
// âm thanh nhúng khi xem trước. Dữ liệu hư cấu.
import { act, createElement } from "react";
import { createRoot } from "react-dom/client";
import { renderToStaticMarkup } from "react-dom/server";
import { describe, expect, it, vi } from "vitest";
import { ITERATE_ZERO_DURATION_MS, iterateGap, iterateUnits, MAX_ITERATE_UNITS, type Shape, type SlideAnimation } from "@taki/pptx-engine";
import { AnimPane } from "../src/AnimPane";
import { cleanIterate, playStep, previewAnimations, splitFor, unitGroups } from "../src/animPlay";
import { AnimSplitContext, ShapeView, splitParaRuns } from "../src/render";
import type { DesignState, SlideActions } from "../src/actions";

(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
const size = { cx: 9144000, cy: 6858000 };
const shape: Shape = {
  id: "s1", kind: "text", name: "Tiêu đề", x: 914400, y: 914400, w: 6000000, h: 1500000, rot: 0, editable: true, fill: null,
  paragraphs: [{ runs: [{ text: "Chào " }, { text: "Việt ", b: true }, { text: "Nam".normalize("NFD") + " ạ", u: true }] }, { runs: [{ text: "Đoạn hai" }] }],
};
const A = (p: Partial<SlideAnimation>): SlideAnimation => ({ id: "a1", target: "s1", cls: "entr", preset: "fade", trigger: "click", duration: 500, delay: 0, ...p });

function renderShape(split: ReturnType<typeof splitFor>): HTMLElement {
  const el = document.createElement("div");
  el.innerHTML = renderToStaticMarkup(createElement(AnimSplitContext.Provider, { value: split }, createElement(ShapeView, { shape })));
  return el;
}

function mockAnimate() {
  const calls: { el: Element; delay: number }[] = [];
  const orig = (Element.prototype as unknown as { animate?: unknown }).animate;
  (Element.prototype as unknown as { animate: unknown }).animate = function (this: Element, _k: unknown, o: KeyframeAnimationOptions) {
    calls.push({ el: this, delay: Number(o.delay ?? 0) });
    return { cancel() {}, finished: Promise.resolve() };
  };
  return { calls, restore: () => ((Element.prototype as unknown as { animate: unknown }).animate = orig) };
}

describe("tách chữ lúc vẽ", () => {
  it("splitParaRuns: ranh giới theo cả đoạn — từ trải qua hai run là một phần tử", () => {
    const p = { runs: [{ text: "Xin ch" }, { text: "ào bạn" }] };
    expect(splitParaRuns(p, "wd")).toEqual([
      [{ run: 0, text: "Xin", unit: 0, word: 0 }, { run: 0, text: " ", unit: null, word: null }, { run: 0, text: "ch", unit: 1, word: 1 }],
      [{ run: 1, text: "ào", unit: 1, word: 1 }, { run: 1, text: " ", unit: null, word: null }, { run: 1, text: "bạn", unit: 2, word: 2 }],
    ]);
    // Theo chữ cái: mỗi chữ cái biết từ chứa nó (kể cả từ trải qua hai run).
    const lt = splitParaRuns(p, "lt").flat().filter((x) => x.unit !== null);
    expect(lt.map((x) => x.word)).toEqual([0, 0, 0, 1, 1, 1, 1, 2, 2, 2]);
  });
  it("review #5: hình tách theo chữ cái (hiệu ứng khác) — hiệu ứng theo từ vẫn chạy theo từ (gộp [data-anim-w])", () => {
    const m = mockAnimate();
    try {
      const wd = A({ id: "w", iterate: { type: "wd", pct: 0.1 } });
      const lt = A({ id: "l", para: 1, iterate: { type: "lt", pct: 0.1 } });
      const root = renderShape(splitFor([wd, lt]));
      // Đoạn 1 tách theo chữ cái vì hiệu ứng "lt" — nhưng nhóm theo từ vẫn là 2 từ.
      expect(root.querySelectorAll('[data-para="1"] [data-anim-u]')).toHaveLength(7);
      expect(unitGroups(root.querySelector("[data-shape]") as HTMLElement, "wd")).toHaveLength(6);
      playStep(root, { anims: [wd, lt], step: 1, play: 0 }, [shape], size)();
      // 6 từ (khớp iterateUnits) → 6 mốc thời gian 0..250 ms.
      expect([...new Set(m.calls.map((c) => c.delay))]).toEqual([0, 50, 100, 150, 200, 250]);
      const p1 = m.calls.filter((c) => c.el.closest('[data-para="1"]'));
      expect(p1.filter((c) => c.delay === 200).map((c) => c.el.textContent).join("")).toBe("Đoạn");
      expect(p1.filter((c) => c.delay === 250).map((c) => c.el.textContent).join("")).toBe("hai");
    } finally {
      m.restore();
    }
  });
  it("cắt ngưỡng: quá MAX_ITERATE_UNITS phần tử/hình → không tách lúc vẽ và tính thời gian như 1 phần tử", () => {
    const big: Shape = { ...shape, id: "big", paragraphs: [{ runs: [{ text: "a ".repeat(MAX_ITERATE_UNITS + 1) }] }] };
    const a = A({ target: "big", iterate: { type: "wd", pct: 0.1 } });
    expect(iterateUnits(a, big)).toBe(1);
    const el = document.createElement("div");
    el.innerHTML = renderToStaticMarkup(createElement(AnimSplitContext.Provider, { value: splitFor([a]) }, createElement(ShapeView, { shape: big })));
    expect(el.querySelectorAll("[data-anim-u]")).toHaveLength(0);
    const ok: Shape = { ...big, paragraphs: [{ runs: [{ text: "a ".repeat(MAX_ITERATE_UNITS) }] }] };
    expect(iterateUnits(a, ok)).toBe(MAX_ITERATE_UNITS);
  });
  it("không có Provider (soạn/ảnh thu nhỏ/PDF): không tách; có: mỗi từ một phần tử, chữ giữ nguyên, định dạng run giữ nguyên", () => {
    const plain = renderShape(null);
    expect(plain.querySelectorAll("[data-anim-u]")).toHaveLength(0);
    const el = renderShape(splitFor([A({ iterate: { type: "wd", pct: 0.1 } })]));
    expect(el.textContent).toBe(plain.textContent);
    const p0 = el.querySelector('[data-para="0"]') as HTMLElement;
    expect([...p0.querySelectorAll("[data-anim-u]")].map((u) => u.textContent)).toEqual(["Chào", "Việt", "Nam".normalize("NFD"), "ạ"]);
    // Gạch chân của run vẫn áp lên phần tử inline-block.
    expect((p0.querySelectorAll("[data-anim-u]")[2] as HTMLElement).style.textDecoration).toBe("underline");
    expect(unitGroups(el.querySelector("[data-shape]") as HTMLElement)).toHaveLength(6); // 4 từ đoạn 1 + 2 từ đoạn 2
  });
  it("theo chữ cái: dấu tổ hợp (NFD) không tách khỏi chữ gốc; chữ cái của một từ nằm trong khối không ngắt dòng", () => {
    const el = renderShape(splitFor([A({ iterate: { type: "lt" }, para: 0 })]));
    const units = [...el.querySelectorAll('[data-para="0"] [data-anim-u]')].map((u) => u.textContent!);
    expect(units.join("")).toBe("ChàoViệt" + "Nam".normalize("NFD") + "ạ");
    expect(units.every((u) => !/^\p{M}/u.test(u))).toBe(true);
    expect(units).toHaveLength(4 + 4 + 3 + 1);
    expect((el.querySelector('[data-para="0"] [data-anim-u]')!.parentElement as HTMLElement).style.whiteSpace).toBe("nowrap");
    // Hiệu ứng theo đoạn 0: đoạn 1 không tách.
    expect(el.querySelectorAll('[data-para="1"] [data-anim-u]')).toHaveLength(0);
  });
});

describe("phát theo từ/chữ cái", () => {
  it("mỗi phần tử một hiệu ứng, lệch nhau tmPct × thời lượng; chạy ngược đảo thứ tự", () => {
    const m = mockAnimate();
    try {
      const anim = A({ iterate: { type: "wd", pct: 0.2 }, para: 0 });
      const root = renderShape(splitFor([anim]));
      playStep(root, { anims: [anim], step: 1, play: 0 }, [shape], size)();
      expect(m.calls.map((c) => [c.el.textContent, c.delay])).toEqual([["Chào", 0], ["Việt", 100], ["Nam".normalize("NFD"), 200], ["ạ", 300]]);
      m.calls.length = 0;
      const back = A({ iterate: { type: "wd", ms: 30, backwards: true }, para: 0 });
      playStep(renderShape(splitFor([back])), { anims: [back], step: 1, play: 0 }, [shape], size)();
      expect(m.calls.map((c) => c.delay)).toEqual([0, 30, 60, 90]);
      expect(m.calls[0].el.textContent).toBe("ạ");
    } finally {
      m.restore();
    }
  });
  it("review #4: khung hình theo phần tử chữ — vào: ẩn tới lúc phần tử đầu bắt đầu; thoát: ẩn khi phần tử cuối xong", () => {
    const m = mockAnimate();
    const opts: { el: Element; o: KeyframeAnimationOptions; kf: unknown }[] = [];
    const orig = (Element.prototype as unknown as { animate: unknown }).animate;
    (Element.prototype as unknown as { animate: unknown }).animate = function (this: Element, kf: unknown, o: KeyframeAnimationOptions) {
      opts.push({ el: this, o, kf });
      return { cancel() {}, finished: Promise.resolve() };
    };
    try {
      const s0 = A({ id: "a0", target: "s0" });
      const a1 = A({ trigger: "after", iterate: { type: "wd", pct: 0.1 } });
      const root = renderShape(splitFor([a1]));
      root.insertAdjacentHTML("beforeend", '<div data-shape="s0">x</div>');
      const shapes = [shape, { ...shape, id: "s0", paragraphs: [{ runs: [{ text: "x" }] }] }];
      playStep(root, { anims: [s0, a1], step: 1, play: 0 }, shapes, size)();
      const node = root.querySelector('[data-shape="s1"]')!;
      const onNode = opts.filter((c) => c.el === node);
      expect(onNode).toHaveLength(1);
      expect(onNode[0].kf).toEqual([{ visibility: "hidden" }, { visibility: "hidden" }]);
      expect(onNode[0].o).toMatchObject({ duration: 500, fill: "none" });
      // Phần tử đầu bắt đầu đúng lúc khung hiện.
      expect(Math.min(...opts.filter((c) => node.contains(c.el) && c.el !== node).map((c) => Number(c.o.delay)))).toBe(500);
      opts.length = 0;
      const ex = A({ cls: "exit", iterate: { type: "wd", pct: 0.2 } }); // 6 từ, 500 ms, trễ 100 → xong lúc 1000
      playStep(renderShape(splitFor([ex])), { anims: [ex], step: 1, play: 0 }, [shape], size)();
      const n2 = opts.filter((c) => (c.el as HTMLElement).getAttribute?.("data-shape") === "s1");
      expect(n2).toHaveLength(1);
      expect(n2[0].o).toMatchObject({ delay: 1000, fill: "forwards" });
      expect(n2[0].kf).toEqual([{ visibility: "hidden" }, { visibility: "hidden" }]);
    } finally {
      (Element.prototype as unknown as { animate: unknown }).animate = orig;
      m.restore();
    }
  });
  it("“sau hiệu ứng trước” chờ hết các phần tử; chưa tách chữ → chạy cả đối tượng", () => {
    const m = mockAnimate();
    try {
      const a1 = A({ iterate: { type: "wd", pct: 0.1 } }); // 6 từ, 500 ms, trễ 50 ms → 750 ms
      const a2 = A({ id: "a2", target: "s2", trigger: "after" });
      const root = renderShape(splitFor([a1]));
      root.insertAdjacentHTML("beforeend", '<div data-shape="s2">x</div>');
      playStep(root, { anims: [a1, a2], step: 1, play: 0 }, [shape, { ...shape, id: "s2", paragraphs: [{ runs: [{ text: "x" }] }] }], size)();
      expect(m.calls.at(-1)).toMatchObject({ delay: 750 });
      expect(m.calls).toHaveLength(7);
      m.calls.length = 0;
      playStep(renderShape(null), { anims: [a1], step: 1, play: 0 }, [shape], size)();
      expect(m.calls).toHaveLength(1);
      expect((m.calls[0].el as HTMLElement).getAttribute("data-shape")).toBe("s1");
    } finally {
      m.restore();
    }
  });
});

describe("review #3: Xuất hiện (thời lượng 0) theo từ/chữ cái", () => {
  it("iterateGap không bằng 0; cleanIterate đổi % sang ms (p:tmAbs) và giữ chạy ngược", () => {
    const ap = A({ preset: "appear", duration: 0, iterate: { type: "lt", pct: 0.1 } });
    expect(iterateGap(ap)).toBe(ITERATE_ZERO_DURATION_MS);
    expect(cleanIterate({ type: "lt", pct: 0.1 }, 0)).toEqual({ type: "lt", ms: ITERATE_ZERO_DURATION_MS });
    expect(cleanIterate({ type: "wd", pct: 0.25, backwards: true }, 500)).toEqual({ type: "wd", pct: 0.25, backwards: true });
    expect(cleanIterate({ type: "wd", ms: 120 }, 0)).toEqual({ type: "wd", ms: 120 });
    expect(cleanIterate({ type: "wd", ms: 1e9 }, 500)).toEqual({ type: "wd", ms: 60000 });
  });
  it("phát: các chữ cái lệch nhau 50 ms", () => {
    const calls: number[] = [];
    const orig = (Element.prototype as unknown as { animate?: unknown }).animate;
    (Element.prototype as unknown as { animate: unknown }).animate = function (_k: unknown, o: KeyframeAnimationOptions) {
      calls.push(Number(o.delay ?? 0));
      return { cancel() {}, finished: Promise.resolve() };
    };
    try {
      const ap = A({ preset: "appear", duration: 0, para: 1, iterate: { type: "wd", ms: ITERATE_ZERO_DURATION_MS } });
      playStep(renderShape(splitFor([ap])), { anims: [ap], step: 1, play: 0 }, [shape], size)();
      expect(calls).toEqual([0, 50]);
    } finally {
      (Element.prototype as unknown as { animate: unknown }).animate = orig;
    }
  });
});

describe("ngăn hoạt ảnh: Theo đoạn / Theo từ / Theo chữ cái", () => {
  async function mount(list: SlideAnimation[], sel: string) {
    const calls: unknown[][] = [];
    const rec = (name: string) => (...args: unknown[]) => calls.push([name, ...args]);
    const a = { selectAnim: rec("select"), updateAnim: rec("update"), removeAnim: rec("remove"), moveAnim: rec("move"), animByParagraph: rec("byPara"), previewAnims: rec("preview") } as unknown as SlideActions;
    const d: DesignState = { ratio: "16:9", hasBgImage: false, anims: list, animSel: sel, animPane: true, previewing: false, paraCounts: { s1: 2, img: 0 }, shapeNames: { s1: "Tiêu đề", img: "Ảnh" }, canAddAnim: true };
    const el = document.createElement("div");
    document.body.appendChild(el);
    const root = createRoot(el);
    await act(async () => root.render(createElement(AnimPane, { d, a, readOnly: false, onClose: () => {} })));
    const set = async (label: string, value: string) => {
      const inp = el.querySelector(`[aria-label="${label}"]`) as HTMLInputElement | HTMLSelectElement;
      await act(async () => {
        const proto = inp instanceof HTMLSelectElement ? HTMLSelectElement.prototype : HTMLInputElement.prototype;
        Object.getOwnPropertyDescriptor(proto, "value")!.set!.call(inp, value);
        inp.dispatchEvent(new Event(inp instanceof HTMLSelectElement ? "change" : "input", { bubbles: true }));
      });
    };
    return { el, calls, set, unmount: () => act(async () => root.unmount()) };
  }
  it("đổi chế độ và % trễ → updateAnim; nhãn danh sách ghi “theo từ”", async () => {
    const m = await mount([A({})], "a1");
    const sel = m.el.querySelector('[aria-label="Chạy chữ"]') as HTMLSelectElement;
    expect([...sel.options].map((o) => o.textContent)).toEqual(["Theo đoạn", "Theo từ", "Theo chữ cái"]);
    expect(sel.value).toBe("p");
    expect(m.el.querySelector('[aria-label="Trễ giữa các phần tử (%)"]')).toBeNull();
    await m.set("Chạy chữ", "wd");
    expect(m.calls.at(-1)).toEqual(["update", "a1", { iterate: { type: "wd", pct: 0.1 } }]);
    await m.unmount();
    const m2 = await mount([A({ iterate: { type: "lt", pct: 0.1 } })], "a1");
    expect(m2.el.querySelector(".ps-anim-item")!.textContent).toContain("theo chữ cái");
    await m2.set("Trễ giữa các phần tử (%)", "35");
    expect(m2.calls.at(-1)).toEqual(["update", "a1", { iterate: { type: "lt", pct: 0.35 } }]);
    await m2.set("Chạy chữ", "p");
    expect(m2.calls.at(-1)).toEqual(["update", "a1", { iterate: null }]);
    await m2.unmount();
  });
  it("tmAbs của tệp: sửa bằng giây; hiệu ứng chỉ xem: tùy chọn bị khóa; hình không có chữ: không hiện", async () => {
    const m = await mount([A({ iterate: { type: "wd", ms: 50 } })], "a1");
    await m.set("Trễ giữa các phần tử (giây)", "0.2");
    expect(m.calls.at(-1)).toEqual(["update", "a1", { iterate: { type: "wd", ms: 200 } }]);
    await m.unmount();
    const r = await mount([A({ preset: null, raw: "<p:par/>", label: "x", iterate: { type: "lt", pct: 0.2, backwards: true } })], "a1");
    expect((r.el.querySelector('[aria-label="Chạy chữ"]') as HTMLSelectElement).disabled).toBe(true);
    expect((r.el.querySelector('[aria-label="Trễ giữa các phần tử (%)"]') as HTMLInputElement).disabled).toBe(true);
    await r.unmount();
    const img = await mount([A({ target: "img" })], "a1");
    expect(img.el.querySelector('[aria-label="Chạy chữ"]')).toBeNull();
    await img.unmount();
  });
});

describe("xem trước: âm thanh nhúng của hiệu ứng", () => {
  it("phát khi tới bước có âm thanh; dừng khi xem trước dừng (đổi slide/tab/đóng gọi cùng hàm dừng)", () => {
    vi.useFakeTimers();
    try {
      const root = renderShape(null);
      (root as unknown as { animate: unknown }).animate = () => ({ cancel() {} });
      const played: string[] = [];
      const stopped: string[] = [];
      const anims: SlideAnimation[] = [A({ preset: null, cls: "emph", raw: "<p:par/>", duration: 1000, fx: { soundPart: "ppt/media/chuong.wav" } })];
      const stop = previewAnimations(root, anims, [shape], size, undefined, (part) => {
        played.push(part);
        return () => stopped.push(part);
      });
      vi.advanceTimersByTime(300);
      expect(played).toEqual(["ppt/media/chuong.wav"]);
      expect(stopped).toEqual([]);
      stop();
      expect(stopped).toEqual(["ppt/media/chuong.wav"]);
      // Không có trình phát (không có gói) → im lặng như trước, không lỗi.
      const s2 = previewAnimations(root, anims, [shape], size);
      vi.advanceTimersByTime(300);
      s2();
    } finally {
      vi.useRealTimers();
    }
  });
  it("hết chuỗi: dừng âm thanh còn phát", () => {
    vi.useFakeTimers();
    try {
      const root = renderShape(null);
      (root as unknown as { animate: unknown }).animate = () => ({ cancel() {} });
      const stopped: string[] = [];
      let ended = false;
      previewAnimations(root, [A({ preset: null, cls: "emph", raw: "<p:par/>", duration: 200, fx: { soundPart: "a.wav" } })], [shape], size, () => (ended = true), (p) => () => stopped.push(p));
      vi.advanceTimersByTime(5000);
      expect(ended).toBe(true);
      expect(stopped).toEqual(["a.wav"]);
    } finally {
      vi.useRealTimers();
    }
  });
});
