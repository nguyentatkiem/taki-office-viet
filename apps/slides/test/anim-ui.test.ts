// @vitest-environment happy-dom
// Ngăn hoạt ảnh và trình tự phát khi trình chiếu. Dữ liệu hư cấu.
import { act, createElement } from "react";
import { createRoot } from "react-dom/client";
import { describe, expect, it } from "vitest";
import type { SlideAnimation } from "@taki/pptx-engine";
import { AnimPane, clickNumbers } from "../src/AnimPane";
import { effectKeyframes, hiddenShapes, playStep, staticCss, stepInfo, targetSelector } from "../src/animPlay";
import { pruneStaleParaAnims } from "../src/ops";
import { vi } from "vitest";
import type { DesignState, SlideActions } from "../src/actions";

(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;

const list: SlideAnimation[] = [
  { id: "a1", target: "s1", cls: "entr", preset: "fade", trigger: "click", duration: 500, delay: 0 },
  { id: "a2", target: "s2", cls: "entr", preset: "fly", dir: "l", trigger: "with", duration: 750, delay: 250 },
  { id: "a3", target: "s2", cls: "entr", preset: null, trigger: "click", duration: 2000, delay: 0, raw: "<p:par/>", label: "Đường chuyển động · mẫu 0 (chỉ xem)" },
  { id: "a4", target: "s1", cls: "exit", preset: "wipe", dir: "t", trigger: "after", duration: 500, delay: 0 },
];

function mount(animSel?: string) {
  const calls: unknown[][] = [];
  const rec = (name: string) => (...args: unknown[]) => calls.push([name, ...args]);
  const a = { selectAnim: rec("select"), updateAnim: rec("update"), removeAnim: rec("remove"), moveAnim: rec("move"), animByParagraph: rec("byPara"), previewAnims: rec("preview") } as unknown as SlideActions;
  const d: DesignState = { ratio: "16:9", hasBgImage: false, anims: list, animSel, animPane: true, previewing: false, paraCounts: { s1: 3, s2: 0 }, shapeNames: { s1: "Tiêu đề", s2: "Ảnh sản phẩm" }, canAddAnim: true };
  const el = document.createElement("div");
  document.body.appendChild(el);
  const root = createRoot(el);
  return { calls, root, el, render: async () => act(async () => root.render(createElement(AnimPane, { d, a, readOnly: false, onClose: () => {} }))) };
}

describe("Ngăn hoạt ảnh", () => {
  it("liệt kê theo thứ tự với số lần bấm; chọn, đưa lên/xuống, xóa", async () => {
    const m = mount();
    await m.render();
    const items = [...m.el.querySelectorAll(".ps-anim-item")];
    expect(items).toHaveLength(4);
    expect(items[0].textContent).toContain("Tiêu đề");
    expect(items[1].textContent).toContain("Vào: Bay vào (từ trái)");
    expect(items[2].classList.contains("is-raw")).toBe(true);
    expect(clickNumbers(list)).toEqual([1, 1, 2, 2]);
    await act(async () => (items[1] as HTMLElement).click());
    await act(async () => (m.el.querySelector('[aria-label="Đưa hiệu ứng 2 lên"]') as HTMLButtonElement).click());
    await act(async () => (m.el.querySelector('[aria-label="Xóa hiệu ứng 4"]') as HTMLButtonElement).click());
    expect(m.calls).toEqual([["select", "a2"], ["move", "a2", -1], ["remove", "a4"]]);
    await act(async () => m.root.unmount());
  });

  it("sửa thời lượng/độ trễ (giây → ms), kích hoạt; hiệu ứng chỉ xem không sửa được", async () => {
    const m = mount("a2");
    await m.render();
    const set = async (label: string, value: string) => {
      const inp = m.el.querySelector(`[aria-label="${label}"]`) as HTMLInputElement | HTMLSelectElement;
      await act(async () => {
        const proto = inp instanceof HTMLSelectElement ? HTMLSelectElement.prototype : HTMLInputElement.prototype;
        Object.getOwnPropertyDescriptor(proto, "value")!.set!.call(inp, value);
        inp.dispatchEvent(new Event(inp instanceof HTMLSelectElement ? "change" : "input", { bubbles: true }));
      });
    };
    expect((m.el.querySelector('[aria-label="Hướng hiệu ứng"]') as HTMLSelectElement).value).toBe("l");
    await set("Thời lượng hiệu ứng (giây)", "1.5");
    await set("Độ trễ hiệu ứng (giây)", "0.5");
    await set("Bắt đầu hiệu ứng", "after");
    expect(m.calls).toEqual([["update", "a2", { duration: 1500 }], ["update", "a2", { delay: 500 }], ["update", "a2", { trigger: "after", onShape: null }]]);
    await act(async () => m.root.unmount());
    const r = mount("a3");
    await r.render();
    expect((r.el.querySelector('[aria-label="Mẫu hiệu ứng"]') as HTMLSelectElement).disabled).toBe(true);
    expect(r.el.textContent).toContain("giữ nguyên khi lưu");
    await act(async () => r.root.unmount());
  });
});

describe("Ngăn hoạt ảnh — kích hoạt khi bấm vào hình, theo đoạn, xem trước", () => {
  it("chọn 'Khi bấm vào hình…' → đặt hình kích hoạt; đổi hình; bật theo đoạn; Xem trước", async () => {
    const m = mount("a1");
    await m.render();
    const sel = (label: string, value: string) => act(async () => {
      const inp = m.el.querySelector(`[aria-label="${label}"]`) as HTMLSelectElement;
      Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, "value")!.set!.call(inp, value);
      inp.dispatchEvent(new Event("change", { bubbles: true }));
    });
    await sel("Bắt đầu hiệu ứng", "shape");
    await act(async () => (m.el.querySelector('[aria-label="Dựng theo đoạn văn"]') as HTMLInputElement).click());
    await act(async () => ([...m.el.querySelectorAll("button")].find((b) => b.textContent?.includes("Xem trước")) as HTMLButtonElement).click());
    expect(m.calls).toEqual([["update", "a1", { trigger: "click", onShape: "s2" }], ["byPara", "a1", true], ["preview"]]);
    await act(async () => m.root.unmount());
  });
  it("hiệu ứng thuộc chuỗi tương tác hiển thị hình kích hoạt; ô chọn hình kích hoạt", async () => {
    list.push({ id: "a5", target: "s2", cls: "emph", preset: "spin", trigger: "click", duration: 2000, delay: 0, onShape: "s1" });
    try {
      const m = mount("a5");
      await m.render();
      expect(m.el.textContent).toContain("Khi bấm vào “Tiêu đề”");
      expect((m.el.querySelector('[aria-label="Hình kích hoạt"]') as HTMLSelectElement).value).toBe("s1");
      expect(clickNumbers(list)).toEqual([1, 1, 2, 2, 0]);
      await act(async () => m.root.unmount());
    } finally {
      list.pop();
    }
  });
});

describe("Phát: đường chuyển động, theo đoạn, trạng thái giữ lại", () => {
  it("bộ chọn đoạn văn; CSS ẩn đoạn chưa vào; vị trí cuối đường chuyển động được giữ", () => {
    expect(targetSelector("s1#2")).toBe('[data-shape="s1"] [data-para="2"]');
    const l: SlideAnimation[] = [
      { id: "p0", target: "s1", cls: "entr", preset: "fade", trigger: "click", duration: 500, delay: 0, para: 0 },
      { id: "m1", target: "s2", cls: "emph", preset: null, trigger: "click", duration: 2000, delay: 0, raw: "<p:par/>", fx: { motion: "M 0 0 L 0.5 0.25 E" } },
    ];
    const size = { cx: 9144000, cy: 6858000 }; // 960×720 px
    expect(staticCss({ anims: l, step: 0, play: null }, "x", size)).toBe('[data-anim-scope="x"] [data-shape="s1"] [data-para="0"]{visibility:hidden}');
    expect(staticCss({ anims: l, step: 2, play: null }, "x", size)).toBe('[data-anim-scope="x"] [data-shape="s2"]{translate:480.00px 180.00px}');
    // Bước đang chạy chưa tính vào trạng thái giữ (hiệu ứng tự chạy từ đầu).
    expect(staticCss({ anims: l, step: 2, play: 1 }, "x", size)).toBe("");
    const kf = effectKeyframes(l[1], undefined, size);
    expect(kf[0]).toMatchObject({ translate: "0.00px 0.00px" });
    expect(kf.at(-1)).toMatchObject({ translate: "480.00px 180.00px", offset: 1 });
  });
});

describe("Phát khi trình chiếu", () => {
  it("số bước, đối tượng ẩn trước/sau, hiệu ứng thoát đang chạy vẫn hiện", () => {
    expect(stepInfo(list)).toEqual({ total: 2, auto: 0 });
    expect([...hiddenShapes({ anims: list, step: 0, play: null })].sort()).toEqual(["s1", "s2"]);
    expect([...hiddenShapes({ anims: list, step: 1, play: 0 })]).toEqual([]);
    // Bước 2: s1 thoát (đang chạy → còn hiện), xong thì ẩn.
    expect([...hiddenShapes({ anims: list, step: 2, play: 1 })]).toEqual([]);
    expect([...hiddenShapes({ anims: list, step: 2, play: null })]).toEqual(["s1"]);
  });
  it("khung hình: bay vào từ trái bắt đầu ngoài mép trái; quét thoát đảo chiều", () => {
    const shape = { id: "s2", kind: "shape" as const, name: "", x: 914400, y: 914400, w: 914400, h: 914400, rot: 0, editable: true };
    const fly = effectKeyframes(list[1], shape, { cx: 12192000, cy: 6858000 });
    expect(fly[0]).toEqual({ translate: "-192px 0px" });
    expect(fly[1]).toEqual({ translate: "0px 0px" });
    const wipe = effectKeyframes(list[3], shape, { cx: 12192000, cy: 6858000 });
    expect(wipe[0].clipPath).toBe("inset(0 0 0 0)");
    expect(wipe[wipe.length - 1].clipPath).toBe("inset(0 0 100% 0)");
  });
});

describe("Rà soát lượt 4 — phát hoạt ảnh", () => {
  const size = { cx: 9144000, cy: 6858000 };
  const raw = (fx: SlideAnimation["fx"]): SlideAnimation => ({ id: "x", target: "s1", cls: "emph", preset: null, trigger: "click", duration: 1000, delay: 0, raw: "<p:par/>", fx });
  it("#11 đổi màu viền phát bằng viền (không phủ nền); #1 màu không hợp lệ không vào CSS", () => {
    expect(effectKeyframes(raw({ color: "FF0000", colorProp: "line" }), undefined, size).at(-1)).toEqual({ outline: "2px solid #FF0000" });
    expect(effectKeyframes(raw({ color: "000}body{display:none}x{", colorProp: "fill" }), undefined, size)).toEqual([]);
    const css = staticCss({ anims: [raw({ color: "000}body{display:none}x{", colorProp: "text" })], step: 1, play: null }, "x", size);
    expect(css).not.toContain("body");
  });
  it("#10 âm thanh hiệu ứng không bị dừng khi sang bước kế (chỉ hủy âm thanh chưa tới lượt)", () => {
    vi.useFakeTimers();
    try {
      const root = document.createElement("div");
      root.innerHTML = '<div data-shape="s1"></div>';
      (root as unknown as { animate: unknown }).animate = () => ({ cancel() {} });
      const stops: string[] = [];
      const sound = (part: string) => () => stops.push(part);
      const anims = [raw({ soundPart: "ppt/media/a.wav" }), { ...raw({ soundPart: "ppt/media/b.wav" }), id: "y", delay: 5000, trigger: "with" as const }];
      const played: string[] = [];
      const cancel = playStep(root, { anims, step: 1, play: 0 }, [], size, (p) => { played.push(p); return sound(p); });
      vi.advanceTimersByTime(10);
      cancel();
      vi.advanceTimersByTime(10_000);
      expect(played).toEqual(["ppt/media/a.wav"]);
      expect(stops).toEqual([]);
    } finally {
      vi.useRealTimers();
    }
  });
  it("#8 sửa chữ làm giảm số đoạn: bỏ hiệu ứng theo đoạn trỏ tới đoạn không còn", () => {
    const deck = { size, slides: [{ key: "k", path: null, hidden: false, shapes: [{ id: "s1", kind: "text", name: "", x: 0, y: 0, w: 1, h: 1, rot: 0, editable: true, paragraphs: [{ runs: [{ text: "a" }] }] }], anims: [
      { id: "p0", target: "s1", cls: "entr", preset: "fade", trigger: "click", duration: 500, delay: 0, para: 0 },
      { id: "p2", target: "s1", cls: "entr", preset: "fade", trigger: "click", duration: 500, delay: 0, para: 2 },
    ] }] } as never;
    const out = pruneStaleParaAnims(deck) as { slides: { anims: SlideAnimation[] }[] };
    expect(out.slides[0].anims.map((a) => a.id)).toEqual(["p0"]);
    expect(pruneStaleParaAnims(out as never)).toBe(out);
  });
});
