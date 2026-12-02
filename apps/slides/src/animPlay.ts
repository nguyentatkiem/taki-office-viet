/* =====================================================================
 * Phát hoạt ảnh đối tượng khi trình chiếu bằng Web Animations API.
 * Dùng thuộc tính riêng `translate`/`scale` để không đè `transform: rotate()` của đối tượng.
 * ===================================================================== */

import { animationSteps, hiddenAfter, type Shape, type SlideAnimation } from "@taki/pptx-engine";
import { px } from "./render";

export interface AnimView {
  anims: SlideAnimation[];
  /** Số bước bấm đã chạy xong (hoặc đang chạy). */
  step: number;
  /** Chỉ số bước đang chạy hiệu ứng (null: hiển thị trạng thái tĩnh). */
  play: number | null;
}

/** Số bước bấm của slide và số bước tự chạy khi vào slide (0 hoặc 1). */
export function stepInfo(anims: SlideAnimation[] | undefined): { total: number; auto: number } {
  if (!anims?.length) return { total: 0, auto: 0 };
  const { steps, autoFirst } = animationSteps(anims);
  return { total: steps.length, auto: autoFirst ? 1 : 0 };
}

/** Đối tượng ẩn ở trạng thái hiện tại; hiệu ứng thoát đang chạy vẫn hiện cho đến khi chạy xong. */
export function hiddenShapes(v: AnimView): Set<string> {
  const hidden = hiddenAfter(v.anims, v.step);
  if (v.play !== null) {
    const { steps } = animationSteps(v.anims);
    for (const { anim } of steps[v.play] ?? []) if (anim.cls === "exit") hidden.delete(anim.target);
  }
  return hidden;
}

function findShape(shapes: Shape[], id: string): Shape | undefined {
  for (const s of shapes) {
    if (s.id === id) return s;
    const c = s.children && findShape(s.children, id);
    if (c) return c;
  }
  return undefined;
}

/** Khung hình (keyframes) của hiệu ứng vào; hiệu ứng thoát dùng chiều ngược lại. */
export function effectKeyframes(a: SlideAnimation, s: Shape | undefined, slide: { cx: number; cy: number }): Keyframe[] {
  const x = px(s?.x ?? 0);
  const y = px(s?.y ?? 0);
  const w = px(s?.w ?? 0);
  const h = px(s?.h ?? 0);
  const W = px(slide.cx);
  const H = px(slide.cy);
  const dir = a.dir ?? "b";
  let kf: Keyframe[];
  switch (a.cls === "emph" ? a.preset : a.preset ?? "appear") {
    case "pulse":
      return [{ scale: "1" }, { scale: "1.05" }, { scale: "1" }];
    case "fade":
      kf = [{ opacity: 0 }, { opacity: 1 }];
      break;
    case "fly": {
      const from = dir === "b" ? `0px ${H - y}px` : dir === "t" ? `0px ${-(y + h)}px` : dir === "l" ? `${-(x + w)}px 0px` : `${W - x}px 0px`;
      kf = [{ translate: from }, { translate: "0px 0px" }];
      break;
    }
    case "wipe": {
      const from = dir === "l" ? "inset(0 100% 0 0)" : dir === "r" ? "inset(0 0 0 100%)" : dir === "t" ? "inset(0 0 100% 0)" : "inset(100% 0 0 0)";
      kf = [{ clipPath: from }, { clipPath: "inset(0 0 0 0)" }];
      break;
    }
    case "zoom":
      kf = [{ scale: "0", opacity: 0 }, { scale: "1", opacity: 1 }];
      break;
    case "appear":
    default:
      if (a.cls === "emph") return [];
      kf = [{ opacity: 0 }, { opacity: 0, offset: 0.99 }, { opacity: 1 }];
  }
  return a.cls === "exit" ? [...kf].reverse().map((k, i, arr) => ({ ...k, offset: k.offset !== undefined ? 1 - (k.offset as number) : i / (arr.length - 1) })) : kf;
}

/** Chạy hiệu ứng của bước `v.play` trên các phần tử [data-shape] trong `root`. Trả hàm hủy. */
export function playStep(root: HTMLElement, v: AnimView, shapes: Shape[], size: { cx: number; cy: number }): () => void {
  if (v.play === null || typeof (root as HTMLElement & { animate?: unknown }).animate !== "function") return () => {};
  const { steps } = animationSteps(v.anims);
  const running: Animation[] = [];
  for (const { anim, start } of steps[v.play] ?? []) {
    const node = root.querySelector<HTMLElement>(`[data-shape="${CSS.escape(anim.target)}"]`);
    if (!node) continue;
    const kf = effectKeyframes(anim, findShape(shapes, anim.target), size);
    if (!kf.length) continue;
    const quick = anim.preset === "appear" || !anim.preset;
    running.push(node.animate(kf, { duration: quick ? 1 : Math.max(1, anim.duration), delay: start, fill: anim.cls === "entr" ? "backwards" : anim.cls === "exit" ? "forwards" : "none", easing: quick ? "linear" : "ease-out" }));
  }
  return () => running.forEach((r) => r.cancel());
}
