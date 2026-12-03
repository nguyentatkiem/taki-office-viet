/* =====================================================================
 * Phát hoạt ảnh đối tượng khi trình chiếu bằng Web Animations API.
 * Dùng thuộc tính riêng `translate`/`scale` để không đè `transform: rotate()` của đối tượng.
 * ===================================================================== */

import { animTargetKey, animationSteps, effectSpan, heldEffects, hiddenAfter, interactiveSteps, ITERATE_ZERO_DURATION_MS, iterateGap, iterateUnits, motionPoints, type AnimStepEffect, type Shape, type SlideAnimation, type UnitsOf } from "@taki/pptx-engine";
import { px } from "./render";

export interface AnimView {
  anims: SlideAnimation[];
  /** Số bước bấm đã chạy xong (hoặc đang chạy). */
  step: number;
  /** Chỉ số bước đang chạy hiệu ứng (null: hiển thị trạng thái tĩnh). */
  play: number | null;
  /** Số bước đã chạy của từng chuỗi tương tác (theo hình kích hoạt). */
  inter?: Record<string, number>;
  /** Bước đang chạy của chuỗi tương tác. */
  iplay?: { shape: string; step: number } | null;
}

/** Bộ chọn CSS (trong phạm vi) của đích hiệu ứng: hình, hoặc đoạn văn thứ n của hình. */
export function targetSelector(key: string): string {
  const m = /^(.*)#(\d+)$/.exec(key);
  return m ? `[data-shape="${CSS.escape(m[1])}"] [data-para="${m[2]}"]` : `[data-shape="${CSS.escape(key)}"]`;
}

/**
 * Chuẩn hóa tùy chọn chạy chữ khi sửa trong ngăn hoạt ảnh: trễ theo % thời lượng (0–100 %) hoặc ms (0–60 s).
 * Thời lượng 0 (Xuất hiện): % của 0 luôn là 0 → đổi sang trễ tuyệt đối mặc định (p:tmAbs; ngăn hiện ô "giây").
 */
export function cleanIterate(iterate: NonNullable<SlideAnimation["iterate"]>, duration: number): NonNullable<SlideAnimation["iterate"]> {
  const it: NonNullable<SlideAnimation["iterate"]> = { type: iterate.type === "lt" ? "lt" : "wd" };
  if (iterate.backwards) it.backwards = true;
  if (iterate.ms !== undefined && iterate.pct === undefined) it.ms = Math.max(0, Math.min(60000, Math.round(iterate.ms)));
  else if (!(duration > 0)) it.ms = ITERATE_ZERO_DURATION_MS;
  else it.pct = Math.max(0, Math.min(1, Math.round((iterate.pct ?? 0.1) * 1000) / 1000));
  return it;
}

/** Số phần tử chữ của từng hiệu ứng chạy theo từ/chữ cái (theo chữ hiện có của hình). */
export function unitsFor(shapes: Shape[]): UnitsOf {
  return (a) => (a.iterate ? iterateUnits(a, findShape(shapes, a.target)) : 1);
}

/**
 * Cho AnimSplitContext (render.tsx): đoạn nào của hình nào cần tách theo từ ("wd") / chữ cái ("lt") để phát hiệu ứng.
 * Hiệu ứng theo đoạn chỉ tách đoạn đó; hiệu ứng cả hình tách mọi đoạn. Nhiều hiệu ứng khác kiểu → chữ cái (mịn hơn) thắng.
 */
export function splitFor(anims: SlideAnimation[] | undefined): ((shapeId: string, para: number) => "wd" | "lt" | undefined) | null {
  const m = new Map<string, "wd" | "lt">();
  for (const a of anims ?? []) {
    if (!a.iterate || !a.target) continue;
    const k = a.para !== undefined ? `${a.target}#${a.para}` : `${a.target}#*`;
    if (m.get(k) !== "lt") m.set(k, a.iterate.type);
  }
  if (!m.size) return null;
  return (shapeId, para) => {
    const p = m.get(`${shapeId}#${para}`);
    const all = m.get(`${shapeId}#*`);
    return p === "lt" || all === "lt" ? "lt" : p ?? all;
  };
}

/** Các hiệu ứng đang chạy (chuỗi chính hoặc chuỗi tương tác). */
function playingEffects(v: AnimView, unitsOf?: UnitsOf): AnimStepEffect[] {
  if (v.iplay) return interactiveSteps(v.anims, v.iplay.shape, unitsOf)[v.iplay.step] ?? [];
  if (v.play !== null) return animationSteps(v.anims, unitsOf).steps[v.play] ?? [];
  return [];
}

/**
 * Phần tử chữ (đã tách lúc vẽ, [data-anim-u]) trong đích, theo thứ tự; mảnh của cùng một phần tử (từ trải qua hai run) gộp lại.
 * `type` "wd": gộp theo từ ([data-anim-w]) — đúng cả khi hình đã tách theo chữ cái vì một hiệu ứng khác trên cùng hình.
 */
export function unitGroups(node: HTMLElement, type: "wd" | "lt" = "lt"): HTMLElement[][] {
  const groups = new Map<string, HTMLElement[]>();
  const attr = type === "wd" ? "data-anim-w" : "data-anim-u";
  for (const el of node.querySelectorAll<HTMLElement>("[data-anim-u]")) {
    const id = el.getAttribute(attr) ?? el.getAttribute("data-anim-u");
    const k = `${el.closest("[data-para]")?.getAttribute("data-para") ?? ""}:${id}`;
    const g = groups.get(k);
    if (g) g.push(el);
    else groups.set(k, [el]);
  }
  return [...groups.values()];
}

/** Số bước "đã xong" dùng cho trạng thái tĩnh: bước đang chạy chưa tính (hiệu ứng tự dựng từ đầu tới cuối). */
function settled(v: AnimView): { done: number; inter: Record<string, number> } {
  const inter = { ...(v.inter ?? {}) };
  if (v.iplay) inter[v.iplay.shape] = v.iplay.step;
  return { done: v.play ?? v.step, inter };
}

/** CSS trạng thái tĩnh: ẩn/hiện và trạng thái giữ lại (dời, xoay, phóng, đổi màu) trong phạm vi `scope`. */
export function staticCss(v: AnimView, scope: string, size: { cx: number; cy: number }): string {
  const sc = `[data-anim-scope="${scope}"] `;
  const out = [...hiddenShapes(v)].map((k) => `${sc}${targetSelector(k)}{visibility:hidden}`);
  const { done, inter } = settled(v);
  const W = px(size.cx), H = px(size.cy);
  for (const [k, h] of heldEffects(v.anims, done, inter)) {
    const decl: string[] = [];
    if (h.dx || h.dy) decl.push(`translate:${(h.dx * W).toFixed(2)}px ${(h.dy * H).toFixed(2)}px`);
    if (h.rot % 360) decl.push(`rotate:${h.rot}deg`);
    if (h.sx !== 1 || h.sy !== 1) decl.push(`scale:${h.sx} ${h.sy}`);
    if (h.color && !/^[0-9A-Fa-f]{6}$/.test(h.color.value)) delete h.color;
    if (h.color?.prop === "text") decl.push(`-webkit-text-fill-color:#${h.color.value}`);
    if (decl.length) out.push(`${sc}${targetSelector(k)}{${decl.join(";")}}`);
    if (h.color?.prop === "fill") out.push(`${sc}${targetSelector(k)}>:first-child{box-shadow:inset 0 0 0 9999px #${h.color.value}}`);
    if (h.color?.prop === "line") out.push(`${sc}${targetSelector(k)}>:first-child{outline:2px solid #${h.color.value}}`);
  }
  return out.join("");
}

/** Số bước bấm của slide và số bước tự chạy khi vào slide (0 hoặc 1). */
export function stepInfo(anims: SlideAnimation[] | undefined): { total: number; auto: number } {
  if (!anims?.length) return { total: 0, auto: 0 };
  const { steps, autoFirst } = animationSteps(anims);
  return { total: steps.length, auto: autoFirst ? 1 : 0 };
}

/** Đối tượng ẩn ở trạng thái hiện tại; hiệu ứng thoát đang chạy vẫn hiện cho đến khi chạy xong. */
export function hiddenShapes(v: AnimView): Set<string> {
  const hidden = hiddenAfter(v.anims, v.step, v.inter);
  for (const { anim } of playingEffects(v)) if (anim.cls === "exit") hidden.delete(animTargetKey(anim));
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
  const fx = a.fx;
  if (a.preset === "spin") return [{ rotate: "0deg" }, { rotate: "360deg" }];
  if (a.preset === "grow") return [{ scale: "1" }, { scale: "1.5" }];
  if (!a.preset && fx) {
    // Hiệu ứng giữ nguyên XML: phát theo thông tin đọc được (đường chuyển động, xoay, phóng, đổi màu).
    if (fx.motion) {
      const pts = motionPoints(fx.motion);
      if (pts.length) return pts.map(([mx, my], i) => ({ translate: `${(mx * W).toFixed(2)}px ${(my * H).toFixed(2)}px`, offset: pts.length > 1 ? i / (pts.length - 1) : 1 }));
    }
    if (fx.rotate) return [{ rotate: "0deg" }, { rotate: `${fx.rotate}deg` }];
    if (fx.scale) return [{ scale: "1 1" }, { scale: `${fx.scale[0]} ${fx.scale[1]}` }];
    if (fx.color && !/^[0-9A-Fa-f]{6}$/.test(fx.color)) return [];
    if (fx.color && fx.colorProp === "line") return [{ outline: `2px solid #${fx.color}00` }, { outline: `2px solid #${fx.color}` }];
    if (fx.color && fx.colorProp === "text") return [{ webkitTextFillColor: "currentcolor" } as Keyframe, { webkitTextFillColor: `#${fx.color}` } as Keyframe];
    if (fx.color) return [{ boxShadow: `inset 0 0 0 9999px #${fx.color}00` }, { boxShadow: `inset 0 0 0 9999px #${fx.color}` }];
  }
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

/** Phát âm thanh nhúng của hiệu ứng (đường dẫn part) — trả hàm dừng. */
export type SoundPlayer = (part: string) => (() => void) | void;

/** Chạy hiệu ứng của bước đang chạy (`v.play` hoặc `v.iplay`) trên các phần tử [data-shape] trong `root`. Trả hàm hủy. */
export function playStep(root: HTMLElement, v: AnimView, shapes: Shape[], size: { cx: number; cy: number }, sound?: SoundPlayer): () => void {
  if (typeof (root as HTMLElement & { animate?: unknown }).animate !== "function") return () => {};
  const running: Animation[] = [];
  const timers: ReturnType<typeof setTimeout>[] = [];
  for (const { anim, start } of playingEffects(v, unitsFor(shapes))) {
    if (anim.fx?.soundPart && sound) {
      const part = anim.fx.soundPart;
      timers.push(setTimeout(() => void sound(part), start));
    }
    const node = root.querySelector<HTMLElement>(targetSelector(animTargetKey(anim)));
    if (!node) continue;
    const kf = effectKeyframes(anim, findShape(shapes, anim.target), size);
    if (!kf.length) continue;
    const quick = anim.preset === "appear" || (!anim.preset && !anim.fx);
    const fx = anim.fx;
    // Đổi màu nền: áp lên lớp nền (phần tử con đầu) của hình.
    const el = fx?.color && fx.colorProp !== "text" && !anim.preset && !fx.motion && !fx.rotate && !fx.scale ? (node.firstElementChild as HTMLElement | null) ?? node : node;
    const iterations = fx?.repeat === "indefinite" ? Infinity : Math.max(1, fx?.repeat ?? 1) * (fx?.autoRev ? 2 : 1);
    const total = Math.max(1, anim.duration);
    const pass = fx?.autoRev ? total / 2 : total;
    const additive = !!(anim.preset === "spin" || anim.preset === "grow" || (!anim.preset && fx && (fx.motion || fx.rotate || fx.scale)));
    const opts = (delay: number): KeyframeAnimationOptions => ({
      duration: quick ? 1 : Math.max(1, pass),
      delay,
      iterations,
      direction: fx?.autoRev ? "alternate" : "normal",
      composite: additive ? "add" : "replace",
      fill: anim.cls === "entr" ? "backwards" : anim.cls === "exit" || additive || fx?.color ? "forwards" : "none",
      easing: quick ? "linear" : "ease-out",
    });
    // Theo từ/chữ cái: mỗi phần tử chạy cùng hiệu ứng, lệch nhau một khoảng (p:tmPct/p:tmAbs). Chữ chưa tách / không có chữ → cả đối tượng.
    const groups = anim.iterate && el === node ? unitGroups(node, anim.iterate.type) : [];
    if (groups.length) {
      if (anim.iterate!.backwards) groups.reverse();
      const gap = iterateGap(anim);
      groups.forEach((g, k) => g.forEach((u) => running.push(u.animate(kf, opts(start + k * gap)))));
      // Khung hình (nền, viền, dấu đầu dòng) đi theo phần tử chữ: vào → ẩn tới lúc phần tử đầu bắt đầu; thoát → ẩn khi phần tử cuối xong.
      const hidden = [{ visibility: "hidden" }, { visibility: "hidden" }];
      if (anim.cls === "entr" && start > 0) running.push(node.animate(hidden, { duration: start, fill: "none" }));
      else if (anim.cls === "exit" && iterations !== Infinity) {
        const lastEnd = start + (groups.length - 1) * gap + (quick ? 1 : Math.max(1, pass)) * iterations;
        running.push(node.animate(hidden, { delay: lastEnd, duration: 1, fill: "forwards" }));
      }
      continue;
    }
    running.push(el.animate(kf, opts(start)));
  }
  // Âm thanh đã bắt đầu phát tiếp sang bước sau (như PowerPoint); chỉ hủy âm thanh chưa tới lượt.
  return () => {
    timers.forEach(clearTimeout);
    running.forEach((r) => r.cancel());
  };
}

/**
 * Xem trước hoạt ảnh của slide trên vùng soạn ("Xem trước"): chạy lần lượt mọi bước chuỗi chính rồi trả về trạng thái soạn.
 * `root` chứa các phần tử [data-shape]; trạng thái ẩn/giữ được áp bằng thẻ <style> tạm. Trả hàm dừng.
 */
export function previewAnimations(root: HTMLElement, anims: SlideAnimation[], shapes: Shape[], size: { cx: number; cy: number }, onEnd?: () => void, sound?: SoundPlayer): () => void {
  const scope = `pv${Math.random().toString(36).slice(2, 8)}`;
  root.setAttribute("data-anim-scope", scope);
  const style = document.createElement("style");
  root.appendChild(style);
  const total = animationSteps(anims).steps.length;
  // Âm thanh nhúng của hiệu ứng (cùng trình nạp/giới hạn 50 MB như trình chiếu): phát tiếp qua các bước, dừng hết khi xem trước dừng.
  const sounds = new Set<() => void>();
  const play: SoundPlayer | undefined = sound
    ? (part) => {
        if (stopped) return;
        const stop = sound(part);
        if (stop) sounds.add(stop);
        return stop;
      }
    : undefined;
  let stopped = false;
  let cancel: () => void = () => {};
  let timer: ReturnType<typeof setTimeout> | undefined;
  const finish = () => {
    if (stopped) return;
    stopped = true;
    clearTimeout(timer);
    cancel();
    sounds.forEach((s) => s());
    sounds.clear();
    style.remove();
    root.removeAttribute("data-anim-scope");
    onEnd?.();
  };
  const run = (i: number) => {
    if (stopped) return;
    if (i >= total) {
      timer = setTimeout(finish, 600);
      return;
    }
    const v: AnimView = { anims, step: i + 1, play: i };
    style.textContent = staticCss(v, scope, size);
    cancel();
    cancel = playStep(root, v, shapes, size, play);
    const units = unitsFor(shapes);
    const len = Math.max(0, ...(animationSteps(anims, units).steps[i] ?? []).map((e) => e.start + Math.max(1, effectSpan(e.anim, units(e.anim))) * (e.anim.fx?.repeat === "indefinite" ? 1 : Math.max(1, e.anim.fx?.repeat ?? 1))));
    timer = setTimeout(() => run(i + 1), Math.min(len, 20000) + 350);
  };
  style.textContent = staticCss({ anims, step: 0, play: null }, scope, size);
  timer = setTimeout(() => run(0), 250);
  return finish;
}
