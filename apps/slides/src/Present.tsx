import { useCallback, useEffect, useId, useLayoutEffect, useMemo, useRef, useState, type CSSProperties } from "react";
import type { Deck, Shape, Slide } from "@taki/pptx-engine";
import { Icon } from "@taki/ui";
import { AnimSplitContext, px, SlideView } from "./render";
import { triggerShapes, interactiveSteps } from "@taki/pptx-engine";
import { playStep, splitFor, staticCss, stepInfo, targetSelector, type AnimView, type SoundPlayer } from "./animPlay";

/** Đọc dữ liệu media trong gói (đường dẫn part) — trả null nếu không có. */
/** `maxBytes`: bỏ (trả null) nếu part lớn hơn — kiểm trước khi đọc. */
export type MediaLoader = (partPath: string, maxBytes?: number) => Promise<Uint8Array | null>;

function allShapes(shapes: Shape[]): Shape[] {
  return shapes.flatMap((s) => [s, ...(s.children ? allShapes(s.children) : [])]);
}

/** Lớp phủ media (video/âm thanh) trên slide trình chiếu: phát bằng blob URL đọc từ gói. */
function MediaLayer({ slide, loader }: { slide: Slide; loader?: MediaLoader }) {
  const medias = useMemo(() => allShapes(slide.shapes).filter((s) => s.media), [slide]);
  const [urls, setUrls] = useState<Record<string, string>>({});
  useEffect(() => {
    let alive = true;
    const made: string[] = [];
    void (async () => {
      const next: Record<string, string> = {};
      for (const s of medias) {
        const m = s.media!;
        // Liên kết media ngoài (http/file) không được nạp: không gọi ra mạng/ổ đĩa ngoài gói.
        if (m.target && !m.external && loader) {
          const data = await loader(m.target).catch(() => null);
          if (!data) continue;
          const url = URL.createObjectURL(new Blob([data as BlobPart], { type: m.mime ?? (m.kind === "video" ? "video/mp4" : "audio/mpeg") }));
          made.push(url);
          next[s.id] = url;
        }
      }
      if (alive) setUrls(next);
      else made.forEach((u) => URL.revokeObjectURL(u));
    })();
    return () => {
      alive = false;
      made.forEach((u) => URL.revokeObjectURL(u));
    };
  }, [medias, loader]);
  return (
    <>
      {medias.map((s) => {
        const url = urls[s.id];
        if (!url) return null;
        const style: CSSProperties = { position: "absolute", left: px(s.x), top: px(s.y), width: px(s.w), height: px(s.h), zIndex: 5 };
        return s.media!.kind === "video" ? (
          <video key={s.id} src={url} controls poster={s.image?.dataUri} style={{ ...style, background: "#000", objectFit: "contain" }} onClick={(e) => e.stopPropagation()} />
        ) : (
          <audio key={s.id} src={url} controls style={{ ...style, height: Math.max(40, px(s.h)) }} onClick={(e) => e.stopPropagation()} />
        );
      })}
    </>
  );
}

/** Tên lớp CSS + biến thời lượng cho hiệu ứng chuyển trang của slide đang vào. */
export function transitionStyle(slide: Slide | undefined): { className: string; style: CSSProperties } {
  const t = slide?.transition;
  if (!t || t.type === "none") return { className: "", style: {} };
  const dir = t.type === "split" ? "" : `-${t.dir ?? (t.type === "push" ? "u" : t.type === "wipe" ? "r" : "l")}`;
  return { className: `ps-tr ps-tr-${t.type}${dir}`, style: { animationDuration: `${Math.max(100, t.duration)}ms` } };
}

/** Âm thanh hiệu ứng đang phát (của cả buổi trình chiếu): phát tiếp qua các bước bấm như PowerPoint, dừng khi thoát trình chiếu. */
const liveSounds = new Set<() => void>();
export const SOUND_MAX_BYTES = 50 * 1024 * 1024;

/** Âm thanh của hiệu ứng: đọc part trong gói (≤ 50 MB, kiểm trước khi đọc), phát bằng blob URL. Phát trong lượt bấm/phím của người dùng; bị chặn thì bỏ qua. */
export function soundPlayer(loader: MediaLoader | undefined): SoundPlayer | undefined {
  if (!loader) return undefined;
  return (part) => {
    let audio: HTMLAudioElement | null = null;
    let url = "";
    let stopped = false;
    const stop = () => {
      stopped = true;
      liveSounds.delete(stop);
      audio?.pause();
      if (url) URL.revokeObjectURL(url);
    };
    liveSounds.add(stop);
    void loader(part, SOUND_MAX_BYTES).then((data) => {
      if (!data || stopped) return;
      url = URL.createObjectURL(new Blob([data as BlobPart], { type: /\.mp3$/i.test(part) ? "audio/mpeg" : /\.m4a$/i.test(part) ? "audio/mp4" : "audio/wav" }));
      audio = new Audio(url);
      audio.onended = stop;
      void audio.play().catch(stop);
    }).catch(stop);
    return stop;
  };
}

/** Dừng mọi âm thanh hiệu ứng (thoát trình chiếu). */
export function stopAllSounds() {
  [...liveSounds].forEach((s) => s());
}

function ScaledSlide({ slide, deck, width, loader, animate, media, anim }: { slide: Slide; deck: Deck; width: number; loader?: MediaLoader; animate?: boolean; media?: boolean; anim?: AnimView }) {
  const sw = px(deck.size.cx);
  const sh = px(deck.size.cy);
  const scale = width / sw;
  const tr = animate ? transitionStyle(slide) : { className: "", style: {} };
  const host = useRef<HTMLDivElement>(null);
  const scope = useId();
  const css = anim?.anims.length ? staticCss(anim, scope, deck.size) : "";
  const triggers = anim?.anims.length ? triggerShapes(anim.anims) : [];
  // Hiệu ứng chạy theo từ/chữ cái: tách chữ lúc vẽ (chỉ trong trình chiếu), không đổi mô hình.
  const split = useMemo(() => splitFor(anim?.anims), [anim?.anims]);
  const latest = useRef({ anim, slide, size: deck.size, sound: media ? soundPlayer(loader) : undefined });
  latest.current = { anim, slide, size: deck.size, sound: media ? soundPlayer(loader) : undefined };
  // Chạy hiệu ứng của bước vừa bấm; đổi bước/slide thì hủy hiệu ứng cũ. Không chạy lại khi chỉ vẽ lại (đồng hồ…).
  useLayoutEffect(() => {
    const l = latest.current;
    if (!l.anim || (l.anim.play === null && !l.anim.iplay) || !host.current) return;
    return playStep(host.current, l.anim, l.slide.shapes, l.size, l.sound);
  }, [anim?.play, anim?.step, anim?.iplay?.shape, anim?.iplay?.step, anim?.iplay ? anim.inter?.[anim.iplay.shape] : 0, slide.key]);
  return (
    <div ref={host} data-anim-scope={scope} style={{ width: sw * scale, height: sh * scale, position: "relative", overflow: "hidden", background: "#000" }}>
      {css && <style>{css}</style>}
      {media && triggers.length > 0 && <style>{triggers.map((t) => `[data-anim-scope="${scope}"] ${targetSelector(t)}{cursor:pointer}`).join("")}</style>}
      <div key={slide.key} className={tr.className} style={{ ...tr.style, position: "absolute", inset: 0 }}>
        <div style={{ transform: `scale(${scale})`, transformOrigin: "0 0", position: "absolute", width: sw, height: sh }}>
          <AnimSplitContext.Provider value={split}>
            <SlideView slide={slide} deck={deck} />
          </AnimSplitContext.Provider>
          {media && <MediaLayer slide={slide} loader={loader} />}
        </div>
      </div>
    </div>
  );
}

function fmtTime(sec: number) {
  const h = Math.floor(sec / 3600);
  const m = Math.floor((sec % 3600) / 60);
  const s = sec % 60;
  return `${h ? h + ":" : ""}${String(m).padStart(2, "0")}:${String(s).padStart(2, "0")}`;
}

/**
 * Trình chiếu toàn màn hình (UI-11). Slide ẩn được bỏ qua.
 * Phím P bật/tắt "Chế độ người thuyết trình" trong cùng cửa sổ (slide hiện tại, slide kế, ghi chú, đồng hồ).
 */
export function Present({ deck, startIndex, onExit, presenter: presenterInit = false, loadMedia }: { deck: Deck; startIndex: number; onExit: (lastIndex: number) => void; presenter?: boolean; loadMedia?: MediaLoader }) {
  const visible = useMemo(() => deck.slides.map((s, i) => ({ s, i })).filter((x) => !x.s.hidden), [deck.slides]);
  const startPos = Math.max(0, visible.findIndex((x) => x.i >= startIndex));
  // Vị trí trình chiếu: slide (pos), số bước hoạt ảnh đã chạy (step), bước đang chạy hiệu ứng (play).
  const enterAt = useCallback((p: number) => {
    const { auto } = stepInfo(visible[p]?.s.anims);
    return { pos: p, step: auto, play: auto ? 0 : null, inter: {}, iplay: null } as { pos: number; step: number; play: number | null; inter: Record<string, number>; iplay: { shape: string; step: number } | null };
  }, [visible]);
  const [nav, setNav] = useState(() => enterAt(startPos));
  const pos = nav.pos;
  const setPos = useCallback((p: number) => setNav(enterAt(p)), [enterAt]);
  const [size, setSize] = useState({ w: window.innerWidth, h: window.innerHeight });
  const [controls, setControls] = useState(true);
  const [presenter, setPresenter] = useState(presenterInit);
  const [started] = useState(() => Date.now());
  const [now, setNow] = useState(() => Date.now());
  const typed = useRef("");
  const ref = useRef<HTMLDivElement>(null);
  const hideTimer = useRef<ReturnType<typeof setTimeout>>();
  const exitedRef = useRef(false);
  const fsEntered = useRef(false);

  // Giá trị mới nhất qua ref để `exit` ổn định — effect toàn màn hình chỉ chạy một lần khi mở.
  const latest = useRef({ pos, visible, onExit, startIndex });
  latest.current = { pos, visible, onExit, startIndex };
  const exit = useCallback(() => {
    if (exitedRef.current) return;
    exitedRef.current = true;
    if (document.fullscreenElement) void document.exitFullscreen().catch(() => undefined);
    const l = latest.current;
    l.onExit(l.visible[l.pos]?.i ?? l.startIndex);
  }, []);

  // Tiến: chạy bước hoạt ảnh kế tiếp của slide, hết bước mới sang slide sau. Lùi: bỏ bước vừa chạy, hết thì về slide trước (trạng thái cuối).
  const go = useCallback((d: number) => setNav((n) => {
    const { total, auto } = stepInfo(visible[n.pos]?.s.anims);
    if (d > 0) {
      if (n.step < total) return { ...n, step: n.step + 1, play: n.step, iplay: null };
      return n.pos < visible.length - 1 ? enterAt(n.pos + 1) : n;
    }
    if (n.step > auto) return { ...n, step: n.step - 1, play: null, iplay: null };
    if (n.pos <= 0) return n;
    return { pos: n.pos - 1, step: stepInfo(visible[n.pos - 1].s.anims).total, play: null, inter: {}, iplay: null };
  }), [visible, enterAt]);

  const poke = useCallback(() => {
    setControls(true);
    clearTimeout(hideTimer.current);
    hideTimer.current = setTimeout(() => setControls(false), 2000);
  }, []);

  useEffect(() => {
    const el = ref.current;
    el?.focus();
    el?.requestFullscreen?.().catch(() => undefined);
    poke();
    const onResize = () => setSize({ w: window.innerWidth, h: window.innerHeight });
    const onFs = () => {
      if (!document.fullscreenElement && fsEntered.current) exit();
      if (document.fullscreenElement) fsEntered.current = true;
    };
    const tick = setInterval(() => setNow(Date.now()), 1000);
    window.addEventListener("resize", onResize);
    document.addEventListener("fullscreenchange", onFs);
    return () => {
      window.removeEventListener("resize", onResize);
      document.removeEventListener("fullscreenchange", onFs);
      clearTimeout(hideTimer.current);
      clearInterval(tick);
      stopAllSounds();
    };
  }, [exit, poke]);

  const onKey = (e: React.KeyboardEvent) => {
    e.stopPropagation();
    if ((e.target as HTMLElement).closest("video,audio")) return;
    if (e.key === "Escape") {
      e.preventDefault();
      exit();
    } else if (e.key === "p" || e.key === "P") {
      e.preventDefault();
      setPresenter((v) => !v);
    } else if (["ArrowRight", "ArrowDown", "PageDown", " ", "n", "N"].includes(e.key) && !(e.key === " " && typed.current)) {
      e.preventDefault();
      go(1);
    } else if (["ArrowLeft", "ArrowUp", "PageUp", "Backspace"].includes(e.key)) {
      e.preventDefault();
      go(-1);
    } else if (e.key === "Home") setPos(0);
    else if (e.key === "End") setPos(visible.length - 1);
    else if (/^\d$/.test(e.key)) typed.current += e.key;
    else if (e.key === "Enter") {
      const n = Number(typed.current);
      typed.current = "";
      if (n >= 1 && n <= visible.length) setPos(n - 1);
      else go(1);
    }
  };

  const cur = visible[pos];
  const next = visible[pos + 1];
  const curInfo = stepInfo(cur?.s.anims);
  const curAnim: AnimView | undefined = cur?.s.anims?.length ? { anims: cur.s.anims, step: nav.step, play: nav.play, inter: nav.inter, iplay: nav.iplay } : undefined;
  // Bấm vào hình kích hoạt (chuỗi tương tác): chạy bước kế của chuỗi đó thay vì sang bước/slide sau. Hết bước thì chạy lại từ đầu.
  const clickTrigger = (target: HTMLElement): boolean => {
    const anims = cur?.s.anims;
    if (!anims?.length) return false;
    const trig = triggerShapes(anims).find((t) => target.closest(`[data-shape="${CSS.escape(t)}"]`));
    if (!trig) return false;
    const total = interactiveSteps(anims, trig).length;
    setNav((n) => {
      const done = n.inter[trig] ?? 0;
      const at = done >= total ? 0 : done;
      return { ...n, play: null, inter: { ...n.inter, [trig]: at + 1 }, iplay: { shape: trig, step: at } };
    });
    return true;
  };
  // Xem trước trong chế độ người thuyết trình: bước hoạt ảnh kế tiếp của slide hiện tại, nếu hết thì slide sau.
  const preview = cur && nav.step < curInfo.total
    ? { slide: cur.s, anim: { anims: cur.s.anims!, step: nav.step + 1, play: null } as AnimView, label: `Bước hoạt ảnh kế tiếp (${nav.step + 1}/${curInfo.total})` }
    : next
      ? { slide: next.s, anim: next.s.anims?.length ? ({ anims: next.s.anims, step: stepInfo(next.s.anims).auto, play: null } as AnimView) : undefined, label: "Slide kế tiếp" }
      : null;
  const sw = px(deck.size.cx);
  const sh = px(deck.size.cy);
  const scale = Math.min(size.w / sw, size.h / sh);
  const elapsed = Math.max(0, Math.floor((now - started) / 1000));

  return (
    <div ref={ref} className={`ps-present ${controls ? "" : "is-idle"} ${presenter ? "is-presenter" : ""}`} tabIndex={-1} onKeyDown={onKey} onMouseMove={poke} role="dialog" aria-label="Trình chiếu"
      onClick={(e) => {
        if ((e.target as HTMLElement).closest(".ps-present-pill,.ps-presenter-side,video,audio")) return;
        if (clickTrigger(e.target as HTMLElement)) return;
        go(1);
      }}
      onContextMenu={(e) => {
        e.preventDefault();
        go(-1);
      }}>
      {!cur ? (
        <div className="ps-present-end">Không có slide hiển thị (tất cả đều ẩn). Nhấn Esc để thoát.</div>
      ) : (
        // Cùng một cây cho cả hai chế độ: bật/tắt P không gắn lại slide hiện tại → video/âm thanh tiếp tục phát.
        <div className={presenter ? "ps-presenter" : "ps-single"}>
          <div className={presenter ? "ps-presenter-main" : "ps-single"}>
            {presenter && <div className="ps-presenter-label">Slide hiện tại · {pos + 1} / {visible.length}{curInfo.total ? ` · hoạt ảnh ${nav.step}/${curInfo.total}` : ""}</div>}
            <ScaledSlide slide={cur.s} deck={deck} width={presenter ? Math.min(size.w * 0.62, (size.h - 120) * (sw / sh)) : sw * scale} loader={loadMedia} animate media anim={curAnim} />
          </div>
          {presenter && (
            <div className="ps-presenter-side">
              <div className="ps-presenter-timer" aria-label="Thời gian đã trình bày">
                <Icon name="clock" size={18} /> {fmtTime(elapsed)}
                <span className="ps-presenter-clock">{new Date(now).toLocaleTimeString("vi-VN", { hour: "2-digit", minute: "2-digit" })}</span>
              </div>
              <div className="ps-presenter-label">{preview?.label ?? "Slide kế tiếp"}</div>
              {preview ? <ScaledSlide key={`pv-${preview.slide.key}`} slide={preview.slide} deck={deck} width={Math.min(size.w * 0.3, 420)} anim={preview.anim} /> : <div className="ps-presenter-none">Hết bài trình chiếu</div>}
              <div className="ps-presenter-label">Ghi chú</div>
              <div className="ps-presenter-notes">{cur.s.notesText?.trim() ? cur.s.notesText : <em>(Slide này không có ghi chú)</em>}</div>
              <div className="ps-presenter-hint">P: tắt chế độ người thuyết trình · ←/→: chuyển slide · Esc: thoát</div>
            </div>
          )}
        </div>
      )}
      <div className="ps-present-pill" role="toolbar" aria-label="Điều khiển trình chiếu">
        <button type="button" aria-label="Slide trước" onClick={() => go(-1)} disabled={pos === 0 && nav.step <= curInfo.auto}><Icon name="chevronLeft" size={18} /></button>
        <span aria-live="polite">{visible.length ? pos + 1 : 0} / {visible.length}</span>
        <button type="button" aria-label="Slide sau" onClick={() => go(1)} disabled={pos >= visible.length - 1 && nav.step >= curInfo.total}><Icon name="chevronRight" size={18} /></button>
        <span className="ps-present-sep" />
        <button type="button" aria-pressed={presenter} aria-label="Chế độ người thuyết trình (P)" title="Chế độ người thuyết trình (P)" onClick={() => setPresenter((v) => !v)}><Icon name="note" size={18} /></button>
        <button type="button" aria-label="Thoát trình chiếu (Esc)" title="Thoát trình chiếu (Esc)" onClick={exit}><Icon name="slide" size={18} /></button>
      </div>
    </div>
  );
}
