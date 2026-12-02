import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import type { Deck } from "@taki/pptx-engine";
import { Icon } from "@taki/ui";
import { px, SlideView } from "./render";

/** Trình chiếu toàn màn hình (UI-11). Slide ẩn được bỏ qua. */
export function Present({ deck, startIndex, onExit }: { deck: Deck; startIndex: number; onExit: (lastIndex: number) => void }) {
  const visible = useMemo(() => deck.slides.map((s, i) => ({ s, i })).filter((x) => !x.s.hidden), [deck.slides]);
  const startPos = Math.max(0, visible.findIndex((x) => x.i >= startIndex));
  const [pos, setPos] = useState(startPos);
  const [size, setSize] = useState({ w: window.innerWidth, h: window.innerHeight });
  const [controls, setControls] = useState(true);
  const typed = useRef("");
  const ref = useRef<HTMLDivElement>(null);
  const hideTimer = useRef<ReturnType<typeof setTimeout>>();
  const exitedRef = useRef(false);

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

  const go = useCallback((d: number) => setPos((p) => Math.min(visible.length - 1, Math.max(0, p + d))), [visible.length]);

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
    window.addEventListener("resize", onResize);
    document.addEventListener("fullscreenchange", onFs);
    return () => {
      window.removeEventListener("resize", onResize);
      document.removeEventListener("fullscreenchange", onFs);
      clearTimeout(hideTimer.current);
    };
  }, [exit, poke]);
  const fsEntered = useRef(false);

  const onKey = (e: React.KeyboardEvent) => {
    e.stopPropagation();
    if (e.key === "Escape") {
      e.preventDefault();
      exit();
    } else if (["ArrowRight", "ArrowDown", "PageDown", " ", "n", "N"].includes(e.key) && !(e.key === " " && typed.current)) {
      e.preventDefault();
      go(1);
    } else if (["ArrowLeft", "ArrowUp", "PageUp", "Backspace", "p", "P"].includes(e.key)) {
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
  const sw = px(deck.size.cx);
  const sh = px(deck.size.cy);
  const scale = Math.min(size.w / sw, size.h / sh);
  return (
    <div ref={ref} className={`ps-present ${controls ? "" : "is-idle"}`} tabIndex={-1} onKeyDown={onKey} onMouseMove={poke} role="dialog" aria-label="Trình chiếu"
      onClick={(e) => {
        if ((e.target as HTMLElement).closest(".ps-present-pill")) return;
        go(1);
      }}
      onContextMenu={(e) => {
        e.preventDefault();
        go(-1);
      }}>
      {cur ? (
        <div style={{ width: sw * scale, height: sh * scale, position: "relative", overflow: "hidden" }}>
          <div style={{ transform: `scale(${scale})`, transformOrigin: "0 0", position: "absolute" }}>
            <SlideView slide={cur.s} deck={deck} />
          </div>
        </div>
      ) : (
        <div className="ps-present-end">Không có slide hiển thị (tất cả đều ẩn). Nhấn Esc để thoát.</div>
      )}
      <div className="ps-present-pill" role="toolbar" aria-label="Điều khiển trình chiếu">
        <button type="button" aria-label="Slide trước" onClick={() => go(-1)} disabled={pos === 0}><Icon name="chevronLeft" size={18} /></button>
        <span aria-live="polite">{visible.length ? pos + 1 : 0} / {visible.length}</span>
        <button type="button" aria-label="Slide sau" onClick={() => go(1)} disabled={pos >= visible.length - 1}><Icon name="chevronRight" size={18} /></button>
        <span className="ps-present-sep" />
        <button type="button" aria-label="Thoát trình chiếu (Esc)" title="Thoát trình chiếu (Esc)" onClick={exit}><Icon name="slide" size={18} /></button>
      </div>
    </div>
  );
}
