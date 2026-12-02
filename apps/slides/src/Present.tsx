import { useCallback, useEffect, useMemo, useRef, useState, type CSSProperties } from "react";
import type { Deck, Shape, Slide } from "@taki/pptx-engine";
import { Icon } from "@taki/ui";
import { px, SlideView } from "./render";

/** Đọc dữ liệu media trong gói (đường dẫn part) — trả null nếu không có. */
export type MediaLoader = (partPath: string) => Promise<Uint8Array | null>;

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
        if (m.external) next[s.id] = m.external;
        else if (m.target && loader) {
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

function ScaledSlide({ slide, deck, width, loader, animate, media }: { slide: Slide; deck: Deck; width: number; loader?: MediaLoader; animate?: boolean; media?: boolean }) {
  const sw = px(deck.size.cx);
  const sh = px(deck.size.cy);
  const scale = width / sw;
  const tr = animate ? transitionStyle(slide) : { className: "", style: {} };
  return (
    <div style={{ width: sw * scale, height: sh * scale, position: "relative", overflow: "hidden", background: "#000" }}>
      <div key={slide.key} className={tr.className} style={{ ...tr.style, position: "absolute", inset: 0 }}>
        <div style={{ transform: `scale(${scale})`, transformOrigin: "0 0", position: "absolute", width: sw, height: sh }}>
          <SlideView slide={slide} deck={deck} />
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
  const [pos, setPos] = useState(startPos);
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
    const tick = setInterval(() => setNow(Date.now()), 1000);
    window.addEventListener("resize", onResize);
    document.addEventListener("fullscreenchange", onFs);
    return () => {
      window.removeEventListener("resize", onResize);
      document.removeEventListener("fullscreenchange", onFs);
      clearTimeout(hideTimer.current);
      clearInterval(tick);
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
  const sw = px(deck.size.cx);
  const sh = px(deck.size.cy);
  const scale = Math.min(size.w / sw, size.h / sh);
  const elapsed = Math.max(0, Math.floor((now - started) / 1000));

  return (
    <div ref={ref} className={`ps-present ${controls ? "" : "is-idle"} ${presenter ? "is-presenter" : ""}`} tabIndex={-1} onKeyDown={onKey} onMouseMove={poke} role="dialog" aria-label="Trình chiếu"
      onClick={(e) => {
        if ((e.target as HTMLElement).closest(".ps-present-pill,.ps-presenter-side,video,audio")) return;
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
            {presenter && <div className="ps-presenter-label">Slide hiện tại · {pos + 1} / {visible.length}</div>}
            <ScaledSlide slide={cur.s} deck={deck} width={presenter ? Math.min(size.w * 0.62, (size.h - 120) * (sw / sh)) : sw * scale} loader={loadMedia} animate media />
          </div>
          {presenter && (
            <div className="ps-presenter-side">
              <div className="ps-presenter-timer" aria-label="Thời gian đã trình bày">
                <Icon name="clock" size={18} /> {fmtTime(elapsed)}
                <span className="ps-presenter-clock">{new Date(now).toLocaleTimeString("vi-VN", { hour: "2-digit", minute: "2-digit" })}</span>
              </div>
              <div className="ps-presenter-label">Slide kế tiếp</div>
              {next ? <ScaledSlide slide={next.s} deck={deck} width={Math.min(size.w * 0.3, 420)} /> : <div className="ps-presenter-none">Hết bài trình chiếu</div>}
              <div className="ps-presenter-label">Ghi chú</div>
              <div className="ps-presenter-notes">{cur.s.notesText?.trim() ? cur.s.notesText : <em>(Slide này không có ghi chú)</em>}</div>
              <div className="ps-presenter-hint">P: tắt chế độ người thuyết trình · ←/→: chuyển slide · Esc: thoát</div>
            </div>
          )}
        </div>
      )}
      <div className="ps-present-pill" role="toolbar" aria-label="Điều khiển trình chiếu">
        <button type="button" aria-label="Slide trước" onClick={() => go(-1)} disabled={pos === 0}><Icon name="chevronLeft" size={18} /></button>
        <span aria-live="polite">{visible.length ? pos + 1 : 0} / {visible.length}</span>
        <button type="button" aria-label="Slide sau" onClick={() => go(1)} disabled={pos >= visible.length - 1}><Icon name="chevronRight" size={18} /></button>
        <span className="ps-present-sep" />
        <button type="button" aria-pressed={presenter} aria-label="Chế độ người thuyết trình (P)" title="Chế độ người thuyết trình (P)" onClick={() => setPresenter((v) => !v)}><Icon name="note" size={18} /></button>
        <button type="button" aria-label="Thoát trình chiếu (Esc)" title="Thoát trình chiếu (Esc)" onClick={exit}><Icon name="slide" size={18} /></button>
      </div>
    </div>
  );
}
