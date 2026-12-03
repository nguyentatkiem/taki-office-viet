import { useEffect, useRef, useState, type ButtonHTMLAttributes, type ReactNode } from "react";

/** Icon bổ sung cho ribbon Word (24×24, nét đơn). */
const P: Record<string, string> = {
  paste: "M9 4h6v3H9zM7 5H5v16h14V5h-2M8 12h8M8 16h5",
  cut: "M6 7a2.5 2.5 0 1 0 0-.01M6 20a2.5 2.5 0 1 0 0-.01M8 8.5l11 9M8 18.5l11-9",
  copy: "M8 8h12v12H8zM4 16V4h12",
  undo: "M9 14L4 9l5-5M4 9h10a6 6 0 0 1 0 12h-3",
  redo: "M15 14l5-5-5-5M20 9H10a6 6 0 0 0 0 12h3",
  bold: "M7 5h6a3.5 3.5 0 0 1 0 7H7zM7 12h7a3.5 3.5 0 0 1 0 7H7z",
  italic: "M10 5h8M6 19h8M14 5l-4 14",
  underline: "M7 4v7a5 5 0 0 0 10 0V4M5 20h14",
  strike: "M5 12h14M16 7a4 3 0 0 0-8 0c0 4 8 2 8 6a4 3 0 0 1-8 1",
  alignLeft: "M4 6h16M4 10h10M4 14h16M4 18h10",
  alignCenter: "M4 6h16M7 10h10M4 14h16M7 18h10",
  alignRight: "M4 6h16M10 10h10M4 14h16M10 18h10",
  alignJustify: "M4 6h16M4 10h16M4 14h16M4 18h16",
  listBullet: "M9 6h11M9 12h11M9 18h11M4.5 6h.01M4.5 12h.01M4.5 18h.01",
  listNumber: "M10 6h10M10 12h10M10 18h10M4 5l1.5-1V9M3.5 15.5a1.5 1.5 0 0 1 3 0c0 1-3 2-3 3.5h3",
  indent: "M4 5h16M10 10h10M10 14h10M4 19h16M4 9l3 3-3 3",
  outdent: "M4 5h16M10 10h10M10 14h10M4 19h16M7 9l-3 3 3 3",
  search: "M11 4a7 7 0 1 0 0 14 7 7 0 0 0 0-14zM20 20l-4-4",
  table: "M4 5h16v14H4zM4 10h16M4 15h16M10 5v14",
  image: "M4 5h16v14H4zM4 16l5-5 4 4 2-2 5 5M15.5 8.5h.01",
  pageBreak: "M6 3v6h12V3M6 21v-6h12v6M3 12h3M9 12h2M13 12h2M18 12h3",
  link: "M10 14a4 4 0 0 0 5.7 0l3-3a4 4 0 0 0-5.7-5.7l-1 1M14 10a4 4 0 0 0-5.7 0l-3 3a4 4 0 0 0 5.7 5.7l1-1",
  paper: "M7 3h7l5 5v13H7zM14 3v5h5",
  orientation: "M4 7h10v14H4zM10 3h10v10",
  margins: "M4 4h16v16H4zM8 4v16M16 4v16M4 8h16M4 16h16",
  outline: "M4 6h16M8 12h12M12 18h8",
  zoomIn: "M11 4a7 7 0 1 0 0 14 7 7 0 0 0 0-14zM20 20l-4-4M8 11h6M11 8v6",
  zoomOut: "M11 4a7 7 0 1 0 0 14 7 7 0 0 0 0-14zM20 20l-4-4M8 11h6",
  clear: "M4 19h9M7 15L15 5l5 4-8 10zM14 19h6",
  grow: "M3 19l5-14 5 14M5 14h6M17 5v6M14 8h6",
  shrink: "M3 19l5-14 5 14M5 14h6M14 8h6",
  caret: "M7 10l5 5 5-5",
  rowAbove: "M4 12h16v8H4zM12 3v6M9 6h6",
  rowBelow: "M4 4h16v8H4zM12 15v6M9 18h6",
  colLeft: "M12 4h8v16h-8zM3 12h6M6 9v6",
  colRight: "M4 4h8v16H4zM15 12h6M18 9v6",
  delRow: "M4 9h16v6H4zM9 4l6 3M15 4l-6 3",
  delCol: "M9 4h6v16H9zM3 9l3 6M6 9l-3 6",
  merge: "M8 6H4v12h4M16 6h4v12h-4M9 12h6M12 9l3 3-3 3",
  split: "M4 5h16v14H4zM12 5v14",
  trash: "M5 7h14M10 7V4h4v3M7 7l1 13h8l1-13",
  alt: "M4 5h16v14H4zM8 15l2-6 2 6M8.7 13h2.6M15 9v6",
  export: "M12 4v11M7 9l5-5 5 5M5 15v5h14v-5",
  print: "M7 9V4h10v5M7 17H4v-7h16v7h-3M7 14h10v6H7z",
  highlight: "M9 11l-5 5v4h4l5-5M14 6l4 4M9 11l5-5 4 4-5 5z",
  style: "M4 18l5-12 5 12M6 14h6M15 18c0-2 1.5-3 3-3s2.5.8 2.5 2.5V18M20.5 16.5c-.8.8-2 1.5-3 1.5",
  pen: "M4 20l4-1L19 8l-3-3L5 16zM14 7l3 3",
  comment: "M4 5h16v11H9l-5 4zM8 9h8M8 12h5",
  track: "M4 6h10M4 12h7M4 18h5M14 17l2 2 5-5M17 4l3 3-6 6h-3v-3z",
  markup: "M4 6h16M4 12h10M4 18h6M15 15l5 5M20 15l-5 5",
  accept: "M5 12l5 5 9-10",
  reject: "M6 6l12 12M18 6L6 18",
  prev: "M15 6l-6 6 6 6",
  next: "M9 6l6 6-6 6",
  compare: "M4 4h7v16H4zM13 4h7v16h-7zM6 8h3M6 11h3M15 8h3M15 11h3",
  toc: "M4 6h2M9 6h11M6 11h2M11 11h9M6 16h2M11 16h9",
  headerFooter: "M5 3h14v18H5zM5 7h14M5 17h14M9 5h6M9 19h3",
  pageNumber: "M5 3h14v18H5zM10 17l2-1v-5l-2 1M14 13h1",
  mail: "M3 6h18v12H3zM3 7l9 6 9-6",
  field: "M5 8l-3 4 3 4M19 8l3 4-3 4M9 12h6",
  equation: "M14 5H5l5 7-5 7h9M16 11l5 7M21 11l-5 7",
  spell: "M3 15l3-9 3 9M4 12h4M11 6h3a2 2 0 0 1 0 4h-3V6zm0 4h4a2 2 0 0 1 0 4h-4v-4M16 19l2 2 4-4",
  ai: "M12 3l1.8 5.2L19 10l-5.2 1.8L12 17l-1.8-5.2L5 10l5.2-1.8zM19 16l.8 2.2L22 19l-2.2.8L19 22l-.8-2.2L16 19l2.2-.8z",
};

export function DxIcon({ name, size = 18 }: { name: string; size?: number }) {
  return (
    <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={1.7} strokeLinecap="round" strokeLinejoin="round" aria-hidden="true" focusable="false">
      <path d={P[name] ?? P.paper} />
    </svg>
  );
}

type BtnProps = ButtonHTMLAttributes<HTMLButtonElement> & { icon: string; label: string; active?: boolean; shortcut?: string };

/** Nút nhỏ chỉ có icon. */
export function TBtn({ icon, label, active, shortcut, className = "", ...rest }: BtnProps) {
  return (
    <button
      type="button"
      className={`tk-tool dx-tbtn ${active ? "is-active" : ""} ${className}`}
      aria-label={label}
      aria-pressed={active === undefined ? undefined : active}
      title={shortcut ? `${label} (${shortcut})` : label}
      onMouseDown={(e) => e.preventDefault()}
      {...rest}
    >
      <DxIcon name={icon} size={17} />
    </button>
  );
}

/** Nút lớn: icon phía trên, nhãn phía dưới. */
export function BigBtn({ icon, label, shortcut, className = "", ...rest }: BtnProps) {
  return (
    <button type="button" className={`dx-bigbtn ${className}`} title={shortcut ? `${label} (${shortcut})` : label} onMouseDown={(e) => e.preventDefault()} {...rest}>
      <DxIcon name={icon} size={22} />
      <span>{label}</span>
    </button>
  );
}

export function Group({ label, children }: { label: string; children: ReactNode }) {
  return (
    <div className="dx-group" role="group" aria-label={label}>
      <div className="dx-group-body">{children}</div>
      <div className="dx-group-label">{label}</div>
    </div>
  );
}

/** Nút có menu thả xuống (split button hoặc menu đơn). */
export function Dropdown({ label, button, children, disabled, width = 200 }: { label: string; button: ReactNode; children: (close: () => void) => ReactNode; disabled?: boolean; width?: number }) {
  const [open, setOpen] = useState(false);
  const ref = useRef<HTMLDivElement>(null);
  useEffect(() => {
    if (!open) return;
    const onDown = (e: MouseEvent) => {
      if (!ref.current?.contains(e.target as Node)) setOpen(false);
    };
    const onKey = (e: KeyboardEvent) => {
      if (e.key === "Escape") setOpen(false);
    };
    document.addEventListener("mousedown", onDown);
    document.addEventListener("keydown", onKey);
    return () => {
      document.removeEventListener("mousedown", onDown);
      document.removeEventListener("keydown", onKey);
    };
  }, [open]);
  return (
    <div className="dx-dd" ref={ref}>
      <button
        type="button"
        className={`tk-tool dx-dd-trigger ${open ? "is-active" : ""}`}
        aria-label={label}
        title={label}
        aria-haspopup="menu"
        aria-expanded={open}
        disabled={disabled}
        onMouseDown={(e) => e.preventDefault()}
        onClick={() => setOpen((o) => !o)}
      >
        {button}
        <DxIcon name="caret" size={12} />
      </button>
      {open && (
        <div className="dx-dd-menu" role="menu" style={{ minWidth: width }}>
          {children(() => setOpen(false))}
        </div>
      )}
    </div>
  );
}

export function MenuItem({ children, onSelect, active }: { children: ReactNode; onSelect: () => void; active?: boolean }) {
  return (
    <button type="button" role="menuitemradio" aria-checked={!!active} className={`dx-menuitem ${active ? "is-active" : ""}`} onMouseDown={(e) => e.preventDefault()} onClick={onSelect}>
      {children}
    </button>
  );
}

export function Swatches({ colors, onPick, autoLabel, onAuto, customLabel }: { colors: string[]; onPick: (c: string) => void; autoLabel: string; onAuto: () => void; customLabel: string }) {
  return (
    <div className="dx-swatches">
      <button type="button" className="dx-menuitem" onMouseDown={(e) => e.preventDefault()} onClick={onAuto}>
        {autoLabel}
      </button>
      <div className="dx-swatch-grid">
        {colors.map((c) => (
          <button key={c} type="button" className="dx-swatch" style={{ background: c }} aria-label={`Màu ${c}`} title={c} onMouseDown={(e) => e.preventDefault()} onClick={() => onPick(c)} />
        ))}
      </div>
      <label className="dx-menuitem dx-custom-color">
        {customLabel}
        <input type="color" onChange={(e) => onPick(e.target.value)} />
      </label>
    </div>
  );
}

/** Thước ngang (cm) có vùng lề. */
export function HRuler({ widthPx, marginLeftPx, marginRightPx }: { widthPx: number; marginLeftPx: number; marginRightPx: number }) {
  const pxPerCm = 96 / 2.54;
  const ticks: ReactNode[] = [];
  const cmCount = Math.floor(widthPx / pxPerCm);
  for (let i = 0; i <= cmCount * 4; i++) {
    const x = (i * pxPerCm) / 4;
    const major = i % 4 === 0;
    const half = i % 2 === 0;
    ticks.push(<line key={i} x1={x} x2={x} y1={major ? 9 : half ? 13 : 16} y2={20} />);
    if (major && i > 0 && i / 4 < cmCount) {
      const cm = Math.round(i / 4 - marginLeftPx / pxPerCm);
      ticks.push(
        <text key={`t${i}`} x={x} y={8} textAnchor="middle">
          {Math.abs(cm)}
        </text>,
      );
    }
  }
  return (
    <svg className="dx-hruler" width={widthPx} height={22} aria-hidden="true">
      <rect x={0} y={0} width={marginLeftPx} height={22} className="dx-ruler-margin" />
      <rect x={widthPx - marginRightPx} y={0} width={marginRightPx} height={22} className="dx-ruler-margin" />
      <g className="dx-ruler-ticks">{ticks}</g>
    </svg>
  );
}

/** Thước dọc (cm), lặp theo số trang. */
export function VRuler({ heightPx, pageHeightPx, marginTopPx, marginBottomPx }: { heightPx: number; pageHeightPx: number; marginTopPx: number; marginBottomPx: number }) {
  const pxPerCm = 96 / 2.54;
  const items: ReactNode[] = [];
  const pages = Math.max(1, Math.round(heightPx / pageHeightPx));
  for (let p = 0; p < pages; p++) {
    const top = p * pageHeightPx;
    items.push(<rect key={`m${p}a`} x={0} y={top} width={22} height={marginTopPx} className="dx-ruler-margin" />);
    items.push(<rect key={`m${p}b`} x={0} y={top + pageHeightPx - marginBottomPx} width={22} height={marginBottomPx} className="dx-ruler-margin" />);
    const n = Math.floor(pageHeightPx / pxPerCm);
    for (let i = 1; i < n * 2; i++) {
      const y = top + (i * pxPerCm) / 2;
      const major = i % 2 === 0;
      items.push(<line key={`${p}-${i}`} x1={major ? 9 : 14} x2={20} y1={y} y2={y} />);
      if (major) {
        const cm = Math.round(i / 2 - marginTopPx / pxPerCm);
        items.push(
          <text key={`${p}-t${i}`} x={6} y={y + 3} textAnchor="middle">
            {Math.abs(cm)}
          </text>,
        );
      }
    }
  }
  return (
    <svg className="dx-vruler" width={22} height={heightPx} aria-hidden="true">
      <g className="dx-ruler-ticks">{items}</g>
    </svg>
  );
}
