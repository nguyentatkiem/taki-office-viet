import { useState, type ReactNode } from "react";
import { THEME_PRESETS, type ChartType, type ThemeModel, type Transition, type TransitionType } from "@taki/pptx-engine";
import { Icon, ToolButton } from "@taki/ui";
import type { DesignState, FormatState, SlideActions } from "./actions";

export const FONTS = ["Arial", "Calibri", "Calibri Light", "Cambria", "Georgia", "Segoe UI", "Tahoma", "Times New Roman", "Verdana", "Roboto", "Noto Sans", "Montserrat"];
export const SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 72, 96];

type Tab = "home" | "insert" | "table" | "design" | "trans" | "anim" | "show" | "view";
const TABS: [Tab, string][] = [
  ["home", "Trang đầu"],
  ["insert", "Chèn"],
  ["design", "Thiết kế"],
  ["trans", "Chuyển tiếp"],
  ["anim", "Hoạt ảnh"],
  ["show", "Trình chiếu"],
  ["view", "Xem"],
];

function Big({ icon, label, onClick, disabled, children, title }: { icon: string; label: string; onClick?: () => void; disabled?: boolean; children?: ReactNode; title?: string }) {
  return (
    <button type="button" className="ps-big" onClick={onClick} disabled={disabled} title={title ?? label}>
      <Icon name={icon} size={22} />
      <span>{label}</span>
      {children}
    </button>
  );
}

const TRANSITIONS: [TransitionType, string, string][] = [
  ["none", "Không", "close"],
  ["fade", "Mờ dần", "eye"],
  ["push", "Đẩy", "chevronRight"],
  ["wipe", "Quét", "split"],
  ["split", "Tách đôi", "layers"],
  ["cover", "Che phủ", "copy"],
];
const DIRS: [NonNullable<Transition["dir"]>, string][] = [
  ["l", "Từ phải sang trái"],
  ["r", "Từ trái sang phải"],
  ["u", "Từ dưới lên"],
  ["d", "Từ trên xuống"],
];
const CHARTS: [ChartType, string][] = [
  ["col", "Cột"],
  ["bar", "Thanh ngang"],
  ["line", "Đường"],
  ["pie", "Tròn"],
];

function ThemeCard({ t, active, onClick, disabled }: { t: ThemeModel & { name?: string }; active: boolean; onClick: () => void; disabled?: boolean }) {
  const c = t.colors;
  return (
    <button type="button" className={`ps-theme ${active ? "is-active" : ""}`} onClick={onClick} disabled={disabled} aria-pressed={active} title={`${t.name} · ${t.major} / ${t.minor}`}>
      <span className="ps-theme-face" style={{ background: "#" + (c.lt1 ?? "FFFFFF"), color: "#" + (c.dk1 ?? "000000"), fontFamily: t.major }}>
        Aa
        <span className="ps-theme-bar">
          {["accent1", "accent2", "accent3", "accent4"].map((k) => <i key={k} style={{ background: "#" + (c[k] ?? "999999") }} />)}
        </span>
      </span>
      <span className="ps-theme-name">{t.name}</span>
    </button>
  );
}

function sameTheme(a?: ThemeModel, b?: ThemeModel) {
  return !!a && !!b && a.major === b.major && a.minor === b.minor && ["accent1", "accent2", "dk1", "lt1"].every((k) => a.colors[k]?.toUpperCase() === b.colors[k]?.toUpperCase());
}

function Group({ label, children }: { label: string; children: ReactNode }) {
  return (
    <div className="ps-group" role="group" aria-label={label}>
      <div className="ps-group-body">{children}</div>
      <div className="ps-group-label">{label}</div>
    </div>
  );
}

export function Ribbon({ f, a, d, readOnly, sizeInfo, panelOpen, hiddenCurrent }: { f: FormatState; a: SlideActions; d: DesignState; readOnly: boolean; sizeInfo: string; panelOpen: boolean; hiddenCurrent: boolean }) {
  const [tab, setTab] = useState<Tab>("home");
  const [shapeMenu, setShapeMenu] = useState(false);
  const [chartMenu, setChartMenu] = useState(false);
  const [tableMenu, setTableMenu] = useState(false);
  const [pick, setPick] = useState<[number, number]>([0, 0]);
  const [borderColor, setBorderColor] = useState("000000");
  const tabs: [Tab, string][] = f.table ? [...TABS.slice(0, 2), ["table", "Bảng"], ...TABS.slice(2)] : TABS;
  const curTab: Tab = tab === "table" && !f.table ? "home" : tab;
  const [sizeMode, setSizeMode] = useState<"scale" | "keep">("scale");
  const [bgAll, setBgAll] = useState(false);
  const tr: Transition = d.transition ?? { type: "none", duration: 700 };
  const setTr = (patch: Partial<Transition>, all = false) => {
    const n: Transition = { ...tr, ...patch };
    delete n.original;
    if (n.type === "split" || n.type === "fade" || n.type === "none") delete n.dir;
    a.setTransition(n.type === "none" ? undefined : n, all);
  };
  const noText = readOnly || !f.hasText;
  const noSel = readOnly || !f.count;
  const font = f.font === "mixed" ? "" : f.font ?? "";
  const size = f.sz === "mixed" ? "" : f.sz ? String(f.sz) : "";
  return (
    <div
      className="ps-ribbon"
      onMouseDown={(e) => {
        // Giữ con trỏ trong ô chữ đang sửa khi bấm nút định dạng.
        const t = e.target as HTMLElement;
        if (f.editing && t.closest("button") && !t.closest(".ps-tabs")) e.preventDefault();
      }}
    >
      <div className="ps-tabs" role="tablist" aria-label="Thanh lệnh trình chiếu">
        {tabs.map(([k, label]) => (
          <button key={k} type="button" role="tab" aria-selected={curTab === k} className={`ps-tab ${curTab === k ? "is-active" : ""} ${k === "table" ? "is-context" : ""}`} onClick={() => setTab(k)}>
            {label}
          </button>
        ))}
      </div>
      <div className="ps-tabpanel" role="tabpanel">
        {curTab === "home" && (
          <>
            <Group label="Bảng tạm">
              <Big icon="copy" label="Dán" onClick={() => a.clipboard("paste")} disabled={readOnly} />
              <div className="ps-stack">
                <button type="button" className="ps-small" onClick={() => a.clipboard("cut")} disabled={noSel}>Cắt</button>
                <button type="button" className="ps-small" onClick={() => a.clipboard("copy")} disabled={!f.count}>Sao chép</button>
              </div>
            </Group>
            <Group label="Phông chữ">
              <div className="ps-stack">
                <div className="ps-row">
                  <select className="tk-select ps-font" aria-label="Phông chữ" value={font} disabled={noText} onChange={(e) => a.runSet({ font: e.target.value })}>
                    {!font && <option value="">{f.font === "mixed" ? "(Nhiều phông)" : "Phông mặc định"}</option>}
                    {[...new Set([...(font ? [font] : []), ...FONTS])].map((x) => (
                      <option key={x} value={x}>{x}</option>
                    ))}
                  </select>
                  <input className="tk-input ps-size" aria-label="Cỡ chữ (pt)" list="ps-sizes" disabled={noText} key={size} defaultValue={size}
                    onKeyDown={(e) => {
                      if (e.key === "Enter") (e.target as HTMLInputElement).blur();
                    }}
                    onBlur={(e) => {
                      const v = Number(e.target.value.replace(",", "."));
                      if (v >= 1 && v <= 400 && String(v) !== size) a.runSet({ sz: v });
                    }} />
                  <datalist id="ps-sizes">{SIZES.map((s) => <option key={s} value={s} />)}</datalist>
                  <ToolButton icon="plus" label="Tăng cỡ chữ" onClick={() => a.fontStep(1)} disabled={noText} />
                  <ToolButton icon="minus" label="Giảm cỡ chữ" onClick={() => a.fontStep(-1)} disabled={noText} />
                </div>
                <div className="ps-row">
                  <ToolButton icon="bold" label="Đậm" shortcut="Ctrl+B" active={f.b} onClick={() => a.runToggle("b")} disabled={noText} />
                  <ToolButton icon="italic" label="Nghiêng" shortcut="Ctrl+I" active={f.i} onClick={() => a.runToggle("i")} disabled={noText} />
                  <ToolButton icon="underline" label="Gạch chân" shortcut="Ctrl+U" active={f.u} onClick={() => a.runToggle("u")} disabled={noText} />
                  <ToolButton icon="strike" label="Gạch ngang" active={f.strike} onClick={() => a.runToggle("strike")} disabled={noText} />
                  <label className="ps-color" title="Màu chữ">
                    <Icon name="color" size={16} />
                    <span className="ps-swatch" style={{ background: "#" + (f.color ?? "000000") }} />
                    <input type="color" aria-label="Màu chữ" disabled={noText} value={"#" + (f.color ?? "000000")} onChange={(e) => a.runSet({ color: e.target.value.slice(1).toUpperCase() })} />
                  </label>
                  <label className="ps-color" title="Tô sáng">
                    <Icon name="highlight" size={16} />
                    <span className="ps-swatch" style={{ background: f.highlight ? "#" + f.highlight : "transparent" }} />
                    <input type="color" aria-label="Màu tô sáng" disabled={noText} value={"#" + (f.highlight ?? "FFFF00")} onChange={(e) => a.runSet({ highlight: e.target.value.slice(1).toUpperCase() })} />
                  </label>
                  <ToolButton icon="close" label="Bỏ tô sáng" onClick={() => a.runSet({ highlight: undefined })} disabled={noText || !f.highlight} />
                </div>
              </div>
            </Group>
            <Group label="Đoạn văn">
              <div className="ps-stack">
                <div className="ps-row">
                  <ToolButton icon="alignLeft" label="Căn trái" active={f.align === "l" || !f.align} onClick={() => a.paraSet({ align: "l" })} disabled={noText} />
                  <ToolButton icon="alignCenter" label="Căn giữa" active={f.align === "ctr"} onClick={() => a.paraSet({ align: "ctr" })} disabled={noText} />
                  <ToolButton icon="alignRight" label="Căn phải" active={f.align === "r"} onClick={() => a.paraSet({ align: "r" })} disabled={noText} />
                  <ToolButton icon="alignJustify" label="Căn đều" active={f.align === "just"} onClick={() => a.paraSet({ align: "just" })} disabled={noText} />
                </div>
                <div className="ps-row">
                  <ToolButton icon="listBullet" label="Gạch đầu dòng" active={f.bullet === true} onClick={() => a.paraSet({ bullet: f.bullet === true ? false : true })} disabled={noText} />
                  <ToolButton icon="listNumber" label="Đánh số" active={f.bullet === "num"} onClick={() => a.paraSet({ bullet: f.bullet === "num" ? false : "num" })} disabled={noText} />
                  <ToolButton icon="chevronLeft" label="Giảm thụt lề" onClick={() => a.indent(-1)} disabled={noText} />
                  <ToolButton icon="chevronRight" label="Tăng thụt lề" onClick={() => a.indent(1)} disabled={noText} />
                </div>
              </div>
            </Group>
            <Group label="Vẽ">
              <div className="ps-menuwrap">
                <Big icon="shape" label="Hình dạng ▾" onClick={() => setShapeMenu((v) => !v)} disabled={readOnly} />
                {shapeMenu && (
                  <div className="ps-menu" role="menu" onMouseLeave={() => setShapeMenu(false)}>
                    <button type="button" role="menuitem" onClick={() => { a.insert("rect"); setShapeMenu(false); }}>▭ Hình chữ nhật</button>
                    <button type="button" role="menuitem" onClick={() => { a.insert("ellipse"); setShapeMenu(false); }}>◯ Hình elip</button>
                    <button type="button" role="menuitem" onClick={() => { a.insert("line"); setShapeMenu(false); }}>╱ Đường thẳng</button>
                  </div>
                )}
              </div>
              <Big icon="image" label="Hình ảnh" onClick={a.insertImage} disabled={readOnly} />
              <Big icon="text" label="Văn bản" onClick={() => a.insert("text")} disabled={readOnly} />
            </Group>
          </>
        )}
        {curTab === "insert" && (
          <>
            <Group label="Slide">
              <Big icon="plus" label="Slide mới" onClick={a.addSlide} disabled={readOnly} />
              <Big icon="copy" label="Nhân bản slide" onClick={a.duplicateSlides} disabled={readOnly} />
            </Group>
            <Group label="Đối tượng">
              <Big icon="text" label="Hộp văn bản" onClick={() => a.insert("text")} disabled={readOnly} />
              <Big icon="shape" label="Hình chữ nhật" onClick={() => a.insert("rect")} disabled={readOnly} />
              <Big icon="shape" label="Hình elip" onClick={() => a.insert("ellipse")} disabled={readOnly} />
              <Big icon="minus" label="Đường thẳng" onClick={() => a.insert("line")} disabled={readOnly} />
              <Big icon="image" label="Hình ảnh" onClick={a.insertImage} disabled={readOnly} />
            </Group>
            <Group label="Biểu đồ">
              <div className="ps-menuwrap">
                <Big icon="sheet" label="Biểu đồ ▾" onClick={() => setChartMenu((v) => !v)} disabled={readOnly} title="Chèn biểu đồ thật (cột, thanh, đường, tròn) kèm bảng dữ liệu" />
                {chartMenu && (
                  <div className="ps-menu" role="menu" onMouseLeave={() => setChartMenu(false)}>
                    {CHARTS.map(([t, label]) => (
                      <button key={t} type="button" role="menuitem" onClick={() => { a.insertChart(t); setChartMenu(false); }}>Biểu đồ {label.toLowerCase()}</button>
                    ))}
                  </div>
                )}
              </div>
              <Big icon="pen" label="Sửa dữ liệu" onClick={a.editChart} disabled={readOnly || d.chartSel === undefined || d.chartSel !== ""}
                title={d.chartSel ? `Biểu đồ chỉ xem: ${d.chartSel}` : "Chọn một biểu đồ để sửa dữ liệu"} />
            </Group>
            <Group label="Bảng">
              <div className="ps-menuwrap">
                <Big icon="table" label="Bảng ▾" onClick={() => setTableMenu((v) => !v)} disabled={readOnly} title="Chèn bảng: chọn số hàng × cột" />
                {tableMenu && (
                  <div className="ps-menu ps-tblpick" role="dialog" aria-label="Chọn kích thước bảng" onMouseLeave={() => setTableMenu(false)}>
                    <div className="ps-tblpick-grid" role="grid">
                      {Array.from({ length: 8 }, (_, r) => (
                        <div key={r} role="row" className="ps-tblpick-row">
                          {Array.from({ length: 10 }, (_, c) => (
                            <button key={c} type="button" role="gridcell" aria-label={`Bảng ${r + 1} hàng × ${c + 1} cột`}
                              className={r < pick[0] && c < pick[1] ? "is-on" : ""}
                              onMouseEnter={() => setPick([r + 1, c + 1])}
                              onFocus={() => setPick([r + 1, c + 1])}
                              onClick={() => { a.insertTable(r + 1, c + 1); setTableMenu(false); }} />
                          ))}
                        </div>
                      ))}
                    </div>
                    <div className="ps-tblpick-label">{pick[0] ? `${pick[0]} hàng × ${pick[1]} cột` : "Rê chuột để chọn kích thước"}</div>
                  </div>
                )}
              </div>
            </Group>
          </>
        )}
        {curTab === "table" && f.table && (
          <>
            <Group label="Hàng và cột">
              <div className="ps-stack">
                <div className="ps-row">
                  <button type="button" className="ps-small" onClick={() => a.tableRow(false)} disabled={readOnly}>Chèn hàng trên</button>
                  <button type="button" className="ps-small" onClick={() => a.tableRow(true)} disabled={readOnly}>Chèn hàng dưới</button>
                </div>
                <div className="ps-row">
                  <button type="button" className="ps-small" onClick={() => a.tableCol(false)} disabled={readOnly}>Chèn cột trái</button>
                  <button type="button" className="ps-small" onClick={() => a.tableCol(true)} disabled={readOnly}>Chèn cột phải</button>
                </div>
              </div>
              <div className="ps-stack">
                <button type="button" className="ps-small" onClick={a.tableDeleteRows} disabled={readOnly || !f.table.hasCells} title={f.table.hasCells ? "Xóa các hàng đang chọn" : "Chọn ô trước"}>Xóa hàng</button>
                <button type="button" className="ps-small" onClick={a.tableDeleteCols} disabled={readOnly || !f.table.hasCells} title={f.table.hasCells ? "Xóa các cột đang chọn" : "Chọn ô trước"}>Xóa cột</button>
                <button type="button" className="ps-small" onClick={a.deleteTable} disabled={readOnly}>Xóa bảng</button>
              </div>
            </Group>
            <Group label="Gộp ô">
              <Big icon="merge" label="Gộp ô" onClick={a.tableMerge} disabled={readOnly || !f.table.canMerge} title={f.table.canMerge ? "Gộp các ô đang chọn" : "Chọn từ hai ô trở lên (giữ Shift khi bấm hoặc dùng Shift+mũi tên)"} />
              <Big icon="split" label="Tách ô" onClick={a.tableSplit} disabled={readOnly || !f.table.canSplit} title={f.table.canSplit ? "Tách ô đã gộp" : "Chọn một ô đã gộp"} />
            </Group>
            <Group label="Nền và viền ô">
              <div className="ps-stack">
                <div className="ps-row">
                  <label className="ps-color" title="Màu nền ô">
                    <Icon name="color" size={16} />
                    <span className="ps-swatch" style={{ background: f.table.fill ? "#" + f.table.fill : "transparent" }} />
                    <input type="color" aria-label="Màu nền ô" disabled={readOnly} value={"#" + (f.table.fill ?? "FFFFFF")} onChange={(e) => a.fill(e.target.value.slice(1).toUpperCase())} />
                  </label>
                  <button type="button" className="ps-small" onClick={() => a.fill(null)} disabled={readOnly}>Không tô</button>
                </div>
                <div className="ps-row">
                  <label className="ps-color" title="Màu viền">
                    <Icon name="pen" size={16} />
                    <span className="ps-swatch" style={{ background: "#" + borderColor }} />
                    <input type="color" aria-label="Màu viền ô" disabled={readOnly} value={"#" + borderColor} onChange={(e) => setBorderColor(e.target.value.slice(1).toUpperCase())} />
                  </label>
                  <button type="button" className="ps-small" onClick={() => a.tableBorders("all", borderColor, 12700)} disabled={readOnly}>Viền mảnh</button>
                  <button type="button" className="ps-small" onClick={() => a.tableBorders("all", borderColor, 28575)} disabled={readOnly}>Viền đậm</button>
                  <button type="button" className="ps-small" onClick={() => a.tableBorders("none")} disabled={readOnly}>Bỏ viền</button>
                </div>
              </div>
            </Group>
            <Group label="Căn trong ô">
              <div className="ps-stack">
                <div className="ps-row">
                  <ToolButton icon="alignLeft" label="Căn trái" active={f.align === "l" || !f.align} onClick={() => a.paraSet({ align: "l" })} disabled={readOnly} />
                  <ToolButton icon="alignCenter" label="Căn giữa" active={f.align === "ctr"} onClick={() => a.paraSet({ align: "ctr" })} disabled={readOnly} />
                  <ToolButton icon="alignRight" label="Căn phải" active={f.align === "r"} onClick={() => a.paraSet({ align: "r" })} disabled={readOnly} />
                </div>
                <div className="ps-row">
                  <button type="button" className={`ps-small ${f.anchor === "t" || !f.anchor ? "is-active" : ""}`} onClick={() => a.anchor("t")} disabled={readOnly}>Trên</button>
                  <button type="button" className={`ps-small ${f.anchor === "ctr" ? "is-active" : ""}`} onClick={() => a.anchor("ctr")} disabled={readOnly}>Giữa</button>
                  <button type="button" className={`ps-small ${f.anchor === "b" ? "is-active" : ""}`} onClick={() => a.anchor("b")} disabled={readOnly}>Dưới</button>
                </div>
              </div>
            </Group>
            <Group label="Hướng dẫn">
              <div className="ps-hint">{f.table.rows} hàng × {f.table.cols} cột · Nhấp vào ô để chọn, Shift+nhấp hoặc Shift+mũi tên để chọn nhiều ô, nhấp đúp (hoặc Enter) để gõ, Tab sang ô kế, kéo đường chia để đổi độ rộng cột/hàng.</div>
            </Group>
          </>
        )}
        {curTab === "design" && (
          <>
            <Group label="Chủ đề (theme)">
              <div className="ps-themes" role="list">
                {THEME_PRESETS.map((t) => (
                  <ThemeCard key={t.name} t={t} active={sameTheme(t, d.theme)} disabled={readOnly || !d.theme} onClick={() => a.applyTheme(t)} />
                ))}
              </div>
            </Group>
            <Group label="Tùy biến theme">
              <div className="ps-stack">
                <div className="ps-row">
                  {(["accent1", "accent2", "accent3", "accent4", "accent5", "accent6"] as const).map((k, i) => (
                    <label key={k} className="ps-color" title={`Màu nhấn ${i + 1}`}>
                      <span className="ps-swatch" style={{ background: "#" + (d.theme?.colors[k] ?? "CCCCCC") }} />
                      <input type="color" aria-label={`Màu nhấn ${i + 1}`} disabled={readOnly || !d.theme} value={"#" + (d.theme?.colors[k] ?? "CCCCCC")}
                        onChange={(e) => d.theme && a.applyTheme({ ...d.theme, colors: { ...d.theme.colors, [k]: e.target.value.slice(1).toUpperCase() } })} />
                    </label>
                  ))}
                </div>
                <div className="ps-row">
                  <select className="tk-select ps-font" aria-label="Phông tiêu đề (theme)" disabled={readOnly || !d.theme} value={d.theme?.major ?? ""} onChange={(e) => d.theme && a.applyTheme({ ...d.theme, major: e.target.value })}>
                    {[...new Set([d.theme?.major ?? "", ...FONTS])].filter(Boolean).map((x) => <option key={x} value={x}>Tiêu đề: {x}</option>)}
                  </select>
                  <select className="tk-select ps-font" aria-label="Phông nội dung (theme)" disabled={readOnly || !d.theme} value={d.theme?.minor ?? ""} onChange={(e) => d.theme && a.applyTheme({ ...d.theme, minor: e.target.value })}>
                    {[...new Set([d.theme?.minor ?? "", ...FONTS])].filter(Boolean).map((x) => <option key={x} value={x}>Nội dung: {x}</option>)}
                  </select>
                </div>
              </div>
            </Group>
            <Group label="Kích thước slide">
              <div className="ps-stack">
                <div className="ps-row">
                  <button type="button" className={`ps-chip ${d.ratio === "16:9" ? "is-active" : ""}`} disabled={readOnly || d.ratio === "16:9"} onClick={() => a.setSlideSize("16:9", sizeMode)}>16:9</button>
                  <button type="button" className={`ps-chip ${d.ratio === "4:3" ? "is-active" : ""}`} disabled={readOnly || d.ratio === "4:3"} onClick={() => a.setSlideSize("4:3", sizeMode)}>4:3</button>
                </div>
                <div className="ps-row" role="radiogroup" aria-label="Khi đổi kích thước">
                  <label><input type="radio" name="ps-sizemode" checked={sizeMode === "scale"} onChange={() => setSizeMode("scale")} /> Thu phóng</label>
                  <label><input type="radio" name="ps-sizemode" checked={sizeMode === "keep"} onChange={() => setSizeMode("keep")} /> Giữ nguyên</label>
                </div>
                <span className="ps-muted">{sizeInfo}</span>
              </div>
            </Group>
            <Group label="Nền slide">
              <div className="ps-stack">
                <div className="ps-row">
                  <label className="ps-color" title="Màu nền">
                    <Icon name="palette" size={16} />
                    <span className="ps-swatch" style={{ background: "#" + (d.background ?? "FFFFFF") }} />
                    <input type="color" aria-label="Màu nền" disabled={readOnly} value={"#" + (d.background ?? "FFFFFF")} onChange={(e) => a.setBackground(e.target.value.slice(1).toUpperCase(), bgAll)} />
                  </label>
                  <ToolButton icon="image" label="Ảnh nền…" onClick={() => a.backgroundImage(bgAll)} disabled={readOnly} />
                  <ToolButton icon="close" label="Đặt lại nền theo bố cục" onClick={() => a.setBackground(null, bgAll)} disabled={readOnly} />
                </div>
                <label><input type="checkbox" checked={bgAll} onChange={(e) => setBgAll(e.target.checked)} /> Áp dụng cho tất cả slide</label>
                {d.hasBgImage && <span className="ps-muted">Slide đang dùng ảnh nền.</span>}
              </div>
            </Group>
          </>
        )}
        {curTab === "trans" && (
          <>
            <Group label="Hiệu ứng chuyển trang">
              {TRANSITIONS.map(([t, label, icon]) => (
                <Big key={t} icon={icon} label={label} onClick={() => setTr({ type: t })} disabled={readOnly} title={label}>
                  {tr.type === t && <span className="ps-check" aria-label="đang chọn">✓</span>}
                </Big>
              ))}
            </Group>
            <Group label="Tùy chọn">
              <div className="ps-stack">
                <select className="tk-select" aria-label="Hướng" disabled={readOnly || !["push", "wipe", "cover"].includes(tr.type)} value={tr.dir ?? (tr.type === "push" ? "u" : tr.type === "wipe" ? "r" : "l")} onChange={(e) => setTr({ dir: e.target.value as Transition["dir"] })}>
                  {DIRS.map(([v, l]) => <option key={v} value={v}>{l}</option>)}
                </select>
                <label className="ps-row">Thời lượng
                  <select className="tk-select" aria-label="Thời lượng" disabled={readOnly || tr.type === "none"} value={tr.duration <= 600 ? 500 : tr.duration <= 900 ? 750 : 1000} onChange={(e) => setTr({ duration: Number(e.target.value) })}>
                    <option value={500}>Nhanh · 0,5 giây</option>
                    <option value={750}>Vừa · 0,75 giây</option>
                    <option value={1000}>Chậm · 1 giây</option>
                  </select>
                </label>
                {d.transition?.original && <span className="ps-muted">Hiệu ứng gốc "{d.transition.original}" — xem trước dạng mờ dần; giữ nguyên khi lưu nếu không đổi.</span>}
              </div>
            </Group>
            <Group label="Áp dụng">
              <Big icon="play" label="Xem trước" onClick={a.previewTransition} disabled={tr.type === "none"} />
              <Big icon="copy" label="Áp dụng cho tất cả" onClick={() => setTr({}, true)} disabled={readOnly} />
            </Group>
          </>
        )}
        {curTab === "anim" && (
          <>
            <Group label="Hoạt ảnh có sẵn (giữ nguyên khi lưu)">
              <div className="ps-anim-list" role="list" aria-label="Hoạt ảnh có sẵn trên slide">
                {d.animations.length ? (
                  d.animations.map((x, i) => (
                    <div key={i} role="listitem" className="ps-anim-item"><span className="ps-anim-n">{i + 1}</span> {x.kind} · {x.target}</div>
                  ))
                ) : (
                  <div className="ps-muted">Slide này không có hoạt ảnh.</div>
                )}
              </div>
            </Group>
            <Group label="Phạm vi">
              <div className="ps-info">Hoạt ảnh từ PowerPoint được giữ nguyên trong tệp khi lưu.<br /><span className="ps-muted">Thêm/sửa hoạt ảnh và chạy hoạt ảnh khi trình chiếu chưa có trong bản này.</span></div>
            </Group>
          </>
        )}
        {curTab === "show" && (
          <>
            <Group label="Bắt đầu trình chiếu">
              <Big icon="play" label="Từ đầu" onClick={() => a.present(false)} title="Trình chiếu từ đầu (F5)" />
              <Big icon="slide" label="Từ slide hiện tại" onClick={() => a.present(true)} title="Từ slide hiện tại (Shift+F5)" />
              <Big icon="note" label="Người thuyết trình" onClick={() => a.present(true, true)} title="Chế độ người thuyết trình: slide hiện tại, slide kế, ghi chú, đồng hồ (phím P khi trình chiếu)" />
            </Group>
            <Group label="Thiết lập">
              <Big icon={hiddenCurrent ? "eye" : "eyeOff"} label={hiddenCurrent ? "Hiện slide" : "Ẩn slide"} onClick={a.toggleHidden} disabled={readOnly} />
            </Group>
          </>
        )}
        {curTab === "view" && (
          <>
            <Group label="Thu phóng">
              <Big icon="minus" label="Thu nhỏ" onClick={() => a.zoom(-1)} />
              <Big icon="plus" label="Phóng to" onClick={() => a.zoom(1)} />
              <Big icon="split" label="Vừa cửa sổ" onClick={() => a.zoom(0)} />
            </Group>
            <Group label="Hiển thị">
              <Big icon="settings" label={panelOpen ? "Ẩn định dạng" : "Hiện định dạng"} onClick={a.togglePanel} />
            </Group>
          </>
        )}
      </div>
    </div>
  );
}
