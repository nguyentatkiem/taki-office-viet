import { useState, type ReactNode } from "react";
import { Icon, ToolButton } from "@taki/ui";
import type { FormatState, SlideActions } from "./actions";

export const FONTS = ["Arial", "Calibri", "Calibri Light", "Cambria", "Georgia", "Segoe UI", "Tahoma", "Times New Roman", "Verdana", "Roboto", "Noto Sans", "Montserrat"];
export const SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 72, 96];

type Tab = "home" | "insert" | "design" | "show" | "view";
const TABS: [Tab, string][] = [
  ["home", "Trang đầu"],
  ["insert", "Chèn"],
  ["design", "Thiết kế"],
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

function Group({ label, children }: { label: string; children: ReactNode }) {
  return (
    <div className="ps-group" role="group" aria-label={label}>
      <div className="ps-group-body">{children}</div>
      <div className="ps-group-label">{label}</div>
    </div>
  );
}

export function Ribbon({ f, a, readOnly, sizeInfo, panelOpen, hiddenCurrent }: { f: FormatState; a: SlideActions; readOnly: boolean; sizeInfo: string; panelOpen: boolean; hiddenCurrent: boolean }) {
  const [tab, setTab] = useState<Tab>("home");
  const [shapeMenu, setShapeMenu] = useState(false);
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
        {TABS.map(([k, label]) => (
          <button key={k} type="button" role="tab" aria-selected={tab === k} className={`ps-tab ${tab === k ? "is-active" : ""}`} onClick={() => setTab(k)}>
            {label}
          </button>
        ))}
      </div>
      <div className="ps-tabpanel" role="tabpanel">
        {tab === "home" && (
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
        {tab === "insert" && (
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
            <Group label="Chưa hỗ trợ (P1)">
              <Big icon="table" label="Bảng" disabled title="Bảng trong slide thuộc bản nâng cao (P1)" />
              <Big icon="sheet" label="Biểu đồ" disabled title="Biểu đồ thuộc bản nâng cao (P1 · PPT-06)" />
            </Group>
          </>
        )}
        {tab === "design" && (
          <>
            <Group label="Kích thước slide">
              <div className="ps-info">{sizeInfo}<br /><span className="ps-muted">Tệp mới dùng 16:9; tệp mở giữ nguyên kích thước gốc.</span></div>
            </Group>
            <Group label="Theme và master (P1)">
              <Big icon="template" label="Theme" disabled title="Chỉnh theme/master thuộc bản nâng cao (P1 · PPT-05)" />
              <Big icon="layers" label="Master" disabled title="Chỉnh theme/master thuộc bản nâng cao (P1 · PPT-05)" />
            </Group>
          </>
        )}
        {tab === "show" && (
          <>
            <Group label="Bắt đầu trình chiếu">
              <Big icon="play" label="Từ đầu" onClick={() => a.present(false)} title="Trình chiếu từ đầu (F5)" />
              <Big icon="slide" label="Từ slide hiện tại" onClick={() => a.present(true)} title="Từ slide hiện tại (Shift+F5)" />
            </Group>
            <Group label="Thiết lập">
              <Big icon={hiddenCurrent ? "eye" : "eyeOff"} label={hiddenCurrent ? "Hiện slide" : "Ẩn slide"} onClick={a.toggleHidden} disabled={readOnly} />
            </Group>
          </>
        )}
        {tab === "view" && (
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
