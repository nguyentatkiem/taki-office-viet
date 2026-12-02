import { useState } from "react";
import { Icon, ToolButton } from "@taki/ui";
import type { FormatState, SlideActions } from "./actions";
import { fmtCm, parseCm } from "./ops";
import { FONTS, SIZES } from "./Ribbon";

type PTab = "text" | "shape" | "arrange";

function CmInput({ label, value, onChange, disabled }: { label: string; value: number | undefined; onChange: (emu: number) => void; disabled: boolean }) {
  const shown = value === undefined ? "" : fmtCm(value);
  return (
    <label className="ps-num">
      <span>{label}</span>
      <input className="tk-input" key={shown} defaultValue={shown} disabled={disabled} inputMode="decimal" aria-label={`${label} (cm)`}
        onKeyDown={(e) => e.key === "Enter" && (e.target as HTMLInputElement).blur()}
        onBlur={(e) => {
          const v = parseCm(e.target.value);
          if (v !== null && e.target.value !== shown) onChange(v);
        }} />
      <em>cm</em>
    </label>
  );
}

export function FormatPanel({ f, a, onClose, readOnly }: { f: FormatState; a: SlideActions; onClose: () => void; readOnly: boolean }) {
  const [tab, setTab] = useState<PTab>("text");
  const noText = readOnly || !f.hasText;
  const noShape = readOnly || !f.hasShape;
  return (
    <aside className="ps-format" aria-label="Định dạng"
      onMouseDown={(e) => {
        const t = e.target as HTMLElement;
        if (f.editing && t.closest("button")) e.preventDefault();
      }}>
      <header>
        <h3>Định dạng</h3>
        <button type="button" className="tk-tool" aria-label="Đóng bảng định dạng" onClick={onClose}><Icon name="close" size={14} /></button>
      </header>
      <div className="ps-ptabs" role="tablist">
        {([["text", "Văn bản"], ["shape", "Hình dạng"], ["arrange", "Sắp xếp"]] as [PTab, string][]).map(([k, l]) => (
          <button key={k} type="button" role="tab" aria-selected={tab === k} className={tab === k ? "is-active" : ""} onClick={() => setTab(k)}>{l}</button>
        ))}
      </div>
      {!f.count && <p className="tk-empty">Chọn một đối tượng trên slide để định dạng.</p>}
      {tab === "text" && f.count > 0 && (
        <div className="ps-pbody">
          {!f.hasText && <p className="tk-empty">Đối tượng đang chọn không có chữ.</p>}
          <h4>Phông chữ</h4>
          <div className="ps-row">
            <select className="tk-select" style={{ flex: 1 }} aria-label="Phông chữ" disabled={noText} value={f.font === "mixed" ? "" : f.font ?? ""} onChange={(e) => a.runSet({ font: e.target.value })}>
              <option value="">{f.font === "mixed" ? "(Nhiều phông)" : "Mặc định"}</option>
              {[...new Set([...(f.font && f.font !== "mixed" ? [f.font] : []), ...FONTS])].map((x) => <option key={x} value={x}>{x}</option>)}
            </select>
            <select className="tk-select" aria-label="Cỡ chữ" disabled={noText} value={typeof f.sz === "number" ? String(f.sz) : ""} onChange={(e) => a.runSet({ sz: Number(e.target.value) })}>
              {typeof f.sz !== "number" && <option value="">–</option>}
              {[...new Set([...(typeof f.sz === "number" ? [f.sz] : []), ...SIZES])].sort((x, y) => x - y).map((s) => <option key={s} value={s}>{s}</option>)}
            </select>
          </div>
          <div className="ps-row">
            <ToolButton icon="bold" label="Đậm" active={f.b} onClick={() => a.runToggle("b")} disabled={noText} />
            <ToolButton icon="italic" label="Nghiêng" active={f.i} onClick={() => a.runToggle("i")} disabled={noText} />
            <ToolButton icon="underline" label="Gạch chân" active={f.u} onClick={() => a.runToggle("u")} disabled={noText} />
            <ToolButton icon="strike" label="Gạch ngang" active={f.strike} onClick={() => a.runToggle("strike")} disabled={noText} />
            <label className="ps-color" title="Màu chữ">
              <span className="ps-swatch is-big" style={{ background: "#" + (f.color ?? "000000") }} />
              <input type="color" aria-label="Màu chữ" disabled={noText} value={"#" + (f.color ?? "000000")} onChange={(e) => a.runSet({ color: e.target.value.slice(1).toUpperCase() })} />
            </label>
          </div>
          <h4>Căn chỉnh</h4>
          <div className="ps-row">
            <ToolButton icon="alignLeft" label="Căn trái" active={f.align === "l" || !f.align} onClick={() => a.paraSet({ align: "l" })} disabled={noText} />
            <ToolButton icon="alignCenter" label="Căn giữa" active={f.align === "ctr"} onClick={() => a.paraSet({ align: "ctr" })} disabled={noText} />
            <ToolButton icon="alignRight" label="Căn phải" active={f.align === "r"} onClick={() => a.paraSet({ align: "r" })} disabled={noText} />
            <ToolButton icon="alignJustify" label="Căn đều" active={f.align === "just"} onClick={() => a.paraSet({ align: "just" })} disabled={noText} />
          </div>
          <div className="ps-row">
            <button type="button" className={`ps-small ${f.anchor === "t" ? "is-active" : ""}`} onClick={() => a.anchor("t")} disabled={noText}>Trên</button>
            <button type="button" className={`ps-small ${f.anchor === "ctr" ? "is-active" : ""}`} onClick={() => a.anchor("ctr")} disabled={noText}>Giữa</button>
            <button type="button" className={`ps-small ${f.anchor === "b" ? "is-active" : ""}`} onClick={() => a.anchor("b")} disabled={noText}>Dưới</button>
          </div>
          <h4>Giãn dòng</h4>
          <select className="tk-select" aria-label="Giãn dòng" disabled={noText} value={typeof f.lineSpacing === "number" ? String(f.lineSpacing) : f.lineSpacing === undefined ? "1" : ""} onChange={(e) => a.paraSet({ lineSpacing: Number(e.target.value) })}>
            {f.lineSpacing === "mixed" && <option value="">–</option>}
            {[1, 1.2, 1.5, 2].map((v) => <option key={v} value={v}>{v.toFixed(1).replace(".", ",")}</option>)}
          </select>
          <h4>Khoảng cách đoạn</h4>
          <div className="ps-row">
            <label className="ps-num"><span>Trước</span>
              <input className="tk-input" type="number" min={0} max={200} disabled={noText} key={`b${f.spaceBefore}`} defaultValue={f.spaceBefore ?? 0} aria-label="Khoảng cách trước (pt)"
                onBlur={(e) => Number(e.target.value) !== (f.spaceBefore ?? 0) && a.paraSet({ spaceBefore: Math.max(0, Number(e.target.value) || 0) })} /><em>pt</em></label>
            <label className="ps-num"><span>Sau</span>
              <input className="tk-input" type="number" min={0} max={200} disabled={noText} key={`a${f.spaceAfter}`} defaultValue={f.spaceAfter ?? 0} aria-label="Khoảng cách sau (pt)"
                onBlur={(e) => Number(e.target.value) !== (f.spaceAfter ?? 0) && a.paraSet({ spaceAfter: Math.max(0, Number(e.target.value) || 0) })} /><em>pt</em></label>
          </div>
        </div>
      )}
      {tab === "shape" && f.count > 0 && (
        <div className="ps-pbody">
          <h4>Màu nền</h4>
          <div className="ps-row">
            <label className="ps-color" title="Màu nền">
              <span className="ps-swatch is-big" style={{ background: f.fill ? "#" + f.fill : "transparent" }} />
              <input type="color" aria-label="Màu nền" disabled={noShape} value={"#" + (f.fill ?? "FFFFFF")} onChange={(e) => a.fill(e.target.value.slice(1).toUpperCase())} />
            </label>
            <button type="button" className={`ps-small ${f.fill === null ? "is-active" : ""}`} disabled={noShape} onClick={() => a.fill(null)}>Không tô</button>
          </div>
          <h4>Đường viền</h4>
          <div className="ps-row">
            <label className="ps-color" title="Màu viền">
              <span className="ps-swatch is-big" style={{ background: f.line ? "#" + f.line.color : "transparent", outline: "1px solid var(--border)" }} />
              <input type="color" aria-label="Màu viền" disabled={noShape} value={"#" + (f.line?.color ?? "000000")} onChange={(e) => a.line({ color: e.target.value.slice(1).toUpperCase(), width: f.line?.width ?? 12700 })} />
            </label>
            <label className="ps-num"><span>Độ dày</span>
              <select className="tk-select" aria-label="Độ dày viền (pt)" disabled={noShape} value={f.line ? String(f.line.width / 12700) : "0"} onChange={(e) => {
                const v = Number(e.target.value);
                a.line(v ? { color: f.line?.color ?? "000000", width: Math.round(v * 12700) } : null);
              }}>
                <option value="0">Không viền</option>
                {[0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6].map((v) => <option key={v} value={String(v)}>{String(v).replace(".", ",")} pt</option>)}
                {f.line && ![0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6].includes(f.line.width / 12700) && <option value={String(f.line.width / 12700)}>{(f.line.width / 12700).toFixed(2).replace(".", ",")} pt</option>}
              </select>
            </label>
          </div>
        </div>
      )}
      {tab === "arrange" && f.count > 0 && (
        <div className="ps-pbody">
          <h4>Thứ tự lớp</h4>
          <div className="ps-grid2">
            <button type="button" className="ps-small" disabled={readOnly} onClick={() => a.layer("front")}>Lên trên cùng</button>
            <button type="button" className="ps-small" disabled={readOnly} onClick={() => a.layer("forward")}>Lên một lớp</button>
            <button type="button" className="ps-small" disabled={readOnly} onClick={() => a.layer("backward")}>Xuống một lớp</button>
            <button type="button" className="ps-small" disabled={readOnly} onClick={() => a.layer("back")}>Xuống dưới cùng</button>
          </div>
          <h4>Căn {f.count > 1 ? "theo khung chọn" : "theo slide"}</h4>
          <div className="ps-row">
            <ToolButton icon="alignLeft" label="Căn trái" onClick={() => a.align("left")} disabled={readOnly} />
            <ToolButton icon="alignCenter" label="Căn giữa ngang" onClick={() => a.align("center")} disabled={readOnly} />
            <ToolButton icon="alignRight" label="Căn phải" onClick={() => a.align("right")} disabled={readOnly} />
            <ToolButton icon="up" label="Căn trên" onClick={() => a.align("top")} disabled={readOnly} />
            <ToolButton icon="minus" label="Căn giữa dọc" onClick={() => a.align("middle")} disabled={readOnly} />
            <ToolButton icon="down" label="Căn dưới" onClick={() => a.align("bottom")} disabled={readOnly} />
          </div>
          <div className="ps-row">
            <button type="button" className="ps-small" disabled={readOnly || f.count < 3} onClick={() => a.distribute("h")} title="Cần chọn từ 3 đối tượng">Phân bố ngang</button>
            <button type="button" className="ps-small" disabled={readOnly || f.count < 3} onClick={() => a.distribute("v")} title="Cần chọn từ 3 đối tượng">Phân bố dọc</button>
          </div>
          <h4>Vị trí và kích thước</h4>
          <div className="ps-grid2">
            <CmInput label="X" value={f.geo?.x} disabled={readOnly || !f.canEditGeo} onChange={(v) => a.setGeo({ x: v })} />
            <CmInput label="Y" value={f.geo?.y} disabled={readOnly || !f.canEditGeo} onChange={(v) => a.setGeo({ y: v })} />
            <CmInput label="Rộng" value={f.geo?.w} disabled={readOnly || !f.canEditGeo} onChange={(v) => a.setGeo({ w: Math.max(9525, v) })} />
            <CmInput label="Cao" value={f.geo?.h} disabled={readOnly || !f.canEditGeo} onChange={(v) => a.setGeo({ h: Math.max(0, v) })} />
          </div>
          <label className="ps-num"><span>Xoay</span>
            <input className="tk-input" type="number" key={`r${f.geo?.rot}`} defaultValue={f.geo?.rot ?? 0} disabled={readOnly || !f.canEditGeo} aria-label="Góc xoay (độ)"
              onKeyDown={(e) => e.key === "Enter" && (e.target as HTMLInputElement).blur()}
              onBlur={(e) => {
                const v = Number(e.target.value);
                if (Number.isFinite(v) && v !== f.geo?.rot) a.setGeo({ rot: ((v % 360) + 360) % 360 });
              }} /><em>°</em></label>
          {!f.canEditGeo && f.count > 1 && <p className="tk-empty">Nhập số chính xác khi chọn một đối tượng.</p>}
        </div>
      )}
    </aside>
  );
}
