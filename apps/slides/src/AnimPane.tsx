import { ANIM_CLASS_LABEL, ANIM_DIR_LABEL, ANIM_PRESET_LABEL, ANIM_TRIGGER_LABEL, presetHasDir, presetsFor, type AnimClass, type AnimDir, type AnimPreset, type AnimTrigger, type SlideAnimation } from "@taki/pptx-engine";
import { Icon } from "@taki/ui";
import type { DesignState, SlideActions } from "./actions";

/** Số thứ tự lần bấm của từng hiệu ứng (0 = tự chạy khi vào slide), như cột số của ngăn hoạt ảnh PowerPoint. */
export function clickNumbers(list: SlideAnimation[]): number[] {
  let n = 0;
  const main = list.filter((a) => !a.onShape);
  return list.map((a) => {
    if (a.onShape) return 0;
    const i = main.indexOf(a);
    if (a.trigger === "click") n++;
    return i === 0 && a.trigger !== "click" ? 0 : n;
  });
}

/** Mô tả thêm của hiệu ứng giữ nguyên (phát được khi trình chiếu). */
function fxNote(a: SlideAnimation): string {
  const f = a.fx;
  if (!f) return "";
  const parts = [f.motion && "đường chuyển động", f.rotate && "xoay", f.scale && "phóng/thu", f.color && "đổi màu", f.repeat && (f.repeat === "indefinite" ? "lặp đến hết" : `lặp ${f.repeat}×`), f.autoRev && "tự đảo chiều", f.soundRid && `âm thanh${f.soundName ? ` “${f.soundName}”` : ""}`].filter(Boolean);
  return parts.length ? ` · ${parts.join(", ")}` : "";
}

const sec = (ms: number) => Math.round(ms / 10) / 100;

export function animLabel(a: SlideAnimation): string {
  return a.preset ? `${ANIM_CLASS_LABEL[a.cls]}: ${ANIM_PRESET_LABEL[a.preset]}${a.dir && presetHasDir(a.preset) ? ` (${ANIM_DIR_LABEL[a.dir].toLowerCase()})` : ""}` : a.label ?? "Hiệu ứng (chỉ xem)";
}

/** Ngăn hoạt ảnh: danh sách hiệu ứng của slide theo thứ tự, sửa kiểu/mẫu/hướng/kích hoạt/thời lượng/độ trễ. */
export function AnimPane({ d, a, readOnly, onClose }: { d: DesignState; a: SlideActions; readOnly: boolean; onClose: () => void }) {
  const list = d.anims;
  const nums = clickNumbers(list);
  const sel = list.find((x) => x.id === d.animSel);
  const ro = readOnly || !sel?.preset;
  const names = d.shapeNames;
  const startValue = sel?.onShape ? "shape" : sel?.trigger ?? "click";
  return (
    <aside className="ps-format ps-animpane" aria-label="Ngăn hoạt ảnh">
      <header>
        <h3>Hoạt ảnh</h3>
        <button type="button" className="tk-tool" aria-label="Đóng ngăn hoạt ảnh" onClick={onClose}><Icon name="close" size={14} /></button>
      </header>
      {list.length ? (
        <ol className="ps-anim-list" aria-label="Danh sách hiệu ứng" role="listbox">
          {list.map((x, i) => (
            <li key={x.id} role="option" aria-selected={x.id === d.animSel} className={`ps-anim-item ps-anim-${x.cls} ${x.id === d.animSel ? "is-sel" : ""} ${x.preset ? "" : "is-raw"}`} onClick={() => a.selectAnim(x.id)}>
              <span className="ps-anim-n" title={x.onShape ? `Khi bấm vào ${names[x.onShape] ?? "hình"}` : nums[i] ? `Lần bấm ${nums[i]}` : "Tự chạy khi vào slide"}>{x.onShape ? "⚡" : x.trigger === "click" || list.filter((y) => !y.onShape)[0] === x ? nums[i] : ""}</span>
              <span className="ps-anim-text">
                <b>{names[x.target] ?? "Đối tượng"}{x.para !== undefined ? ` · đoạn ${x.para + 1}` : ""}</b>
                <small>{animLabel(x)}{x.iterate ? ` · theo ${x.iterate.type === "lt" ? "chữ cái" : "từ"}` : ""}{fxNote(x)} · {x.onShape ? `Khi bấm vào “${names[x.onShape] ?? "hình"}”` : x.trigger === "click" ? "Khi bấm" : x.trigger === "with" ? "Cùng lúc" : "Sau"}</small>
              </span>
              <span className="ps-anim-btns">
                <button type="button" className="tk-tool" aria-label={`Đưa hiệu ứng ${i + 1} lên`} disabled={readOnly || i === 0} onClick={(e) => { e.stopPropagation(); a.moveAnim(x.id, -1); }}><Icon name="up" size={12} /></button>
                <button type="button" className="tk-tool" aria-label={`Đưa hiệu ứng ${i + 1} xuống`} disabled={readOnly || i === list.length - 1} onClick={(e) => { e.stopPropagation(); a.moveAnim(x.id, 1); }}><Icon name="down" size={12} /></button>
                <button type="button" className="tk-tool" aria-label={`Xóa hiệu ứng ${i + 1}`} disabled={readOnly} onClick={(e) => { e.stopPropagation(); a.removeAnim(x.id); }}><Icon name="trash" size={12} /></button>
              </span>
            </li>
          ))}
        </ol>
      ) : (
        <p className="ps-muted">Slide này chưa có hoạt ảnh. Chọn đối tượng rồi chọn hiệu ứng ở tab Hoạt ảnh.</p>
      )}
      {sel && (
        <div className="ps-anim-edit" role="group" aria-label="Tùy chọn hiệu ứng">
          {!sel.preset && <p className="ps-muted">Hiệu ứng này chưa sửa được trong Taki — được giữ nguyên khi lưu và phát khi trình chiếu (có thể đổi thứ tự, kích hoạt hoặc xóa).</p>}
          <label>Kiểu
            <select aria-label="Kiểu hiệu ứng" value={sel.cls} disabled={ro} onChange={(e) => a.updateAnim(sel.id, { cls: e.target.value as AnimClass })}>
              {(Object.keys(ANIM_CLASS_LABEL) as AnimClass[]).map((k) => <option key={k} value={k}>{ANIM_CLASS_LABEL[k]}</option>)}
            </select>
          </label>
          <label>Hiệu ứng
            <select aria-label="Mẫu hiệu ứng" value={sel.preset ?? ""} disabled={ro} onChange={(e) => a.updateAnim(sel.id, { preset: e.target.value as AnimPreset })}>
              {!sel.preset && <option value="">{sel.label}</option>}
              {presetsFor(sel.cls).map((p) => <option key={p} value={p}>{ANIM_PRESET_LABEL[p]}</option>)}
            </select>
          </label>
          {presetHasDir(sel.preset) && (
            <label>Hướng
              <select aria-label="Hướng hiệu ứng" value={sel.dir ?? "b"} disabled={ro} onChange={(e) => a.updateAnim(sel.id, { dir: e.target.value as AnimDir })}>
                {(Object.keys(ANIM_DIR_LABEL) as AnimDir[]).map((k) => <option key={k} value={k}>{ANIM_DIR_LABEL[k]}</option>)}
              </select>
            </label>
          )}
          <label>Bắt đầu
            <select aria-label="Bắt đầu hiệu ứng" value={startValue} disabled={readOnly} onChange={(e) => {
              const v = e.target.value;
              if (v === "shape") {
                const first = Object.keys(names).find((k) => k !== sel.target) ?? sel.target;
                a.updateAnim(sel.id, { trigger: "click", onShape: sel.onShape ?? first });
              } else a.updateAnim(sel.id, { trigger: v as AnimTrigger, onShape: null });
            }}>
              {(Object.keys(ANIM_TRIGGER_LABEL) as AnimTrigger[]).map((k) => <option key={k} value={k}>{ANIM_TRIGGER_LABEL[k]}</option>)}
              <option value="shape">Khi bấm vào hình…</option>
            </select>
          </label>
          {sel.onShape && (
            <label>Hình kích hoạt
              <select aria-label="Hình kích hoạt" value={sel.onShape} disabled={readOnly} onChange={(e) => a.updateAnim(sel.id, { onShape: e.target.value })}>
                {Object.entries(names).map(([id, n]) => <option key={id} value={id}>{n}</option>)}
              </select>
            </label>
          )}
          {sel.preset && ((d.paraCounts[sel.target] ?? 0) > 1 || sel.para !== undefined) && (
            <label className="ps-check">
              <input type="checkbox" aria-label="Dựng theo đoạn văn" checked={sel.para !== undefined} disabled={readOnly} onChange={(e) => a.animByParagraph(sel.id, e.target.checked)} /> Theo đoạn văn (mỗi đoạn một lần bấm)
            </label>
          )}
          {((d.paraCounts[sel.target] ?? 0) > 0 || sel.iterate) && (
            <label>Chạy chữ
              <select aria-label="Chạy chữ" value={sel.iterate?.type ?? "p"} disabled={ro} onChange={(e) => {
                const v = e.target.value;
                a.updateAnim(sel.id, { iterate: v === "wd" || v === "lt" ? { type: v, ...(sel.iterate?.ms !== undefined ? { ms: sel.iterate.ms } : { pct: sel.iterate?.pct ?? 0.1 }) } : null });
              }}>
                <option value="p">Theo đoạn</option>
                <option value="wd">Theo từ</option>
                <option value="lt">Theo chữ cái</option>
              </select>
            </label>
          )}
          {sel.iterate && (
            sel.iterate.ms !== undefined ? (
              <label>Trễ giữa các {sel.iterate.type === "lt" ? "chữ" : "từ"} (giây)
                <input type="number" aria-label="Trễ giữa các phần tử (giây)" min={0} max={60} step={0.05} disabled={ro} value={sec(sel.iterate.ms)}
                  onChange={(e) => { const v = Number(e.target.value); if (Number.isFinite(v) && v >= 0) a.updateAnim(sel.id, { iterate: { type: sel.iterate!.type, ms: v * 1000 } }); }} />
              </label>
            ) : (
              <label>Trễ giữa các {sel.iterate.type === "lt" ? "chữ" : "từ"} (% thời lượng)
                <input type="number" aria-label="Trễ giữa các phần tử (%)" min={0} max={100} step={1} disabled={ro} value={Math.round((sel.iterate.pct ?? 0.1) * 1000) / 10}
                  onChange={(e) => { const v = Number(e.target.value); if (Number.isFinite(v) && v >= 0) a.updateAnim(sel.id, { iterate: { type: sel.iterate!.type, pct: Math.min(100, v) / 100 } }); }} />
              </label>
            )
          )}
          <label>Thời lượng (giây)
            <input type="number" aria-label="Thời lượng hiệu ứng (giây)" min={0} max={60} step={0.25} disabled={ro || sel.preset === "appear"} value={sec(sel.duration)}
              onChange={(e) => { const v = Number(e.target.value); if (Number.isFinite(v)) a.updateAnim(sel.id, { duration: v * 1000 }); }} />
          </label>
          <label>Độ trễ (giây)
            <input type="number" aria-label="Độ trễ hiệu ứng (giây)" min={0} max={600} step={0.25} disabled={ro} value={sec(sel.delay)}
              onChange={(e) => { const v = Number(e.target.value); if (Number.isFinite(v)) a.updateAnim(sel.id, { delay: v * 1000 }); }} />
          </label>
        </div>
      )}
      <button type="button" className="ps-small" aria-pressed={d.previewing} disabled={!list.length} onClick={() => a.previewAnims()}>{d.previewing ? "Dừng xem trước" : "▶ Xem trước"}</button>
      <p className="ps-muted ps-anim-hint">Hiệu ứng chạy khi trình chiếu (F5) và trong chế độ người thuyết trình. Bấm chuột / → để chạy bước tiếp theo.</p>
    </aside>
  );
}
