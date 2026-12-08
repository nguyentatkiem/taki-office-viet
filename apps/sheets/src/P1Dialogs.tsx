import { useMemo, useState } from "react";
import { Button, Field, Modal } from "@taki/ui";
import { formatDateVN, parseDate, parseNumber } from "@taki/vn-tools";
import { iconSvg } from "./cfIcons";
import {
  CF_LABEL,
  DEFAULT_BAR,
  ICON_SETS,
  ICON_SET_LABEL,
  defaultIconCfvo,
  type CfDataBar,
  type CfIconSet,
  type CfValue,
  DV_LABEL,
  TABLE_STYLES,
  cfRefLabel,
  colName,
  describeRule,
  formatValue,
  key,
  listNames,
  parseRangeA1,
  rangeA1,
  splitText,
  validDefinedName,
  type CfKind,
  type CfRule,
  type DvRule,
  type ErrorRow,
  type Range,
  type SheetModel,
  type TextToColumnsOptions,
  type WorkbookModel,
} from "@taki/xlsx-gateway";

const FILL_PRESETS: { label: string; fill: string; color: string }[] = [
  { label: "Đỏ nhạt, chữ đỏ đậm", fill: "#FFC7CE", color: "#9C0006" },
  { label: "Vàng, chữ vàng đậm", fill: "#FFEB9C", color: "#9C5700" },
  { label: "Xanh lá, chữ xanh đậm", fill: "#C6EFCE", color: "#006100" },
  { label: "Xanh dương nhạt", fill: "#DDEBF7", color: "#1F4E79" },
  { label: "Chỉ chữ đỏ", fill: "", color: "#C00000" },
];

/* ---------- Định dạng có điều kiện ---------- */

/** Số trong hộp thoại định dạng có điều kiện: kiểu Việt (1.234,5) trước, kiểu Anh (1234.5) sau; null nếu không phải số. */
export function cfNumber(s: string): number | null {
  if (!s.trim()) return null;
  const v = parseNumber(s, "vi");
  if (v.ok) return v.value;
  const e = parseNumber(s, "en");
  return e.ok ? e.value : null;
}

export function CondFormatDialog({ sheet, range, onClose, onApply }: { sheet: SheetModel; range: Range; onClose(): void; onApply(rules: CfRule[]): void }) {
  const [rules, setRules] = useState<CfRule[]>(() => (sheet.condFormats ?? []).map((r) => ({ ...r })));
  const [kind, setKind] = useState<CfKind>("gt");
  const [ref, setRef] = useState(rangeA1(range));
  const [v1, setV1] = useState("");
  const [v2, setV2] = useState("");
  const [preset, setPreset] = useState(0);
  const [percent, setPercent] = useState(false);
  const [bar, setBar] = useState<CfDataBar>({ ...DEFAULT_BAR });
  const [icons, setIcons] = useState<CfIconSet>({ set: "3TrafficLights1", cfvo: defaultIconCfvo(3) });
  /** Đang sửa quy tắc thứ i (null = thêm mới). */
  const [editing, setEditing] = useState<number | null>(null);
  const needs2 = kind === "between";
  const needs1 = ["gt", "lt", "ge", "le", "eq", "ne", "between", "top", "bottom", "text"].includes(kind);
  const refOk = ref.split(/\s+/).every((p) => !!parseRangeA1(p.replace(/\$/g, "")));
  const num = (s: string) => cfNumber(s) ?? s;
  const canAdd = refOk && (!needs1 || v1.trim() !== "") && (!needs2 || v2.trim() !== "");
  const visual = kind === "dataBar" || kind === "iconSet" || kind.startsWith("scale");
  // Bản nháp đang soạn (chưa bấm "Thêm quy tắc"): "Áp dụng" cũng lấy nó nếu người dùng đã chỉnh và đủ điều kiện,
  // như Excel — trước đây bản nháp bị bỏ im lặng và không có quy tắc nào được áp dụng.
  const draftKey = JSON.stringify([kind, ref, v1, v2, preset, percent, bar, icons]);
  const [savedDraft, setSavedDraft] = useState(draftKey);
  // Chỉ với quy tắc mới; đang sửa quy tắc có sẵn thì phải bấm "Cập nhật quy tắc" (tránh dựng lại làm đổi màu tô).
  const draftPending = editing === null && canAdd && draftKey !== savedDraft;
  const buildRules = (): CfRule[] => {
    const p = FILL_PRESETS[preset];
    const values = kind === "top" || kind === "bottom" ? [Math.max(1, Math.round(cfNumber(v1) ?? 10))] : kind === "text" ? [v1] : needs2 ? [num(v1), num(v2)] : needs1 ? [num(v1)] : [];
    const prev = editing !== null ? rules[editing] : undefined;
    const rule: CfRule =
      kind === "dataBar"
        ? { ref, kind, values: [], bar: { ...bar }, ...(prev?.kind === "dataBar" && prev.raw ? { raw: prev.raw } : {}) }
        : kind === "iconSet"
          ? { ref, kind, values: [], icons: { ...icons, cfvo: icons.cfvo.map((c) => ({ ...c })) } }
          : {
              ref,
              kind,
              values,
              percent: percent || undefined,
              // Sửa thang màu: giữ màu và mốc gốc (hộp thoại chưa có ô sửa riêng cho chúng).
              ...(kind.startsWith("scale") ? (prev?.kind === kind ? { ...(prev.colors ? { colors: [...prev.colors] } : {}), ...(prev.scaleCfvo ? { scaleCfvo: prev.scaleCfvo.map((c) => ({ ...c })) } : {}) } : {}) : { fill: p.fill || undefined, color: p.color || undefined }),
            };
    // Giữ ưu tiên gốc và "dừng nếu đúng" của quy tắc đang sửa.
    if (prev?.priority !== undefined) rule.priority = prev.priority;
    if (prev?.stopIfTrue) rule.stopIfTrue = true;
    return editing !== null ? rules.map((r, i) => (i === editing ? rule : r)) : [...rules, rule];
  };
  const add = () => {
    setRules(buildRules());
    setEditing(null);
    setV1("");
    setV2("");
    setSavedDraft(JSON.stringify([kind, ref, "", "", preset, percent, bar, icons]));
  };
  const startEdit = (i: number) => {
    const r = rules[i];
    setEditing(i);
    setKind(r.kind);
    setRef(r.ref);
    if (r.kind === "dataBar") setBar({ ...DEFAULT_BAR, ...r.bar });
    else if (r.kind === "iconSet" && r.icons) setIcons({ ...r.icons, cfvo: r.icons.cfvo.length === (ICON_SETS[r.icons.set]?.length ?? 3) ? r.icons.cfvo.map((c) => ({ ...c })) : defaultIconCfvo(ICON_SETS[r.icons.set]?.length ?? 3) });
    else {
      setV1(r.values[0] !== undefined ? String(r.values[0]) : "");
      setV2(r.values[1] !== undefined ? String(r.values[1]) : "");
      setPercent(!!r.percent);
    }
  };
  const iconCount = ICON_SETS[icons.set]?.length ?? 3;
  return (
    <Modal
      title="Định dạng có điều kiện"
      wide
      onClose={onClose}
      footer={
        <>
          <Button onClick={onClose}>Hủy</Button>
          <Button variant="primary" onClick={() => onApply(draftPending ? buildRules() : rules)} title={draftPending ? "Áp dụng cả quy tắc đang soạn (chưa bấm “Thêm quy tắc”)" : undefined}>
            Áp dụng
          </Button>
        </>
      }
    >
      <div className="xs-formrow">
        <Field label="Áp dụng cho vùng">
          <input className="tk-input" value={ref} onChange={(e) => setRef(e.target.value)} aria-invalid={!refOk} />
        </Field>
        <Field label="Quy tắc">
          <select className="tk-select" aria-label="Quy tắc" value={kind} onChange={(e) => setKind(e.target.value as CfKind)}>
            {(Object.keys(CF_LABEL) as CfKind[]).filter((k) => k !== "raw").map((k) => (
              <option key={k} value={k}>{CF_LABEL[k]}</option>
            ))}
          </select>
        </Field>
        {needs1 && (
          <Field label={kind === "top" || kind === "bottom" ? "N" : kind === "text" ? "Chứa chuỗi" : needs2 ? "Từ" : "Giá trị"}>
            <input className="tk-input" value={v1} onChange={(e) => setV1(e.target.value)} />
          </Field>
        )}
        {needs2 && (
          <Field label="Đến">
            <input className="tk-input" value={v2} onChange={(e) => setV2(e.target.value)} />
          </Field>
        )}
        {(kind === "top" || kind === "bottom") && (
          <label className="xs-check"><input type="checkbox" checked={percent} onChange={(e) => setPercent(e.target.checked)} /> Theo %</label>
        )}
        {kind === "dataBar" && <DataBarFields bar={bar} onChange={setBar} />}
        {kind === "iconSet" && <IconSetFields icons={icons} count={iconCount} onChange={setIcons} />}
        {!visual && (
          <Field label="Định dạng">
            <select className="tk-select" value={preset} onChange={(e) => setPreset(Number(e.target.value))}>
              {FILL_PRESETS.map((p, i) => (
                <option key={p.label} value={i}>{p.label}</option>
              ))}
            </select>
          </Field>
        )}
        <Button variant="primary" disabled={!canAdd} onClick={add}>{editing !== null ? "Cập nhật quy tắc" : "Thêm quy tắc"}</Button>
        {editing !== null && <Button onClick={() => setEditing(null)}>Bỏ sửa</Button>}
      </div>
      <h3 className="xs-subhead">Quy tắc của trang tính ({rules.length})</h3>
      {!rules.length && <p className="xs-muted">Chưa có quy tắc nào.</p>}
      <ul className="xs-rulelist">
        {rules.map((r, i) => (
          <li key={i}>
            {r.kind === "iconSet" && r.icons ? (
              <span className="xs-swatchmini xs-iconrow" dangerouslySetInnerHTML={{ __html: (ICON_SETS[r.icons.set] ?? []).map((_, k) => iconSvg(r.icons!.set, k, 13)).join("") }} />
            ) : r.kind === "dataBar" ? (
              <span className="xs-swatchmini" style={{ background: r.bar?.gradient === false ? r.bar.color : `linear-gradient(90deg, ${r.bar?.color ?? "#638EC6"}, #fff)` }} />
            ) : (
            <span className="xs-swatchmini" style={{ background: r.fill ?? (r.colors ? `linear-gradient(90deg, ${(r.colors.length ? r.colors : ["#F8696B", "#FFEB84", "#63BE7B"]).join(",")})` : r.kind.startsWith("scale") ? "linear-gradient(90deg,#F8696B,#FFEB84,#63BE7B)" : "transparent"), color: r.color }}>Aa</span>
            )}
            <span>{cfRefLabel(r)}</span>
            {r.kind === "raw" && <span className="xs-muted"> — giữ nguyên, chưa hiển thị</span>}
            {r.kind !== "raw" && <button type="button" className="tk-btn tk-btn-ghost" onClick={() => startEdit(i)}>Sửa</button>}
            <button type="button" className="tk-btn tk-btn-ghost" onClick={() => { setRules(rules.filter((_, j) => j !== i)); if (editing === i) setEditing(null); }}>Xóa</button>
          </li>
        ))}
      </ul>
    </Modal>
  );
}

const CFVO_LABEL: Record<CfValue["type"], string> = {
  autoMin: "Tự động",
  autoMax: "Tự động",
  min: "Giá trị nhỏ nhất",
  max: "Giá trị lớn nhất",
  num: "Số",
  percent: "Phần trăm",
  percentile: "Phân vị",
  formula: "Công thức",
};
function CfvoField({ label, value, types, onChange }: { label: string; value: CfValue; types: CfValue["type"][]; onChange(v: CfValue): void }) {
  const needsVal = ["num", "percent", "percentile", "formula"].includes(value.type);
  return (
    <Field label={label}>
      <span className="xs-inline">
        <select className="tk-select" aria-label={`${label}: kiểu`} value={value.type} onChange={(e) => onChange({ ...value, type: e.target.value as CfValue["type"], value: ["percent", "percentile"].includes(e.target.value) ? (value.value ?? 50) : value.value })}>
          {types.map((t) => (
            <option key={t} value={t}>{CFVO_LABEL[t]}</option>
          ))}
        </select>
        {needsVal && (
          <input
            className="tk-input xs-num"
            aria-label={`${label}: giá trị`}
            value={value.value ?? ""}
            onChange={(e) => {
              const t = e.target.value;
              const n = cfNumber(t);
              onChange({ ...value, value: value.type === "formula" || n === null ? t : n });
            }}
          />
        )}
      </span>
    </Field>
  );
}

function DataBarFields({ bar, onChange }: { bar: CfDataBar; onChange(b: CfDataBar): void }) {
  const set = (p: Partial<CfDataBar>) => onChange({ ...bar, ...p });
  return (
    <>
      <Field label="Màu thanh">
        <input type="color" className="tk-input" aria-label="Màu thanh" value={bar.color} onChange={(e) => set({ color: e.target.value.toUpperCase() })} />
      </Field>
      <Field label="Kiểu tô">
        <select className="tk-select" aria-label="Kiểu tô" value={bar.gradient ? "g" : "s"} onChange={(e) => set({ gradient: e.target.value === "g" })}>
          <option value="g">Chuyển màu</option>
          <option value="s">Màu đặc</option>
        </select>
      </Field>
      <label className="xs-check"><input type="checkbox" checked={!!bar.border} onChange={(e) => set({ border: e.target.checked || undefined })} /> Viền</label>
      <label className="xs-check"><input type="checkbox" checked={!!bar.negColor} onChange={(e) => set({ negColor: e.target.checked ? "#FF0000" : undefined })} /> Màu riêng cho số âm</label>
      {bar.negColor && (
        <Field label="Màu số âm">
          <input type="color" className="tk-input" aria-label="Màu số âm" value={bar.negColor} onChange={(e) => set({ negColor: e.target.value.toUpperCase() })} />
        </Field>
      )}
      <Field label="Trục (số âm)">
        <select className="tk-select" aria-label="Trục" value={bar.axis} onChange={(e) => set({ axis: e.target.value as CfDataBar["axis"] })}>
          <option value="auto">Tự động</option>
          <option value="middle">Giữa ô</option>
          <option value="none">Không có trục</option>
        </select>
      </Field>
      <CfvoField label="Nhỏ nhất" value={bar.min} types={["autoMin", "min", "num", "percent", "percentile", "formula"]} onChange={(min) => set({ min })} />
      <CfvoField label="Lớn nhất" value={bar.max} types={["autoMax", "max", "num", "percent", "percentile", "formula"]} onChange={(max) => set({ max })} />
      <label className="xs-check"><input type="checkbox" checked={!!bar.hideValue} onChange={(e) => set({ hideValue: e.target.checked || undefined })} /> Chỉ hiện thanh</label>
    </>
  );
}

function IconSetFields({ icons, count, onChange }: { icons: CfIconSet; count: number; onChange(i: CfIconSet): void }) {
  // Mốc từ cao xuống thấp (mốc 0 là cận dưới, không hiện); "Đảo thứ tự" chỉ đổi biểu tượng.
  const order = Array.from({ length: count }, (_, i) => count - 1 - i);
  return (
    <>
      <Field label="Bộ biểu tượng">
        <select
          className="tk-select"
          aria-label="Bộ biểu tượng"
          value={icons.set}
          onChange={(e) => {
            const n = ICON_SETS[e.target.value]?.length ?? 3;
            onChange({ ...icons, set: e.target.value, cfvo: n === icons.cfvo.length ? icons.cfvo : defaultIconCfvo(n) });
          }}
        >
          {Object.keys(ICON_SET_LABEL).map((k) => (
            <option key={k} value={k}>{ICON_SET_LABEL[k]}</option>
          ))}
        </select>
      </Field>
      <span className="xs-iconrow" aria-label="Xem trước bộ biểu tượng" dangerouslySetInnerHTML={{ __html: (ICON_SETS[icons.set] ?? []).map((_, k) => iconSvg(icons.set, k, 16)).join("") }} />
      <label className="xs-check"><input type="checkbox" checked={!!icons.reverse} onChange={(e) => onChange({ ...icons, reverse: e.target.checked || undefined })} /> Đảo thứ tự</label>
      <label className="xs-check"><input type="checkbox" checked={!!icons.hideValue} onChange={(e) => onChange({ ...icons, hideValue: e.target.checked || undefined })} /> Chỉ hiện biểu tượng</label>
      <div className="xs-iconrules">
        {order.slice(0, count - 1).map((idx) => {
          const cv = icons.cfvo[idx];
          if (!cv) return null;
          return (
            <div key={idx} className="xs-inline">
              <span dangerouslySetInnerHTML={{ __html: iconSvg(icons.set, icons.reverse ? count - 1 - idx : idx, 16) }} />
              <select className="tk-select" aria-label={`Biểu tượng ${idx + 1}: so sánh`} value={cv.gte === false ? ">" : ">="} onChange={(e) => onChange({ ...icons, cfvo: icons.cfvo.map((c, j) => (j === idx ? { ...c, gte: e.target.value === ">" ? false : undefined } : c)) })}>
                <option value=">=">≥</option>
                <option value=">">&gt;</option>
              </select>
              <CfvoField label={`Mốc ${idx + 1}`} value={cv} types={["percent", "num", "percentile", "formula"]} onChange={(v) => onChange({ ...icons, cfvo: icons.cfvo.map((c, j) => (j === idx ? v : c)) })} />
            </div>
          );
        })}
        <div className="xs-inline xs-muted">
          <span dangerouslySetInnerHTML={{ __html: iconSvg(icons.set, icons.reverse ? count - 1 : 0, 16) }} /> các giá trị còn lại
        </div>
      </div>
    </>
  );
}

/* ---------- Xác thực dữ liệu ---------- */

export function ValidationDialog({ range, current, onClose, onApply }: { range: Range; current: DvRule | null; onClose(): void; onApply(rule: DvRule | null, ref: string): void }) {
  const [ref, setRef] = useState(current?.ref ?? rangeA1(range));
  const [type, setType] = useState<DvRule["type"]>(current?.type && current.type !== "custom" ? current.type : "list");
  const [op, setOp] = useState<NonNullable<DvRule["operator"]>>(current?.operator ?? "between");
  // Ngày trong quy tắc gốc là Date → hiện dd/mm/yyyy (String(Date) không đọc lại được).
  const show = (v: unknown) => (v instanceof Date ? formatDateVN(v) : String(v ?? ""));
  const [a, setA] = useState(current ? show(current.formulae[0]).replace(/^"|"$/g, "") : "");
  const [b, setB] = useState(current ? show(current.formulae[1]) : "");
  const [error, setError] = useState(current?.error ?? "");
  const [blank, setBlank] = useState(current?.allowBlank ?? true);
  const two = op === "between" || op === "notBetween";
  const refOk = ref.split(/\s+/).every((p) => !!parseRangeA1(p.replace(/\$/g, "")));
  const parseVal = (s: string): string | number | Date => {
    if (type === "date") {
      const d = parseDate(s, "dmy");
      if (d.ok) return d.value;
    }
    // Số kiểu Việt (1.234,5) trước; kiểu Anh (1234.5) khi kiểu Việt không đọc được.
    const n = parseNumber(s, "vi");
    if (n.ok) return n.value;
    const e = parseNumber(s, "en");
    return e.ok ? e.value : s.trim();
  };
  const listFormula = () => {
    const t = a.trim();
    if (/^=?('?[^!]+'?!)?\$?[A-Z]+\$?\d+:\$?[A-Z]+\$?\d+$/i.test(t)) return t.replace(/^=/, "");
    return `"${t.split(/[,;]/).map((x) => x.trim()).filter(Boolean).join(",")}"`;
  };
  const ok = refOk && a.trim() !== "" && (type === "list" || !two || b.trim() !== "");
  const apply = () => {
    const rule: DvRule = {
      ref,
      type,
      operator: type === "list" ? undefined : op,
      formulae: type === "list" ? [listFormula()] : two ? [parseVal(a), parseVal(b)] : [parseVal(a)],
      allowBlank: blank,
      showErrorMessage: true,
      error: error.trim() || undefined,
    };
    onApply(rule, ref);
  };
  return (
    <Modal
      title="Xác thực dữ liệu"
      onClose={onClose}
      footer={
        <>
          {current && <Button variant="danger" onClick={() => onApply(null, current.ref)}>Xóa quy tắc</Button>}
          <Button onClick={onClose}>Hủy</Button>
          <Button variant="primary" disabled={!ok} onClick={apply}>Áp dụng</Button>
        </>
      }
    >
      {current?.type === "custom" && <p className="xs-muted">Ô đang có quy tắc công thức ({describeRule(current)}). Lưu quy tắc mới sẽ thay thế.</p>}
      <Field label="Vùng áp dụng">
        <input className="tk-input" value={ref} onChange={(e) => setRef(e.target.value)} aria-invalid={!refOk} />
      </Field>
      <Field label="Cho phép">
        <select className="tk-select" value={type} onChange={(e) => setType(e.target.value as DvRule["type"])}>
          {(["list", "whole", "decimal", "date", "textLength"] as const).map((t) => (
            <option key={t} value={t}>{DV_LABEL[t]}</option>
          ))}
        </select>
      </Field>
      {type === "list" ? (
        <Field label="Nguồn" hint="Các lựa chọn cách nhau bằng dấu phẩy (Có, Không) hoặc vùng ô như $F$2:$F$10">
          <input className="tk-input" value={a} onChange={(e) => setA(e.target.value)} />
        </Field>
      ) : (
        <>
          <Field label="Điều kiện">
            <select className="tk-select" value={op} onChange={(e) => setOp(e.target.value as NonNullable<DvRule["operator"]>)}>
              <option value="between">trong khoảng</option>
              <option value="notBetween">ngoài khoảng</option>
              <option value="equal">bằng</option>
              <option value="notEqual">khác</option>
              <option value="greaterThan">lớn hơn</option>
              <option value="lessThan">nhỏ hơn</option>
              <option value="greaterThanOrEqual">lớn hơn hoặc bằng</option>
              <option value="lessThanOrEqual">nhỏ hơn hoặc bằng</option>
            </select>
          </Field>
          <div className="xs-formrow">
            <Field label={two ? "Tối thiểu" : "Giá trị"} hint={type === "date" ? "dd/mm/yyyy" : undefined}>
              <input className="tk-input" value={a} onChange={(e) => setA(e.target.value)} />
            </Field>
            {two && (
              <Field label="Tối đa">
                <input className="tk-input" value={b} onChange={(e) => setB(e.target.value)} />
              </Field>
            )}
          </div>
        </>
      )}
      <label className="xs-check"><input type="checkbox" checked={blank} onChange={(e) => setBlank(e.target.checked)} /> Cho phép để trống</label>
      <Field label="Thông báo khi nhập sai (tùy chọn)">
        <input className="tk-input" value={error} onChange={(e) => setError(e.target.value)} placeholder="Ví dụ: Chọn tỉnh trong danh sách" />
      </Field>
      <p className="xs-muted">Dữ liệu đã có trong vùng không bị thay đổi; quy tắc áp dụng khi nhập mới.</p>
    </Modal>
  );
}

/* ---------- Văn bản thành cột ---------- */

export function TextToColumnsDialog({ sheet, col, rows, onClose, onRun }: { sheet: SheetModel; col: number; rows: [number, number]; onClose(): void; onRun(o: TextToColumnsOptions): void }) {
  const [mode, setMode] = useState<"delimiter" | "fixed">("delimiter");
  const [delim, setDelim] = useState(",");
  const [custom, setCustom] = useState("");
  const [widths, setWidths] = useState("10, 20");
  const [merge, setMerge] = useState(false);
  const [parse, setParse] = useState(true);
  const o: TextToColumnsOptions = { mode, delimiter: delim === "custom" ? custom || "," : delim, widths: widths.split(/[,; ]+/).map(Number).filter((n) => n > 0), mergeDelimiters: merge, parseNumbers: parse };
  const sample = useMemo(() => {
    const out: string[][] = [];
    for (let r = rows[0]; r <= rows[1] && out.length < 8; r++) {
      const v = sheet.cells.get(key(r, col))?.v;
      if (typeof v === "string") out.push(splitText(v, o));
    }
    return out;
  }, [mode, delim, custom, widths, merge]); // eslint-disable-line react-hooks/exhaustive-deps
  const cols = Math.max(1, ...sample.map((r) => r.length));
  return (
    <Modal
      title={`Văn bản thành cột — cột ${colName(col)}, hàng ${rows[0] + 1}–${rows[1] + 1}`}
      wide
      onClose={onClose}
      footer={
        <>
          <Button onClick={onClose}>Hủy</Button>
          <Button variant="primary" disabled={!sample.length} onClick={() => onRun(o)}>Tách</Button>
        </>
      }
    >
      <div className="xs-formrow">
        <Field label="Kiểu tách">
          <select className="tk-select" value={mode} onChange={(e) => setMode(e.target.value as "delimiter" | "fixed")}>
            <option value="delimiter">Theo dấu phân cách</option>
            <option value="fixed">Độ rộng cố định</option>
          </select>
        </Field>
        {mode === "delimiter" ? (
          <>
            <Field label="Dấu phân cách">
              <select className="tk-select" value={delim} onChange={(e) => setDelim(e.target.value)}>
                <option value=",">Dấu phẩy ( , )</option>
                <option value=";">Chấm phẩy ( ; )</option>
                <option value={"\t"}>Tab</option>
                <option value=" ">Khoảng trắng</option>
                <option value="|">Gạch đứng ( | )</option>
                <option value="-">Gạch ngang ( - )</option>
                <option value="custom">Khác…</option>
              </select>
            </Field>
            {delim === "custom" && (
              <Field label="Ký tự">
                <input className="tk-input tk-input-sm" value={custom} onChange={(e) => setCustom(e.target.value)} />
              </Field>
            )}
            <label className="xs-check"><input type="checkbox" checked={merge} onChange={(e) => setMerge(e.target.checked)} /> Gộp dấu liền nhau</label>
          </>
        ) : (
          <Field label="Vị trí cắt (ký tự)" hint="Ví dụ: 5, 12">
            <input className="tk-input" value={widths} onChange={(e) => setWidths(e.target.value)} />
          </Field>
        )}
        <label className="xs-check"><input type="checkbox" checked={parse} onChange={(e) => setParse(e.target.checked)} /> Nhận dạng số/ngày kiểu Việt Nam (mã có số 0 đầu giữ nguyên)</label>
      </div>
      <h3 className="xs-subhead">Xem trước</h3>
      <div className="xs-tablewrap">
        <table className="xs-ptable">
          <thead>
            <tr>{Array.from({ length: cols }, (_, i) => <th key={i}>{colName(col + i)}</th>)}</tr>
          </thead>
          <tbody>
            {sample.map((r, i) => (
              <tr key={i}>{Array.from({ length: cols }, (_, j) => <td key={j}>{r[j] ?? ""}</td>)}</tr>
            ))}
          </tbody>
        </table>
      </div>
      <p className="xs-muted">Kết quả ghi vào cột {colName(col)} và các cột bên phải. Nếu các cột đó đang có dữ liệu, ứng dụng sẽ hỏi trước khi ghi đè. Có thể hoàn tác.</p>
    </Modal>
  );
}

/* ---------- Loại bỏ trùng ---------- */

export function RemoveDupsDialog({ sheet, range, onClose, onRun }: { sheet: SheetModel; range: Range; onClose(): void; onRun(cols: number[], header: boolean, toNewSheet: boolean): void }) {
  const first = sheet.cells.get(key(range.r1, range.c1));
  const [header, setHeader] = useState(!!first && first.t === "s");
  const allCols = Array.from({ length: range.c2 - range.c1 + 1 }, (_, i) => range.c1 + i);
  const [cols, setCols] = useState<number[]>(allCols);
  const [toNew, setToNew] = useState(false);
  return (
    <Modal
      title="Loại bỏ trùng"
      onClose={onClose}
      footer={
        <>
          <Button onClick={onClose}>Hủy</Button>
          <Button variant="primary" disabled={!cols.length} onClick={() => onRun(cols, header, toNew)}>Loại bỏ trùng</Button>
        </>
      }
    >
      <p>Vùng: <strong>{rangeA1(range)}</strong>. Giữ dòng xuất hiện đầu tiên; so trùng không phân biệt hoa/thường và chuẩn hóa dấu tiếng Việt.</p>
      <label className="xs-check"><input type="checkbox" checked={header} onChange={(e) => setHeader(e.target.checked)} /> Dữ liệu có hàng tiêu đề</label>
      <Field label="So trùng theo cột">
        <div className="xs-checklist">
          {allCols.map((c) => (
            <label key={c} className="xs-check">
              <input type="checkbox" checked={cols.includes(c)} onChange={(e) => setCols(e.target.checked ? [...cols, c].sort((a, b) => a - b) : cols.filter((x) => x !== c))} />
              {colName(c)}{header ? ` — ${formatValue(sheet.cells.get(key(range.r1, c)))}` : ""}
            </label>
          ))}
        </div>
      </Field>
      <label className="xs-check"><input type="checkbox" checked={toNew} onChange={(e) => setToNew(e.target.checked)} /> Lưu kết quả sang trang tính mới (giữ nguyên dữ liệu gốc)</label>
    </Modal>
  );
}

/* ---------- Ghép cột ---------- */

export function JoinColumnsDialog({ sheet, range, onClose, onRun }: { sheet: SheetModel; range: Range; onClose(): void; onRun(cols: number[], sep: string, target: number, header: boolean): void }) {
  const allCols = Array.from({ length: range.c2 - range.c1 + 1 }, (_, i) => range.c1 + i);
  const [cols, setCols] = useState<number[]>(allCols);
  const [sep, setSep] = useState(" ");
  const [header, setHeader] = useState(sheet.cells.get(key(range.r1, range.c1))?.t === "s");
  const [target, setTarget] = useState(range.c2 + 1);
  return (
    <Modal
      title="Ghép cột thành khóa"
      onClose={onClose}
      footer={
        <>
          <Button onClick={onClose}>Hủy</Button>
          <Button variant="primary" disabled={cols.length < 2} onClick={() => onRun(cols, sep, target, header)}>Ghép</Button>
        </>
      }
    >
      <Field label="Cột cần ghép (theo thứ tự)">
        <div className="xs-checklist">
          {allCols.map((c) => (
            <label key={c} className="xs-check">
              <input type="checkbox" checked={cols.includes(c)} onChange={(e) => setCols(e.target.checked ? [...cols, c].sort((a, b) => a - b) : cols.filter((x) => x !== c))} />
              {colName(c)}
            </label>
          ))}
        </div>
      </Field>
      <div className="xs-formrow">
        <Field label="Ký tự nối">
          <input className="tk-input tk-input-sm" value={sep} onChange={(e) => setSep(e.target.value)} />
        </Field>
        <Field label="Ghi vào cột">
          <select className="tk-select" value={target} onChange={(e) => setTarget(Number(e.target.value))}>
            {Array.from({ length: 10 }, (_, i) => range.c2 + 1 + i).map((c) => (
              <option key={c} value={c}>{colName(c)}</option>
            ))}
          </select>
        </Field>
      </div>
      <label className="xs-check"><input type="checkbox" checked={header} onChange={(e) => setHeader(e.target.checked)} /> Hàng đầu là tiêu đề</label>
    </Modal>
  );
}

/* ---------- Quản lý tên ---------- */

export function NamesDialog({ model, defaultRef, onClose, onSave, onDelete, onGoto }: { model: WorkbookModel; defaultRef: string; onClose(): void; onSave(name: string, ref: string, old?: string): string | null; onDelete(name: string): void; onGoto(ref: string): void }) {
  const names = listNames(model);
  const [edit, setEdit] = useState<{ name: string; ref: string; old?: string } | null>(null);
  const [err, setErr] = useState<string | null>(null);
  return (
    <Modal title="Quản lý tên" wide onClose={onClose} footer={<Button onClick={onClose}>Đóng</Button>}>
      <div className="xs-formrow">
        <Button variant="primary" onClick={() => { setEdit({ name: "", ref: defaultRef }); setErr(null); }}>Tên mới…</Button>
      </div>
      {!names.length && <p className="xs-muted">Workbook chưa có tên định nghĩa.</p>}
      <table className="xs-ptable xs-names">
        <thead>
          <tr><th>Tên</th><th>Tham chiếu</th><th /></tr>
        </thead>
        <tbody>
          {names.map((n) => (
            <tr key={n.name}>
              <td><strong>{n.name}</strong></td>
              <td className="xs-mono">{n.ref}</td>
              <td className="xs-rowactions">
                <button type="button" className="tk-btn tk-btn-ghost" onClick={() => onGoto(n.ref)}>Đi tới</button>
                <button type="button" className="tk-btn tk-btn-ghost" onClick={() => { setEdit({ name: n.name, ref: n.ref, old: n.name }); setErr(null); }}>Sửa</button>
                <button type="button" className="tk-btn tk-btn-ghost xs-danger" onClick={() => onDelete(n.name)}>Xóa</button>
              </td>
            </tr>
          ))}
        </tbody>
      </table>
      {edit && (
        <div className="xs-editbox">
          <div className="xs-formrow">
            <Field label="Tên">
              <input className="tk-input" value={edit.name} autoFocus onChange={(e) => setEdit({ ...edit, name: e.target.value })} aria-invalid={!!validDefinedName(edit.name)} />
            </Field>
            <Field label="Tham chiếu" hint="Ví dụ: 'Doanh thu'!$B$2:$B$100">
              <input className="tk-input xs-mono" value={edit.ref} onChange={(e) => setEdit({ ...edit, ref: e.target.value })} />
            </Field>
            <Button
              variant="primary"
              onClick={() => {
                const e = onSave(edit.name, edit.ref, edit.old);
                setErr(e);
                if (!e) setEdit(null);
              }}
            >
              Lưu tên
            </Button>
            <Button onClick={() => setEdit(null)}>Hủy</Button>
          </div>
          {err && <p className="xs-error">{err}</p>}
        </div>
      )}
    </Modal>
  );
}

/* ---------- Truy vết công thức & liên kết ngoài ---------- */

export function TraceDialog({ cellLabel, precedents, dependents, errors, external, links, onClose, onGoto }: {
  cellLabel: string;
  precedents: { label: string; sheet: string; range: Range }[];
  dependents: { label: string; sheet: string; r: number; c: number }[];
  errors: { sheet: string; r: number; c: number; error: string; formula?: string }[];
  external: { sheet: string; cell: string; formula: string }[];
  links: string[];
  onClose(): void;
  onGoto(sheet: string, range: Range): void;
}) {
  return (
    <Modal title={`Truy vết công thức — ${cellLabel}`} wide onClose={onClose} footer={<Button onClick={onClose}>Đóng</Button>}>
      <div className="xs-trace">
        <section>
          <h3 className="xs-subhead">Ô nguồn (ô này phụ thuộc vào)</h3>
          {!precedents.length && <p className="xs-muted">Ô hiện hành không có công thức hoặc không tham chiếu ô nào.</p>}
          <ul className="xs-linklist">
            {precedents.map((p, i) => (
              <li key={i}><button type="button" className="xs-link" onClick={() => onGoto(p.sheet, p.range)}>{p.label}</button></li>
            ))}
          </ul>
        </section>
        <section>
          <h3 className="xs-subhead">Ô phụ thuộc (công thức dùng ô này)</h3>
          {!dependents.length && <p className="xs-muted">Không có công thức nào tham chiếu ô này.</p>}
          <ul className="xs-linklist">
            {dependents.slice(0, 200).map((d, i) => (
              <li key={i}><button type="button" className="xs-link" onClick={() => onGoto(d.sheet, { r1: d.r, c1: d.c, r2: d.r, c2: d.c })}>{d.label}</button></li>
            ))}
          </ul>
        </section>
        <section>
          <h3 className="xs-subhead">Ô đang lỗi trong workbook ({errors.length})</h3>
          {!errors.length && <p className="xs-muted">Không có ô lỗi.</p>}
          <ul className="xs-linklist">
            {errors.slice(0, 200).map((e, i) => (
              <li key={i}>
                <button type="button" className="xs-link" onClick={() => onGoto(e.sheet, { r1: e.r, c1: e.c, r2: e.r, c2: e.c })}>{e.sheet}!{colName(e.c)}{e.r + 1}</button>
                <span className="xs-error"> {e.error}</span>
                {e.formula && <span className="xs-mono xs-muted"> ={e.formula}</span>}
              </li>
            ))}
          </ul>
        </section>
        <section>
          <h3 className="xs-subhead">Liên kết ngoài</h3>
          {!links.length && !external.length && <p className="xs-muted">Workbook không liên kết tới tệp khác.</p>}
          {links.map((l) => <div key={l} className="xs-mono">{l}</div>)}
          {external.slice(0, 50).map((x, i) => (
            <div key={i} className="xs-mono">{x.sheet}!{x.cell}: ={x.formula}</div>
          ))}
          {(links.length > 0 || external.length > 0) && (
            <p className="xs-muted">
              Làm mới liên kết ngoài đang tắt (mặc định an toàn): ứng dụng không tự mở tệp khác. Công thức hiển thị giá trị đã lưu trong tệp, đánh dấu “chưa tính lại”.
              <button type="button" className="tk-btn" disabled title="Tắt mặc định — ứng dụng không đọc tệp ngoài khi chưa được cấp quyền">Làm mới liên kết</button>
            </p>
          )}
        </section>
      </div>
    </Modal>
  );
}

/* ---------- Dòng lỗi ---------- */

export function ErrorRowsDialog({ rows, range, onClose, onGoto, onToSheet }: { rows: ErrorRow[]; range: Range; onClose(): void; onGoto(r: number): void; onToSheet(): void }) {
  return (
    <Modal
      title={`Dòng cần kiểm tra — ${rangeA1(range)}`}
      wide
      onClose={onClose}
      footer={
        <>
          <Button onClick={onClose}>Đóng</Button>
          <Button variant="primary" disabled={!rows.length} onClick={onToSheet}>Chép sang trang tính “Dòng lỗi”</Button>
        </>
      }
    >
      {!rows.length ? (
        <p>Không phát hiện dòng lỗi: không có ô #LỖI và không có văn bản lẫn trong cột số.</p>
      ) : (
        <>
          <p>{rows.length} dòng có ô lỗi hoặc kiểu dữ liệu không khớp với cột.</p>
          <ul className="xs-linklist">
            {rows.slice(0, 300).map((r) => (
              <li key={r.r}>
                <button type="button" className="xs-link" onClick={() => onGoto(r.r)}>Hàng {r.r + 1}</button> — {r.reasons.join("; ")}
              </li>
            ))}
          </ul>
        </>
      )}
    </Modal>
  );
}

/* ---------- Định dạng dưới dạng bảng ---------- */

export function TableStyleDialog({ range, onClose, onRun }: { range: Range; onClose(): void; onRun(style: string): void }) {
  const [style, setStyle] = useState(Object.keys(TABLE_STYLES)[0]);
  return (
    <Modal
      title="Định dạng dưới dạng bảng"
      onClose={onClose}
      footer={
        <>
          <Button onClick={onClose}>Hủy</Button>
          <Button variant="primary" onClick={() => onRun(style)}>Áp dụng</Button>
        </>
      }
    >
      <p>Vùng: <strong>{rangeA1(range)}</strong> (hàng đầu là tiêu đề). Áp kiểu tiêu đề, dòng xen kẽ, viền và bật bộ lọc.</p>
      <div className="xs-tablestyles" role="radiogroup" aria-label="Kiểu bảng">
        {Object.entries(TABLE_STYLES).map(([name, st]) => (
          <button key={name} type="button" role="radio" aria-checked={style === name} className={`xs-tstyle${style === name ? " is-active" : ""}`} onClick={() => setStyle(name)}>
            <span style={{ background: st.head }} />
            <span style={{ background: st.band }} />
            <span />
            <span style={{ background: st.band }} />
            <em>{name}</em>
          </button>
        ))}
      </div>
    </Modal>
  );
}
