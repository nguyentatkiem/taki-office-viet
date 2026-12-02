import { useEffect, useMemo, useState, type DragEvent } from "react";
import { Banner, Button, Field, Modal } from "@taki/ui";
import {
  PIVOT_AGG_LABEL,
  PIVOT_ERROR_TEXT,
  PIVOT_GROUP_LABEL,
  PIVOT_SHOWAS_LABEL,
  computePivot,
  parseCalcFormula,
  effectiveFilter,
  fieldIsAllDates,
  fieldItems,
  readPivotSource,
  type PivotAgg,
  type PivotDateGroup,
  type PivotModel,
  type PivotShowAsType,
  type PivotValueField,
  type WorkbookModel,
} from "@taki/xlsx-gateway";

export type PivotPlace = { kind: "new" } | { kind: "existing"; ref: string };
type Zone = "filters" | "cols" | "rows" | "values";
const ZONES: { id: Zone; label: string; hint: string }[] = [
  { id: "filters", label: "Bộ lọc", hint: "Lọc cả bảng theo trường" },
  { id: "cols", label: "Cột", hint: "Mục thành tiêu đề cột" },
  { id: "rows", label: "Hàng", hint: "Mục thành nhãn hàng" },
  { id: "values", label: "Giá trị", hint: "Số được tổng hợp" },
];
const DRAG = "application/x-taki-pivot-field";

/** Một mục trong vùng: chỉ số trường + (với Giá trị) vị trí trong danh sách. */
interface DragData {
  field: number;
  from: Zone | "list";
  index?: number;
}

/**
 * Hộp thoại tạo/sửa PivotTable (XLS-10): danh sách trường, bốn vùng Bộ lọc/Cột/Hàng/Giá trị
 * (kéo thả hoặc chọn vùng bằng bàn phím), tùy chọn tổng, sắp xếp, nhóm ngày, xem trước trực tiếp.
 */
export function PivotDialog({
  model,
  sheetName,
  initial,
  editing,
  defaultPlaceRef,
  onClose,
  onApply,
  onDelete,
}: {
  model: WorkbookModel;
  /** Sheet mặc định khi vùng nguồn không ghi tên sheet. */
  sheetName: string;
  initial: PivotModel;
  editing: boolean;
  defaultPlaceRef: string;
  onClose(): void;
  onApply(p: PivotModel, place: PivotPlace): void;
  onDelete?(): void;
}) {
  const [p, setP] = useState<PivotModel>(initial);
  const [sourceText, setSourceText] = useState(initial.source);
  const [place, setPlace] = useState<"new" | "existing">(editing ? "existing" : "new");
  const [placeRef, setPlaceRef] = useState(defaultPlaceRef);
  const [openFilter, setOpenFilter] = useState<number | null>(null);
  const [over, setOver] = useState<Zone | null>(null);

  const read = useMemo(() => readPivotSource(model, sourceText, sheetName), [model, sourceText, sheetName]);
  const src = read.ok ? read.src : null;
  const headers = src?.headers ?? [];
  const dateField = useMemo(() => headers.map((_, f) => (src ? fieldIsAllDates(src, f) : false)), [src]); // eslint-disable-line react-hooks/exhaustive-deps
  const numericField = useMemo(
    () => headers.map((_, f) => (src ? src.records.filter((r) => r[f].t === "n").length > src.records.filter((r) => r[f].t !== "m").length / 2 : false)),
    [src], // eslint-disable-line react-hooks/exhaustive-deps
  );
  const draftKey = JSON.stringify({ ...p, source: sourceText, anchor: { r: 0, c: 0 }, src: undefined });
  // Xem trước chờ người dùng ngừng thao tác 250 ms (nguồn lớn tính lâu hơn một khung hình).
  const [previewKey, setPreviewKey] = useState(draftKey);
  useEffect(() => {
    const t = setTimeout(() => setPreviewKey(draftKey), 250);
    return () => clearTimeout(t);
  }, [draftKey]);
  const preview = useMemo(() => (src ? computePivot(model, JSON.parse(previewKey) as PivotModel, sheetName) : null), [model, sheetName, previewKey, src]);
  const settled = previewKey === draftKey;

  const used = new Set([...p.rows, ...p.cols, ...p.filters.map((f) => f.field), ...p.values.filter((v) => v.calc === undefined).map((v) => v.field)]);
  const calcs = p.calcFields ?? [];
  const [calcName, setCalcName] = useState("");
  const [calcFormula, setCalcFormula] = useState("");
  const [calcEdit, setCalcEdit] = useState<number | null>(null);
  const calcCheck = calcFormula.trim() ? parseCalcFormula(calcFormula, headers) : null;
  const calcNameTaken = !!calcName.trim() && [...headers, ...calcs.filter((_, i) => i !== calcEdit).map((c) => c.name)].some((h) => h.trim().toLocaleLowerCase("vi") === calcName.trim().toLocaleLowerCase("vi"));
  const saveCalc = () => {
    const c = { name: calcName.trim(), formula: calcFormula.trim().replace(/^=/, "") };
    setP((q) => {
      const list = [...(q.calcFields ?? [])];
      if (calcEdit !== null) {
        list[calcEdit] = c;
        return { ...q, calcFields: list };
      }
      list.push(c);
      // Trường mới vào Giá trị ngay (như Excel).
      return { ...q, calcFields: list, values: [...q.values, { field: 0, calc: list.length - 1, agg: "sum" }] };
    });
    setCalcName("");
    setCalcFormula("");
    setCalcEdit(null);
  };
  const removeCalc = (i: number) =>
    setP((q) => ({
      ...q,
      calcFields: (q.calcFields ?? []).filter((_, j) => j !== i),
      values: q.values.filter((v) => v.calc !== i).map((v) => (v.calc !== undefined && v.calc > i ? { ...v, calc: v.calc - 1 } : v)),
    }));
  const toggleCalc = (i: number) =>
    setP((q) => (q.values.some((v) => v.calc === i) ? { ...q, values: q.values.filter((v) => v.calc !== i) } : { ...q, values: [...q.values, { field: 0, calc: i, agg: "sum" }] }));
  const vfName = (vf: PivotValueField) => (vf.calc !== undefined ? calcs[vf.calc]?.name ?? "?" : headers[vf.field] ?? `Cột ${vf.field + 1}`);
  const setValue = (i: number, patch: Partial<PivotValueField>) => setP((q) => ({ ...q, values: q.values.map((x, j) => (j === i ? { ...x, ...patch } : x)) }));

  const removeAxis = (q: PivotModel, f: number): PivotModel => ({ ...q, rows: q.rows.filter((x) => x !== f), cols: q.cols.filter((x) => x !== f), filters: q.filters.filter((x) => x.field !== f) });
  /** Đưa trường vào vùng; trường trục chỉ ở một vùng (như Excel). Giá trị có thể lặp (vd. Tổng và Đếm). */
  const moveTo = (d: DragData, zone: Zone, at?: number) => {
    // Trường tính toán chỉ ở vùng Giá trị.
    if (d.field < 0 && zone !== "values") return;
    setP((q0) => {
      let q = q0;
      if (d.from === "values" && d.index !== undefined) q = { ...q, values: q.values.filter((_, i) => i !== d.index) };
      if (zone === "values") {
        if (d.from !== "values" && d.from !== "list") q = removeAxis(q, d.field);
        const vf = d.from === "values" && d.index !== undefined ? q0.values[d.index] : { field: d.field, agg: (numericField[d.field] ? "sum" : "count") as PivotAgg };
        const vals = [...q.values];
        vals.splice(at ?? vals.length, 0, vf);
        return { ...q, values: vals };
      }
      q = removeAxis(q, d.field);
      if (zone === "filters") {
        const keep = q0.filters.find((x) => x.field === d.field);
        const list = [...q.filters];
        list.splice(at ?? list.length, 0, keep ?? { field: d.field, include: null });
        return { ...q, filters: list };
      }
      const list = [...q[zone]];
      list.splice(at ?? list.length, 0, d.field);
      return { ...q, [zone]: list };
    });
  };
  const removeItem = (zone: Zone, idx: number) =>
    setP((q) =>
      zone === "values"
        ? { ...q, values: q.values.filter((_, i) => i !== idx) }
        : zone === "filters"
          ? { ...q, filters: q.filters.filter((_, i) => i !== idx) }
          : { ...q, [zone]: q[zone].filter((_, i) => i !== idx) },
    );
  const reorder = (zone: Zone, idx: number, dir: -1 | 1) =>
    setP((q) => {
      const list = [...(zone === "values" ? q.values : zone === "filters" ? q.filters : q[zone])] as unknown[];
      const j = idx + dir;
      if (j < 0 || j >= list.length) return q;
      [list[idx], list[j]] = [list[j], list[idx]];
      return { ...q, [zone]: list } as PivotModel;
    });
  const toggleField = (f: number) => {
    if (used.has(f)) setP((q) => ({ ...removeAxis(q, f), values: q.values.filter((v) => v.calc !== undefined || v.field !== f) }));
    else moveTo({ field: f, from: "list" }, numericField[f] ? "values" : "rows");
  };

  const onDragStart = (e: DragEvent, d: DragData) => {
    e.dataTransfer.setData(DRAG, JSON.stringify(d));
    e.dataTransfer.effectAllowed = "move";
  };
  const onDrop = (e: DragEvent, zone: Zone) => {
    e.preventDefault();
    setOver(null);
    const raw = e.dataTransfer.getData(DRAG);
    if (!raw) return;
    try {
      moveTo(JSON.parse(raw) as DragData, zone);
    } catch {
      /* dữ liệu kéo lạ */
    }
  };

  const zoneItems = (zone: Zone) => {
    if (zone === "values") return p.values.map((v, i) => ({ field: v.calc !== undefined ? -1 - v.calc : v.field, i }));
    if (zone === "filters") return p.filters.map((f, i) => ({ field: f.field, i }));
    return p[zone].map((f, i) => ({ field: f, i }));
  };

  const setGroup = (f: number, g: PivotDateGroup | "") =>
    setP((q) => {
      const dg = { ...(q.dateGroups ?? {}) };
      if (g) dg[f] = g;
      else delete dg[f];
      return { ...q, dateGroups: Object.keys(dg).length ? dg : undefined, filters: q.filters.map((x) => (x.field === f ? { ...x, include: null } : x)) };
    });

  const err = !read.ok ? PIVOT_ERROR_TEXT[read.error] + (read.detail ? ` (${read.detail})` : "") : preview && !preview.ok ? PIVOT_ERROR_TEXT[preview.error] : null;
  const placeOk = place === "new" || /^(?:(?:'[^']+'|[^!]+)!)?\$?[A-Za-z]{1,3}\$?\d+$/.test(placeRef.trim());
  const canApply = !!src && settled && !!preview?.ok && placeOk;
  const sortValue = `${p.sort.by}:${p.sort.dir}`;

  return (
    <Modal
      title={editing ? `Sửa PivotTable “${p.name}”` : "Tạo PivotTable"}
      onClose={onClose}
      wide
      footer={
        <>
          {editing && onDelete && (
            <Button variant="danger" onClick={onDelete}>
              Xóa PivotTable
            </Button>
          )}
          <span style={{ flex: 1 }} />
          <Button onClick={onClose}>
            Hủy
          </Button>
          <Button variant="primary" disabled={!canApply} onClick={() => onApply({ ...p, source: sourceText }, place === "new" ? { kind: "new" } : { kind: "existing", ref: placeRef.trim() })}>
            {editing ? "Cập nhật" : "Tạo"}
          </Button>
        </>
      }
    >
      <div className="xs-pv">
        <div className="xs-pv-top">
          <Field label="Vùng nguồn (có hàng tiêu đề)">
            <input className="tk-input" value={sourceText} onChange={(e) => setSourceText(e.target.value)} aria-label="Vùng nguồn" spellCheck={false} />
          </Field>
          <fieldset className="xs-pv-place">
            <legend>Đặt PivotTable</legend>
            <label>
              <input type="radio" name="pv-place" checked={place === "new"} onChange={() => setPlace("new")} disabled={editing} /> Trang tính mới
            </label>
            <label>
              <input type="radio" name="pv-place" checked={place === "existing"} onChange={() => setPlace("existing")} /> Tại ô
            </label>
            <input className="tk-input" value={placeRef} onChange={(e) => setPlaceRef(e.target.value)} disabled={place !== "existing"} aria-label="Ô đặt PivotTable" aria-invalid={!placeOk} spellCheck={false} />
          </fieldset>
        </div>
        {err && <Banner kind="error">{err}</Banner>}
        {initial.readOnly && <Banner kind="warning">PivotTable trong tệp dùng tính năng chưa hỗ trợ ({initial.readOnly}).</Banner>}
        {initial.foreign && <Banner kind="info">PivotTable trong tệp có {initial.foreign}. Khi bấm Cập nhật, PivotTable được dựng lại theo bố cục dạng bảng của TAKI và các định dạng riêng đó không được giữ.</Banner>}
        <div className="xs-pv-body">
          <div className="xs-pv-fields" role="group" aria-label="Danh sách trường">
            <div className="xs-pv-h">Trường</div>
            {headers.map((h, f) => (
              <div key={f} className={`xs-pv-field ${used.has(f) ? "is-used" : ""}`} draggable onDragStart={(e) => onDragStart(e, { field: f, from: "list" })}>
                <label>
                  <input type="checkbox" checked={used.has(f)} onChange={() => toggleField(f)} /> {h}
                </label>
                <span className="xs-muted">{dateField[f] ? "ngày" : numericField[f] ? "số" : "chữ"}</span>
              </div>
            ))}
            {!headers.length && <div className="xs-muted">Chưa đọc được vùng nguồn.</div>}
            {calcs.map((c, i) => (
              <div key={`calc-${i}`} className={`xs-pv-field ${p.values.some((v) => v.calc === i) ? "is-used" : ""}`}>
                <label title={`= ${c.formula}`}>
                  <input type="checkbox" checked={p.values.some((v) => v.calc === i)} onChange={() => toggleCalc(i)} /> {c.name}
                </label>
                <span className="xs-muted">tính toán</span>
                <button type="button" className="xs-pv-mini" aria-label={`Sửa trường tính toán ${c.name}`} onClick={() => { setCalcEdit(i); setCalcName(c.name); setCalcFormula(c.formula); }}>✎</button>
                <button type="button" className="xs-pv-mini" aria-label={`Xóa trường tính toán ${c.name}`} onClick={() => removeCalc(i)}>✕</button>
              </div>
            ))}
            {!!headers.length && (
              <div className="xs-pv-calc" role="group" aria-label="Trường tính toán">
                <div className="xs-pv-h">{calcEdit !== null ? "Sửa trường tính toán" : "Thêm trường tính toán"}</div>
                <input className="tk-input" placeholder="Tên (vd. Giá bình quân)" aria-label="Tên trường tính toán" value={calcName} onChange={(e) => setCalcName(e.target.value)} />
                <input className="tk-input" placeholder="Công thức (vd. 'Doanh thu'/'Số lượng')" aria-label="Công thức trường tính toán" spellCheck={false} value={calcFormula} onChange={(e) => setCalcFormula(e.target.value)} />
                {calcCheck && !calcCheck.ok && <div className="xs-err">{calcCheck.error}</div>}
                {calcNameTaken && <div className="xs-err">Tên đã dùng cho trường khác</div>}
                <div className="xs-muted">Công thức áp lên tổng của các trường trong từng nhóm, như Excel. Tên có dấu cách đặt trong nháy đơn.</div>
                <Button disabled={!calcName.trim() || !calcCheck?.ok || calcNameTaken} onClick={saveCalc}>{calcEdit !== null ? "Lưu trường" : "Thêm trường"}</Button>
                {calcEdit !== null && <Button onClick={() => { setCalcEdit(null); setCalcName(""); setCalcFormula(""); }}>Bỏ sửa</Button>}
              </div>
            )}
          </div>
          <div className="xs-pv-zones">
            {ZONES.map((z) => (
              <div
                key={z.id}
                className={`xs-pv-zone ${over === z.id ? "is-over" : ""}`}
                role="list"
                aria-label={z.label}
                onDragOver={(e) => {
                  if (e.dataTransfer.types.includes(DRAG)) {
                    e.preventDefault();
                    setOver(z.id);
                  }
                }}
                onDragLeave={() => setOver((o) => (o === z.id ? null : o))}
                onDrop={(e) => onDrop(e, z.id)}
              >
                <div className="xs-pv-h">
                  {z.label} <span className="xs-muted">— {z.hint}</span>
                </div>
                {zoneItems(z.id).map(({ field, i }) => {
                  const vf = z.id === "values" ? p.values[i] : undefined;
                  const ff = z.id === "filters" ? p.filters[i] : undefined;
                  const all = ff && src ? fieldItems(src, ff.field, p.dateGroups?.[ff.field]) : [];
                  return (
                    <div key={`${z.id}-${i}-${field}`} role="listitem" className="xs-pv-item" draggable onDragStart={(e) => onDragStart(e, { field, from: z.id, index: z.id === "values" ? i : undefined })}>
                      <div className="xs-pv-row">
                        <strong>{vf ? vfName(vf) : headers[field] ?? `Cột ${field + 1}`}</strong>
                        {vf && vf.calc !== undefined && <span className="xs-muted">Tổng</span>}
                        {vf && vf.calc === undefined && (
                          <select className="tk-select" aria-label={`Hàm tổng hợp cho ${headers[field]}`} value={vf.agg} onChange={(e) => setP((q) => ({ ...q, values: q.values.map((x, j) => (j === i ? { ...x, agg: e.target.value as PivotAgg, name: undefined } : x)) }))}>
                            {(Object.keys(PIVOT_AGG_LABEL) as PivotAgg[]).map((a) => (
                              <option key={a} value={a}>
                                {PIVOT_AGG_LABEL[a]}
                              </option>
                            ))}
                          </select>
                        )}
                        {(z.id === "rows" || z.id === "cols") && dateField[field] && (
                          <select className="tk-select" aria-label={`Nhóm ngày cho ${headers[field]}`} value={p.dateGroups?.[field] ?? ""} onChange={(e) => setGroup(field, e.target.value as PivotDateGroup | "")}>
                            <option value="">Không nhóm</option>
                            {(Object.keys(PIVOT_GROUP_LABEL) as PivotDateGroup[]).map((g) => (
                              <option key={g} value={g}>
                                Theo {PIVOT_GROUP_LABEL[g].toLowerCase()}
                              </option>
                            ))}
                          </select>
                        )}
                        {ff && (
                          <button type="button" className="xs-pv-mini" aria-expanded={openFilter === i} onClick={() => setOpenFilter(openFilter === i ? null : i)}>
                            {(() => {
                              const eff = effectiveFilter(ff, all);
                              return !eff.keys ? "Tất cả" : `${eff.keys.size}/${all.length} mục`;
                            })()}{" "}
                            ▾
                          </button>
                        )}
                        <span style={{ flex: 1 }} />
                        <select className="tk-select xs-pv-move" aria-label={`Chuyển ${headers[field]} sang vùng`} value={z.id} onChange={(e) => moveTo({ field, from: z.id, index: z.id === "values" ? i : undefined }, e.target.value as Zone)}>
                          {ZONES.map((o) => (
                            <option key={o.id} value={o.id}>
                              {o.label}
                            </option>
                          ))}
                        </select>
                        <button type="button" className="xs-pv-mini" aria-label="Lên" onClick={() => reorder(z.id, i, -1)}>
                          ↑
                        </button>
                        <button type="button" className="xs-pv-mini" aria-label="Xuống" onClick={() => reorder(z.id, i, 1)}>
                          ↓
                        </button>
                        <button type="button" className="xs-pv-mini" aria-label={`Bỏ ${headers[field]}`} onClick={() => removeItem(z.id, i)}>
                          ✕
                        </button>
                      </div>
                      {vf && <ShowAsRow vf={vf} name={vfName(vf)} axis={[...p.rows, ...p.cols]} headers={headers} itemsOf={(f) => (src ? fieldItems(src, f, p.dateGroups?.[f]) : [])} onChange={(showAs) => setValue(i, { showAs, name: undefined })} />}
                      {ff && openFilter === i && (
                        <div className="xs-pv-filter" role="group" aria-label={`Mục của ${headers[field]}`}>
                          {(() => {
                            // Như Excel: một mục → chọn riêng mục đó; nhiều mục → ghi danh sách mục ẩn (mục mới sau khi làm mới vẫn hiện).
                            const eff = effectiveFilter(ff, all);
                            const shown = eff.keys ?? new Set(all.map((a) => a.key));
                            const setShown = (next: Set<string>) =>
                              setP((q) => ({
                                ...q,
                                filters: q.filters.map((x, j) => {
                                  if (j !== i) return x;
                                  if (next.size === all.length) return { field: x.field, include: null };
                                  if (next.size === 1) return { field: x.field, include: [...next] };
                                  return { field: x.field, include: null, exclude: all.filter((a) => !next.has(a.key)).map((a) => a.key) };
                                }),
                              }));
                            return (
                              <>
                                <label>
                                  <input type="checkbox" checked={shown.size === all.length} onChange={(e) => setShown(e.target.checked ? new Set(all.map((a) => a.key)) : new Set())} /> (Tất cả)
                                </label>
                                {shown.size === 0 && <span className="xs-muted">Chọn ít nhất một mục.</span>}
                                {all.slice(0, 500).map((it) => {
                                  const on = shown.has(it.key);
                                  return (
                                    <label key={it.key}>
                                      <input
                                        type="checkbox"
                                        checked={on}
                                        onChange={() => {
                                          const next = new Set(shown);
                                          if (on) next.delete(it.key);
                                          else next.add(it.key);
                                          setShown(next);
                                        }}
                                      />{" "}
                                      {it.label}
                                    </label>
                                  );
                                })}
                              </>
                            );
                          })()}
                        </div>
                      )}
                    </div>
                  );
                })}
                {!zoneItems(z.id).length && <div className="xs-muted xs-pv-empty">Kéo trường vào đây</div>}
              </div>
            ))}
          </div>
        </div>
        <div className="xs-pv-opts">
          <label>
            <input type="checkbox" checked={p.subtotals} onChange={(e) => setP({ ...p, subtotals: e.target.checked })} /> Tổng phụ
          </label>
          <label>
            <input type="checkbox" checked={p.grandRows} onChange={(e) => setP({ ...p, grandRows: e.target.checked })} /> Tổng cộng hàng
          </label>
          <label>
            <input type="checkbox" checked={p.grandCols} onChange={(e) => setP({ ...p, grandCols: e.target.checked })} /> Tổng cộng cột
          </label>
          <label>
            Sắp xếp{" "}
            <select
              className="tk-select"
              value={sortValue}
              onChange={(e) => {
                const [by, dir] = e.target.value.split(":") as [PivotModel["sort"]["by"], PivotModel["sort"]["dir"]];
                setP({ ...p, sort: { by, dir } });
              }}
            >
              <option value="label:asc">Nhãn A → Z</option>
              <option value="label:desc">Nhãn Z → A</option>
              <option value="value:desc">Giá trị lớn → nhỏ</option>
              <option value="value:asc">Giá trị nhỏ → lớn</option>
            </select>
          </label>
          <label title="Tự tính lại PivotTable khi sửa ô trong vùng nguồn, hoặc khi công thức trong vùng nguồn đổi giá trị (nguồn trên 200.000 ô: chỉ khi sửa trực tiếp — dùng Dữ liệu → Làm mới PivotTable). Tùy chọn được lưu trong tệp.">
            <input type="checkbox" checked={!!p.autoRefresh} onChange={(e) => setP({ ...p, autoRefresh: e.target.checked })} /> Tự làm mới khi nguồn đổi
          </label>
        </div>
        <div className="xs-pv-prev" aria-label="Xem trước PivotTable">
          <div className="xs-pv-h">Xem trước</div>
          {preview?.ok ? (
            <>
              {preview.layout.textNumbers > 0 && (
                <Banner kind="warning">
                  {preview.layout.textNumbers} ô trong trường giá trị là chữ trông như số (vd. “1.250.000”) nên không được cộng — dùng Dữ liệu → “→ Số” để chuyển.
                </Banner>
              )}
              <PreviewTable layout={preview.layout} />
            </>
          ) : (
            <div className="xs-muted">{err ?? "Chọn trường để xem trước."}</div>
          )}
        </div>
      </div>
    </Modal>
  );
}

/** Chọn "Hiển thị giá trị dạng" (% tổng / hàng / cột, chênh lệch, % chênh lệch, cộng dồn) cho một trường giá trị. */
function ShowAsRow({ vf, name, axis, headers, itemsOf, onChange }: { vf: PivotValueField; name: string; axis: number[]; headers: string[]; itemsOf(f: number): { key: string; label: string }[]; onChange(s: PivotValueField["showAs"]): void }) {
  const sa = vf.showAs;
  const needsBase = sa && (sa.type === "difference" || sa.type === "percentDiff" || sa.type === "runTotal");
  const needsItem = sa && (sa.type === "difference" || sa.type === "percentDiff");
  const base = sa?.baseField ?? axis[0];
  return (
    <div className="xs-pv-row xs-pv-showas">
      <span className="xs-muted">Hiển thị</span>
      <select
        className="tk-select"
        aria-label={`Hiển thị giá trị dạng cho ${name}`}
        value={sa?.type ?? ""}
        onChange={(e) => {
          const t = e.target.value as PivotShowAsType | "";
          if (!t) return onChange(undefined);
          const next: NonNullable<PivotValueField["showAs"]> = { type: t };
          if (t === "difference" || t === "percentDiff" || t === "runTotal") {
            if (base === undefined) return;
            next.baseField = base;
            if (t !== "runTotal") next.baseItem = sa?.baseItem ?? "prev";
          }
          onChange(next);
        }}
      >
        <option value="">Bình thường</option>
        {(Object.keys(PIVOT_SHOWAS_LABEL) as PivotShowAsType[]).map((t) => (
          <option key={t} value={t} disabled={(t === "difference" || t === "percentDiff" || t === "runTotal") && !axis.length}>
            {PIVOT_SHOWAS_LABEL[t]}
          </option>
        ))}
      </select>
      {needsBase && (
        <select className="tk-select" aria-label={`Trường gốc cho ${name}`} value={sa!.baseField} onChange={(e) => onChange({ ...sa!, baseField: Number(e.target.value), ...(needsItem ? { baseItem: "prev" } : {}) })}>
          {axis.map((f) => (
            <option key={f} value={f}>{headers[f]}</option>
          ))}
        </select>
      )}
      {needsItem && sa!.baseField !== undefined && (
        <select className="tk-select" aria-label={`Mục gốc cho ${name}`} value={sa!.baseItem ?? "prev"} onChange={(e) => onChange({ ...sa!, baseItem: e.target.value })}>
          <option value="prev">(mục trước)</option>
          <option value="next">(mục sau)</option>
          {itemsOf(sa!.baseField).slice(0, 500).map((it) => (
            <option key={it.key} value={it.key}>{it.label}</option>
          ))}
        </select>
      )}
    </div>
  );
}

function PreviewTable({ layout }: { layout: { cells: { r: number; c: number; v: unknown; style?: { bold?: boolean } }[]; width: number; height: number } }) {
  const H = Math.min(layout.height, 25);
  const W = Math.min(layout.width, 10);
  const g: { v: string; b: boolean }[][] = Array.from({ length: H }, () => Array.from({ length: W }, () => ({ v: "", b: false })));
  for (const c of layout.cells) {
    if (c.r >= H || c.c >= W) continue;
    const v = typeof c.v === "number" ? c.v.toLocaleString("vi-VN", { maximumFractionDigits: 2 }) : c.v instanceof Date ? c.v.toLocaleDateString("vi-VN") : String(c.v ?? "");
    g[c.r][c.c] = { v, b: !!c.style?.bold };
  }
  return (
    <div className="xs-pv-prevwrap">
      <table className="xs-pv-table">
        <tbody>
          {g.map((row, r) => (
            <tr key={r}>
              {row.map((x, c) => (
                <td key={c} className={x.b ? "is-b" : undefined}>
                  {x.v}
                </td>
              ))}
            </tr>
          ))}
        </tbody>
      </table>
      {(layout.height > H || layout.width > W) && (
        <div className="xs-muted">
          Hiển thị {H}×{W} trên {layout.height}×{layout.width} ô.
        </div>
      )}
    </div>
  );
}
