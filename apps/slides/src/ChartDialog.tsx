import { useState } from "react";
import type { ChartModel, ChartType } from "@taki/pptx-engine";
import { parseNumber } from "@taki/vn-tools";
import { ChartView } from "./chart";

const TYPES: [ChartType, string][] = [
  ["col", "Cột"],
  ["bar", "Thanh ngang"],
  ["line", "Đường"],
  ["pie", "Tròn"],
];

/** Số nhập tay: kiểu Việt trước (1.234,5), kiểu Anh (1234.5) khi kiểu Việt không đọc được. */
export function parseNum(v: string): number | null {
  if (!v.trim()) return null;
  const vi = parseNumber(v, "vi");
  if (vi.ok) return vi.value;
  const en = parseNumber(v, "en");
  return en.ok ? en.value : null;
}
/** Hiện số theo kiểu Việt, không phân nhóm (đọc lại bằng parseNum không đổi giá trị). */
export function showNum(n: number): string {
  return n.toLocaleString("vi-VN", { useGrouping: false, maximumFractionDigits: 15 });
}

/** Hộp thoại dữ liệu biểu đồ: loại, tiêu đề, lưới danh mục × chuỗi (PPT-06). */
export function ChartDialog({ initial, title, onOk, onCancel }: { initial: ChartModel; title: string; onOk: (m: ChartModel) => void; onCancel: () => void }) {
  const [m, setM] = useState<ChartModel>(() => structuredClone(initial));
  const [cells, setCells] = useState<string[][]>(() => initial.categories.map((_, r) => initial.series.map((s) => typeof s.values[r] === "number" ? showNum(s.values[r] as number) : "")));

  const model = (): ChartModel => ({
    ...m,
    series: m.series.map((s, c) => ({ ...s, values: m.categories.map((_, r) => parseNum(cells[r]?.[c] ?? "")) })),
  });

  const setCat = (r: number, v: string) => setM((x) => ({ ...x, categories: x.categories.map((c, i) => (i === r ? v : c)) }));
  const setSer = (c: number, v: string) => setM((x) => ({ ...x, series: x.series.map((s, i) => (i === c ? { ...s, name: v } : s)) }));
  const setCell = (r: number, c: number, v: string) => setCells((g) => g.map((row, i) => (i === r ? row.map((x, j) => (j === c ? v : x)) : row)));
  const addRow = () => {
    setM((x) => ({ ...x, categories: [...x.categories, `Mục ${x.categories.length + 1}`] }));
    setCells((g) => [...g, m.series.map(() => "")]);
  };
  const delRow = (r: number) => {
    if (m.categories.length <= 1) return;
    setM((x) => ({ ...x, categories: x.categories.filter((_, i) => i !== r) }));
    setCells((g) => g.filter((_, i) => i !== r));
  };
  const addCol = () => {
    setM((x) => ({ ...x, series: [...x.series, { name: `Chuỗi ${x.series.length + 1}`, values: [] }] }));
    setCells((g) => g.map((row) => [...row, ""]));
  };
  const delCol = (c: number) => {
    if (m.series.length <= 1) return;
    setM((x) => ({ ...x, series: x.series.filter((_, i) => i !== c) }));
    setCells((g) => g.map((row) => row.filter((_, j) => j !== c)));
  };

  const preview = model();
  return (
    <div className="ps-modal-backdrop" role="presentation" onMouseDown={(e) => e.target === e.currentTarget && onCancel()}>
      <div className="ps-modal ps-chart-dialog" role="dialog" aria-modal="true" aria-label={title} onKeyDown={(e) => {
        e.stopPropagation();
        if (e.key === "Escape") onCancel();
      }}>
        <h2>{title}</h2>
        <div className="ps-chart-cfg">
          <div className="ps-chart-left">
            <div className="ps-row" role="radiogroup" aria-label="Loại biểu đồ">
              {TYPES.map(([t, label]) => (
                <button key={t} type="button" role="radio" aria-checked={m.type === t} className={`ps-chip ${m.type === t ? "is-active" : ""}`} onClick={() => setM((x) => ({ ...x, type: t }))}>{label}</button>
              ))}
            </div>
            <label className="ps-field">Tiêu đề
              <input className="tk-input" value={m.title ?? ""} onChange={(e) => setM((x) => ({ ...x, title: e.target.value || undefined }))} />
            </label>
            <div className="ps-row">
              <label><input type="checkbox" checked={!!m.showLabels} onChange={(e) => setM((x) => ({ ...x, showLabels: e.target.checked }))} /> Nhãn dữ liệu</label>
              <label><input type="checkbox" checked={m.showLegend !== false} onChange={(e) => setM((x) => ({ ...x, showLegend: e.target.checked }))} /> Chú giải</label>
            </div>
            {m.type === "pie" && m.series.length > 1 && <p className="ps-muted">Biểu đồ tròn chỉ dùng chuỗi đầu tiên.</p>}
            <div className="ps-grid-wrap">
              <table className="ps-grid">
                <thead>
                  <tr>
                    <th scope="col">Danh mục</th>
                    {m.series.map((s, c) => (
                      <th key={c} scope="col">
                        <input className="tk-input" aria-label={`Tên chuỗi ${c + 1}`} value={s.name} onChange={(e) => setSer(c, e.target.value)} />
                        <button type="button" className="ps-x" aria-label={`Xóa chuỗi ${c + 1}`} disabled={m.series.length <= 1} onClick={() => delCol(c)}>×</button>
                      </th>
                    ))}
                    <th><button type="button" className="ps-small" onClick={addCol}>+ Chuỗi</button></th>
                  </tr>
                </thead>
                <tbody>
                  {m.categories.map((cat, r) => (
                    <tr key={r}>
                      <th scope="row"><input className="tk-input" aria-label={`Danh mục ${r + 1}`} value={cat} onChange={(e) => setCat(r, e.target.value)} /></th>
                      {m.series.map((_, c) => (
                        <td key={c}>
                          <input className="tk-input ps-numcell" inputMode="decimal" aria-label={`Giá trị ${cat} · ${m.series[c].name}`} value={cells[r]?.[c] ?? ""} onChange={(e) => setCell(r, c, e.target.value)}
                            aria-invalid={!!cells[r]?.[c]?.trim() && parseNum(cells[r][c]) === null} />
                        </td>
                      ))}
                      <td><button type="button" className="ps-x" aria-label={`Xóa dòng ${r + 1}`} disabled={m.categories.length <= 1} onClick={() => delRow(r)}>×</button></td>
                    </tr>
                  ))}
                </tbody>
              </table>
              <button type="button" className="ps-small" onClick={addRow}>+ Danh mục</button>
            </div>
          </div>
          <div className="ps-chart-preview" aria-label="Xem trước">
            <ChartView chart={preview} width={340} height={240} />
          </div>
        </div>
        <p className="ps-muted">Dữ liệu được lưu thành biểu đồ thật kèm bảng tính nhúng — mở được và sửa tiếp trong PowerPoint/LibreOffice.</p>
        <div className="ps-modal-actions">
          <button type="button" className="tk-btn" onClick={onCancel}>Hủy</button>
          <button type="button" className="tk-btn tk-btn-primary" onClick={() => onOk(model())}>Đồng ý</button>
        </div>
      </div>
    </div>
  );
}
