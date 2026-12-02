import { useEffect, useMemo, useState } from "react";
import { Button, Icon } from "@taki/ui";
import {
  CHART_TYPE_LABEL,
  columnSummary,
  fmtNum,
  parseSourceRef,
  rangeA1,
  rangeStats,
  sourceRef,
  type ChartModel,
  type ChartType,
  type Range,
  type SheetModel,
  type WorkbookModel,
} from "@taki/xlsx-gateway";

export type AnalysisTab = "chart" | "summary" | "stats";

const TYPES: { t: ChartType | "other"; icon: string }[] = [
  { t: "col", icon: "M5 20V11M10 20V5M15 20V9M20 20V13" },
  { t: "bar", icon: "M4 6h10M4 11h15M4 16h7" },
  { t: "line", icon: "M3 17l5-6 4 3 7-8" },
  { t: "pie", icon: "M12 3a9 9 0 1 0 9 9h-9zM14 2v8h8a8 8 0 0 0-8-8z" },
  { t: "area", icon: "M3 19l5-8 4 4 8-9v13z" },
  { t: "combo", icon: "M5 20v-6M10 20v-9M15 20v-5M3 12l6-5 5 3 7-6" },
  { t: "scatter", icon: "M6 17h.01M9 11h.01M13 14h.01M16 7h.01M19 10h.01M11 6h.01" },
  { t: "other", icon: "M5 12h.01M12 12h.01M19 12h.01" },
];

function Toggle({ on, label, onChange, disabled }: { on: boolean; label: string; onChange(v: boolean): void; disabled?: boolean }) {
  return (
    <label className={`xs-toggle-row${disabled ? " is-disabled" : ""}`}>
      <span>{label}</span>
      <button type="button" role="switch" aria-checked={on} aria-label={label} disabled={disabled} className={`xs-toggle${on ? " is-on" : ""}`} onClick={() => onChange(!on)}>
        <span />
      </button>
    </label>
  );
}

export function AnalysisPanel(p: {
  tab: AnalysisTab;
  setTab(t: AnalysisTab): void;
  model: WorkbookModel;
  sheet: SheetModel;
  sel: Range;
  /** Vùng dữ liệu quanh ô chọn (current region). */
  region: Range;
  filtered: boolean;
  skipRow(r: number): boolean;
  chart: ChartModel | null;
  readOnly: boolean;
  onCreate(type: ChartType, opts: { source: string; title?: string; showLabels: boolean; showGrid: boolean; showLegend: boolean; seriesByCol: boolean; range: Range }): void;
  onUpdate(id: string, patch: Partial<ChartModel>): void;
  onDelete(id: string): void;
  onClose(): void;
  ver: number;
}) {
  const { chart, sheet } = p;
  const single = p.sel.r1 === p.sel.r2 && p.sel.c1 === p.sel.c2;
  const baseRange = single ? p.region : p.sel;
  const [source, setSource] = useState("");
  const [type, setType] = useState<ChartType>("col");
  const [title, setTitle] = useState("");
  const [showTitle, setShowTitle] = useState(true);
  const [labels, setLabels] = useState(true);
  const [grid, setGrid] = useState(true);
  const [legend, setLegend] = useState(true);
  const [byCol, setByCol] = useState(true);

  useEffect(() => {
    if (chart) {
      setSource(chart.source ? chart.source.replace(/\$/g, "") : "");
      setType(chart.type);
      setTitle(chart.title ?? "");
      setShowTitle(!!chart.title);
      setLabels(chart.showLabels);
      setGrid(chart.showGrid);
      setLegend(chart.showLegend);
      setByCol(chart.seriesByCol);
    } else {
      setSource(rangeA1(baseRange));
    }
  }, [chart?.id, rangeA1(baseRange)]); // eslint-disable-line react-hooks/exhaustive-deps

  const editable = !p.readOnly && (!chart || !!chart.source);
  const srcParsed = parseSourceRef(source, sheet.name);
  const srcOk = !!srcParsed && p.model.sheets.some((s) => s.name.toLowerCase() === srcParsed.sheet.toLowerCase());
  const update = (patch: Partial<ChartModel>) => chart && editable && p.onUpdate(chart.id, patch);

  const pickType = (t: ChartType) => {
    setType(t);
    if (chart) update({ type: t });
  };

  const stats = useMemo(() => rangeStats(sheet, p.sel, p.skipRow), [sheet, p.sel, p.ver]); // eslint-disable-line react-hooks/exhaustive-deps
  const summary = useMemo(() => {
    const rg = p.region;
    const hasHeader = true;
    return columnSummary(sheet, rg, hasHeader, p.skipRow);
  }, [sheet, p.region, p.ver]); // eslint-disable-line react-hooks/exhaustive-deps

  const f = (n: number | null) => (n === null ? "—" : fmtNum(n));
  return (
    <aside className="xs-panel" aria-label="Phân tích">
      <header className="xs-panel-head">
        <Icon name="sheet" size={20} />
        <h2>Phân tích</h2>
        <button type="button" className="tk-tool" aria-label="Đóng bảng Phân tích" onClick={p.onClose}>
          <Icon name="close" size={16} />
        </button>
      </header>
      <div className="xs-panel-tabs" role="tablist">
        {(
          [
            ["chart", "Biểu đồ"],
            ["summary", "Tóm tắt"],
            ["stats", "Thống kê"],
          ] as const
        ).map(([id, label]) => (
          <button key={id} type="button" role="tab" aria-selected={p.tab === id} className={p.tab === id ? "is-active" : ""} onClick={() => p.setTab(id)}>
            {label}
          </button>
        ))}
      </div>
      <div className="xs-panel-body">
        {p.tab === "chart" && (
          <>
            {chart && !chart.source && (
              <p className="xs-note">Biểu đồ này dùng tham chiếu phức tạp: chỉ di chuyển/đổi kích thước được; nội dung được giữ nguyên khi lưu.</p>
            )}
            <label className="xs-panel-label" htmlFor="xs-src">Nguồn dữ liệu</label>
            <div className="xs-srcbox">
              <input
                id="xs-src"
                className="tk-input"
                value={source}
                disabled={!editable}
                onChange={(e) => setSource(e.target.value)}
                onBlur={() => chart && srcOk && source !== chart.source.replace(/\$/g, "") && update({ source: srcParsed!.sheet === sheet.name && !/!/.test(source) ? sourceRef(sheet.name, srcParsed!.range, false) : source })}
                aria-invalid={!srcOk}
              />
              <button type="button" className="tk-tool" title="Dùng vùng đang chọn" aria-label="Dùng vùng đang chọn" disabled={!editable} onClick={() => { const v = rangeA1(baseRange); setSource(v); if (chart) update({ source: sourceRef(sheet.name, baseRange, false) }); }}>
                <Icon name="table" size={16} />
              </button>
            </div>
            <div className="xs-muted xs-small">
              Vùng dữ liệu: {srcOk ? rangeA1(srcParsed!.range) : "không hợp lệ"}
              {p.filtered ? " (đã lọc — hàng ẩn không vẽ)" : ""}
            </div>
            <div className="xs-panel-label">Loại biểu đồ</div>
            <div className="xs-ctypes">
              {TYPES.map(({ t, icon }) => (
                <button
                  key={t}
                  type="button"
                  className={`xs-ctype${t === type ? " is-active" : ""}`}
                  disabled={t === "other" || !editable}
                  title={t === "other" ? "Biểu đồ khác (radar, bong bóng, phễu…) — chưa hỗ trợ" : CHART_TYPE_LABEL[t as ChartType]}
                  onClick={() => t !== "other" && pickType(t as ChartType)}
                >
                  <svg width="26" height="26" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={t === "scatter" ? 3.5 : 2} strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
                    <path d={icon} />
                  </svg>
                  <span>{t === "other" ? "Khác" : CHART_TYPE_LABEL[t as ChartType]}</span>
                </button>
              ))}
            </div>
            <div className="xs-panel-label">Tùy chọn</div>
            <Toggle
              on={showTitle}
              label="Tiêu đề biểu đồ"
              disabled={!editable}
              onChange={(v) => {
                setShowTitle(v);
                update({ title: v ? title || "Biểu đồ" : undefined });
              }}
            />
            {showTitle && (
              <input className="tk-input xs-full" value={title} disabled={!editable} placeholder="Nhập tiêu đề" onChange={(e) => setTitle(e.target.value)} onBlur={() => chart && title !== (chart.title ?? "") && update({ title: title || undefined })} />
            )}
            <Toggle on={labels} label="Hiển thị nhãn dữ liệu" disabled={!editable} onChange={(v) => { setLabels(v); update({ showLabels: v }); }} />
            <Toggle on={grid} label="Hiển thị lưới" disabled={!editable} onChange={(v) => { setGrid(v); update({ showGrid: v }); }} />
            <Toggle on={legend} label="Chú giải" disabled={!editable} onChange={(v) => { setLegend(v); update({ showLegend: v }); }} />
            <div className="xs-seg" role="radiogroup" aria-label="Chuỗi số liệu theo">
              <span>Chuỗi theo</span>
              <button type="button" role="radio" aria-checked={byCol} className={byCol ? "is-active" : ""} disabled={!editable} onClick={() => { setByCol(true); update({ seriesByCol: true }); }}>Cột</button>
              <button type="button" role="radio" aria-checked={!byCol} className={!byCol ? "is-active" : ""} disabled={!editable} onClick={() => { setByCol(false); update({ seriesByCol: false }); }}>Hàng</button>
            </div>
            <div className="xs-panel-actions">
              {chart ? (
                <Button variant="danger" disabled={p.readOnly} onClick={() => p.onDelete(chart.id)}>Xóa biểu đồ</Button>
              ) : (
                <Button
                  variant="primary"
                  disabled={!srcOk || p.readOnly}
                  onClick={() => p.onCreate(type, { source: srcParsed!.sheet === sheet.name && !/!/.test(source) ? sourceRef(sheet.name, srcParsed!.range, false) : source, title: showTitle ? title || undefined : undefined, showLabels: labels, showGrid: grid, showLegend: legend, seriesByCol: byCol, range: srcParsed!.range })}
                >
                  Chèn biểu đồ
                </Button>
              )}
            </div>
            <p className="xs-muted xs-small">Biểu đồ được lưu thành biểu đồ Excel thật (mở được bằng Excel/LibreOffice), cập nhật theo dữ liệu nguồn.</p>
          </>
        )}
        {p.tab === "stats" && (
          <>
            <div className="xs-muted xs-small">Vùng chọn: {rangeA1(p.sel)}{p.filtered ? " · bỏ hàng đang ẩn do lọc" : ""}</div>
            <table className="xs-stat">
              <tbody>
                <tr><th>Số ô có dữ liệu</th><td>{fmtNum(stats.count)}</td></tr>
                <tr><th>Số ô là số</th><td>{fmtNum(stats.numbers)}</td></tr>
                <tr><th>Tổng</th><td>{f(stats.numbers ? stats.sum : null)}</td></tr>
                <tr><th>Trung bình</th><td>{f(stats.avg)}</td></tr>
                <tr><th>Nhỏ nhất</th><td>{f(stats.min)}</td></tr>
                <tr><th>Lớn nhất</th><td>{f(stats.max)}</td></tr>
                <tr><th>Trung vị</th><td>{f(stats.median)}</td></tr>
                <tr><th>Độ lệch chuẩn (mẫu)</th><td>{f(stats.stdev)}</td></tr>
              </tbody>
            </table>
          </>
        )}
        {p.tab === "summary" && (
          <>
            <div className="xs-muted xs-small">Bảng dữ liệu quanh ô chọn: {rangeA1(p.region)} (hàng đầu là tiêu đề)</div>
            {summary.map((c) => (
              <div key={c.col} className="xs-colsum">
                <div className="xs-colsum-head"><strong>{c.name}</strong><span className="xs-badge">{c.kind}</span></div>
                <div className="xs-small">
                  {fmtNum(c.filled)} ô có dữ liệu · {fmtNum(c.blanks)} trống · {fmtNum(c.distinct)} giá trị khác nhau
                </div>
                {c.stats.numbers > 0 && (
                  <div className="xs-small">
                    Tổng {f(c.stats.sum)} · TB {f(c.stats.avg)} · Min {f(c.stats.min)} · Max {f(c.stats.max)}
                  </div>
                )}
                {c.top && <div className="xs-small xs-muted">Hay gặp: {c.top.map((t) => `${t.value} (${t.count})`).join(", ")}</div>}
              </div>
            ))}
          </>
        )}
      </div>
    </aside>
  );
}
