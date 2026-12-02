import { useMemo, useState } from "react";
import { Button } from "@taki/ui";
import { vnIncludes } from "@taki/vn-tools";
import { colName, formatValue, key, type SheetModel } from "@taki/xlsx-gateway";
import type { ColumnFilter, FilterState } from "./state";

/** Bảng lọc theo cột: danh sách giá trị + điều kiện "chứa văn bản". */
export function FilterMenu(props: {
  sheet: SheetModel;
  filter: FilterState;
  col: number;
  anchor: DOMRect;
  onApply(cond: ColumnFilter | null): void;
  onSort(dir: "asc" | "desc"): void;
  onClose(): void;
}) {
  const { sheet, filter, col } = props;
  const values = useMemo(() => {
    const set = new Map<string, number>();
    let last = filter.headerRow;
    for (const k of sheet.cells.keys()) {
      const [r, c] = k.split(",").map(Number);
      if (c >= filter.c1 && c <= filter.c2 && r > last) last = r;
    }
    for (let r = filter.headerRow + 1; r <= last; r++) {
      const t = formatValue(sheet.cells.get(key(r, col)));
      set.set(t, (set.get(t) ?? 0) + 1);
    }
    return [...set.entries()].sort((a, b) => a[0].localeCompare(b[0], "vi", { numeric: true }));
  }, [sheet, filter, col]);
  const cur = filter.cols[col];
  const [checked, setChecked] = useState<Set<string>>(new Set(cur?.values ?? values.map((v) => v[0])));
  const [contains, setContains] = useState(cur?.contains ?? "");
  const [search, setSearch] = useState("");
  const shown = values.filter(([v]) => vnIncludes(v || "(Trống)", search));
  const title = formatValue(sheet.cells.get(key(filter.headerRow, col))) || colName(col);
  const left = Math.min(props.anchor.left, window.innerWidth - 290);
  return (
    <div className="xs-popover-backdrop" onMouseDown={(e) => e.target === e.currentTarget && props.onClose()}>
      <div className="xs-popover" style={{ left, top: props.anchor.bottom + 2 }} role="dialog" aria-label={`Lọc cột ${title}`} onKeyDown={(e) => e.key === "Escape" && props.onClose()}>
        <div className="xs-popover-title">Lọc “{title}”</div>
        <div className="xs-popover-row">
          <Button icon="sortAsc" onClick={() => props.onSort("asc")}>A → Z</Button>
          <Button icon="sortDesc" onClick={() => props.onSort("desc")}>Z → A</Button>
        </div>
        <label className="xs-popover-label">
          Chứa văn bản (có/không dấu)
          <input className="tk-input" value={contains} onChange={(e) => setContains(e.target.value)} placeholder="ví dụ: ha noi" />
        </label>
        <input className="tk-input" value={search} onChange={(e) => setSearch(e.target.value)} placeholder="Tìm giá trị…" aria-label="Tìm giá trị" autoFocus />
        <div className="xs-valuelist" role="group" aria-label="Giá trị">
          <label>
            <input type="checkbox" checked={checked.size === values.length} onChange={(e) => setChecked(new Set(e.target.checked ? values.map((v) => v[0]) : []))} /> (Chọn tất cả)
          </label>
          {shown.slice(0, 500).map(([v, n]) => (
            <label key={v}>
              <input
                type="checkbox"
                checked={checked.has(v)}
                onChange={(e) => {
                  const next = new Set(checked);
                  if (e.target.checked) next.add(v);
                  else next.delete(v);
                  setChecked(next);
                }}
              />{" "}
              {v || "(Trống)"} <span className="xs-muted">({n})</span>
            </label>
          ))}
          {shown.length > 500 && <div className="xs-muted">… còn {shown.length - 500} giá trị, hãy tìm để thu hẹp</div>}
        </div>
        <div className="xs-popover-row is-end">
          <Button onClick={() => props.onApply(null)}>Xóa lọc cột</Button>
          <Button
            variant="primary"
            onClick={() => props.onApply({ values: checked.size === values.length ? null : checked, contains })}
          >
            Áp dụng
          </Button>
        </div>
      </div>
    </div>
  );
}
