import { useMemo, useState } from "react";
import { AI_BATCH_MAX_ITEMS, AiBatchPanel, type AiService } from "@taki/ui";
import { colIndex, colName, formatCellValue, key, type Range, type SheetModel } from "@taki/xlsx-gateway";

/**
 * AG-07 · AI hàng loạt cho bảng tính: mỗi DÒNG của vùng nguồn là một mục (các cột ghép bằng tab),
 * kết quả ghi vào một cột đích — áp dụng là MỘT bước hoàn tác.
 */
export interface SheetBatchRow {
  id: string;
  label: string;
  text: string;
  r: number;
}

export interface SheetBatchRowsOptions {
  /** Dòng đang ẩn (lọc, ẩn tay): không gửi, không ghi. Mặc định: các dòng `filterHidden` của trang. */
  skipRow?: (r: number) => boolean;
  /** Dừng sớm khi đã đủ số mục này (vùng chọn cả cột không làm treo giao diện). */
  maxRows?: number;
}

export function sheetBatchRows(sheet: SheetModel, range: Range, skipHeader: boolean, opts: SheetBatchRowsOptions = {}): SheetBatchRow[] {
  const rows: SheetBatchRow[] = [];
  const fh = new Set(sheet.filterHidden ?? []);
  const skip = opts.skipRow ?? ((r: number) => fh.has(r));
  const max = opts.maxRows ?? Infinity;
  // Vùng chọn cả cột (1 048 576 dòng): chỉ đi tới dòng cuối có dữ liệu.
  let last = range.r1;
  for (const k of sheet.cells.keys()) {
    const [r, c] = k.split(",").map(Number);
    if (r > last && r <= range.r2 && c >= range.c1 && c <= range.c2) last = r;
  }
  const r2 = Math.min(range.r2, last);
  for (let r = range.r1 + (skipHeader ? 1 : 0); r <= r2 && rows.length < max; r++) {
    if (skip(r)) continue;
    const parts: string[] = [];
    for (let c = range.c1; c <= range.c2; c++) {
      const cell = sheet.cells.get(key(r, c));
      const v = cell?.v;
      parts.push(v === null || v === undefined ? "" : formatCellValue(v, cell?.numFmt));
    }
    const text = parts.join("\t").replace(/\t+$/, "");
    rows.push({ id: `r${r}`, label: `Dòng ${r + 1}`, text, r });
  }
  return rows;
}

export function AiBatchSheet({
  ai,
  sheet,
  range,
  skipRow,
  onApply,
  onClose,
}: {
  ai: AiService;
  sheet: SheetModel;
  range: Range;
  /** Dòng đang ẩn (lọc/ẩn tay) lúc mở bảng. */
  skipRow?: (r: number) => boolean;
  /** Ghi kết quả vào cột `targetCol` cho các dòng đã chấp nhận; trả về số dòng bị bỏ qua (nguồn đã đổi). */
  onApply: (targetCol: number, accepted: { r: number; text: string; source: string }[]) => { skipped: number };
  onClose: () => void;
}) {
  const [skipHeader, setSkipHeader] = useState(false);
  const [target, setTarget] = useState(colName(range.c2 + 1));
  const tc = /^[A-Z]{1,3}$/i.test(target.trim()) ? colIndex(target.trim().toUpperCase()) : -1;
  // Danh sách mục KHÔNG phụ thuộc cột đích: gõ dở tên cột không xóa kết quả đã chạy.
  const rows = useMemo(() => sheetBatchRows(sheet, range, skipHeader, { skipRow, maxRows: AI_BATCH_MAX_ITEMS + 1 }), [sheet, range, skipHeader, skipRow]);
  const items = useMemo(() => rows.map(({ id, label, text }) => ({ id, label, text })), [rows]);
  const insideSource = tc >= range.c1 && tc <= range.c2;
  const filled = tc < 0 ? 0 : rows.filter((x) => sheet.cells.get(key(x.r, tc))?.v != null).length;
  const scope = `${colName(range.c1)}${range.r1 + 1}:${colName(range.c2)}${range.r2 + 1} → cột ${tc >= 0 ? colName(tc) : "?"}`;
  return (
    <div className="xs-aibatch">
      <div className="xs-aibatch-setup">
        <label>
          Ghi kết quả vào cột{" "}
          <input className="tk-input" style={{ width: 64 }} value={target} onChange={(e) => setTarget(e.target.value)} aria-label="Cột đích" />
        </label>
        <label>
          <input type="checkbox" checked={skipHeader} onChange={(e) => setSkipHeader(e.target.checked)} /> Dòng đầu là tiêu đề (không gửi)
        </label>
        {tc < 0 && <p className="ai-muted">Nhập tên cột đích (ví dụ C).</p>}
        {insideSource && <p className="ai-muted">Cột đích nằm trong vùng nguồn — chọn cột khác.</p>}
        {filled > 0 && !insideSource && <p className="ai-muted">{filled} ô ở cột đích đã có dữ liệu sẽ bị ghi đè (hoàn tác được).</p>}
      </div>
      <AiBatchPanel
        ai={ai}
        kind="table"
        scopeLabel={scope}
        items={items}
        applyBlocked={tc < 0 ? "Nhập tên cột đích (ví dụ C)." : insideSource ? "Cột đích nằm trong vùng nguồn — chọn cột khác." : undefined}
        tasks={["custom", "translate-en", "translate-vi", "fix"]}
        instructionPlaceholder="Yêu cầu cho TỪNG dòng, ví dụ: Phân loại thành Thu/Chi; Chuẩn hóa địa chỉ; Trích tỉnh/thành"
        onApply={(acc) => {
          const byId = new Map(rows.map((x) => [x.id, x]));
          return onApply(
            tc,
            acc.flatMap((a) => {
              const row = byId.get(a.id);
              return row ? [{ r: row.r, text: a.text.trim(), source: row.text }] : [];
            }),
          );
        }}
        onClose={onClose}
      />
    </div>
  );
}
