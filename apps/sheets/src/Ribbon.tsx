import { useRef, useState, type ReactNode } from "react";
import { Icon, orgOff, ToolButton } from "@taki/ui";
import type { BorderMode, CellStyle } from "@taki/xlsx-gateway";

export type RibbonTab = "home" | "insert" | "layout" | "formulas" | "data" | "view";
const TABS: { id: RibbonTab; label: string }[] = [
  { id: "home", label: "Trang đầu" },
  { id: "insert", label: "Chèn" },
  { id: "layout", label: "Bố cục" },
  { id: "formulas", label: "Công thức" },
  { id: "data", label: "Dữ liệu" },
  { id: "view", label: "Xem" },
];

export type Act =
  | { a: "undo" | "redo" | "cut" | "copy" | "paste" | "painter" | "bold" | "italic" | "underline" | "wrap" | "merge" | "fontUp" | "fontDown" | "decInc" | "decDec" | "thousands" | "vnd" | "percent" }
  | { a: "font"; v: string }
  | { a: "size"; v: number }
  | { a: "fill" | "color"; v: string | null }
  | { a: "align"; v: "left" | "center" | "right" }
  | { a: "valign"; v: "top" | "middle" | "bottom" }
  | { a: "numfmt"; v: string }
  | { a: "convertType"; v: "text" | "number" }
  | { a: "insRowAbove" | "insRowBelow" | "insColLeft" | "insColRight" | "delRow" | "delCol" | "clear" }
  | { a: "colWidth" | "rowHeight" }
  | { a: "landscape"; v: boolean }
  | { a: "printArea"; v: "sheet" | "selection" }
  | { a: "autosum" | "recalc" }
  | { a: "insertFn"; v: string }
  | { a: "importCsv" | "sortAsc" | "sortDesc" | "sortDialog" | "filter" | "clearFilter" | "exportCsv" }
  | { a: "freeze"; v: "row" | "col" | "sel" | "none" }
  | { a: "zoom"; v: number }
  | { a: "grid" | "formulaBar" }
  | { a: "border"; v: BorderMode }
  | { a: "pivot" | "pivotRefresh" }
  | { a: "aiBatch" }
  | { a: "condFormat" | "formatTable" | "insertChart" | "analysis" | "names" | "trace" | "textToCols" | "removeDups" | "validation" | "trimText" | "joinCols" | "errorRows" };

export interface RibbonState {
  style: CellStyle;
  numFmtKey: string;
  readOnly: boolean;
  canUndo: boolean;
  canRedo: boolean;
  filterOn: boolean;
  frozen: boolean;
  zoom: number;
  showGrid: boolean;
  showFormulaBar: boolean;
  painter: boolean;
  landscape: boolean;
  printArea: "sheet" | "selection";
  merged: boolean;
  stale: number;
  analysisOn: boolean;
}

const BORDERS: { v: BorderMode; label: string }[] = [
  { v: "all", label: "Tất cả viền" },
  { v: "outer", label: "Viền ngoài" },
  { v: "thickOuter", label: "Viền ngoài đậm" },
  { v: "bottom", label: "Viền dưới" },
  { v: "bottomThick", label: "Viền dưới đậm" },
  { v: "none", label: "Không viền" },
];

function BorderPick({ disabled, onPick }: { disabled?: boolean; onPick(v: BorderMode): void }) {
  const [open, setOpen] = useState(false);
  return (
    <div className="xs-dd">
      <button type="button" className="tk-tool" aria-label="Kẻ viền" title="Kẻ viền" disabled={disabled} aria-expanded={open} aria-haspopup="menu" onClick={() => setOpen(!open)}>
        <Icon name="table" size={16} /><span className="xs-caret">▾</span>
      </button>
      {open && (
        <div className="xs-ddmenu xs-menu" role="menu" onMouseLeave={() => setOpen(false)}>
          {BORDERS.map((b) => (
            <button key={b.v} type="button" role="menuitem" className="xs-menuitem" onClick={() => { onPick(b.v); setOpen(false); }}>
              <span className={`xs-bicon is-${b.v}`} aria-hidden="true" /> {b.label}
            </button>
          ))}
        </div>
      )}
    </div>
  );
}

const P1 = "Thuộc bản nâng cao (P1), chưa có trong bản này";
const FONTS = ["Calibri", "Arial", "Times New Roman", "Segoe UI", "Roboto", "Tahoma", "Cambria", "Courier New"];
const SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36];
const PALETTE = ["#000000", "#595959", "#C00000", "#E36C09", "#FFC000", "#00B050", "#0070C0", "#7030A0", "#FFFFFF", "#F2F2F2", "#FCE4D6", "#FFF2CC", "#E2EFDA", "#DDEBF7", "#E4DFEC", "#FF0000"];
export const FORMAT_OPTIONS: { key: string; label: string; fmt?: string }[] = [
  { key: "general", label: "Chung" },
  { key: "number", label: "Số (1.234)", fmt: "#,##0" },
  { key: "number2", label: "Số (1.234,56)", fmt: "#,##0.00" },
  { key: "vnd", label: "Tiền tệ (VND)", fmt: '#,##0 "₫"' },
  { key: "percent", label: "Phần trăm", fmt: "0%" },
  { key: "date", label: "Ngày (dd/mm/yyyy)", fmt: "dd/mm/yyyy" },
  { key: "datetime", label: "Ngày giờ", fmt: "dd/mm/yyyy hh:mm" },
  { key: "text", label: "Văn bản (@)", fmt: "@" },
  { key: "custom", label: "Tùy chỉnh" },
];

function ColorPick({ label, icon, value, onPick, disabled }: { label: string; icon: string; value?: string; onPick(v: string | null): void; disabled?: boolean }) {
  const [open, setOpen] = useState(false);
  const ref = useRef<HTMLDivElement>(null);
  return (
    <div className="xs-dd" ref={ref}>
      <button type="button" className="tk-tool xs-colorbtn" aria-label={label} title={label} disabled={disabled} aria-expanded={open} onClick={() => setOpen(!open)}>
        <Icon name={icon} size={16} />
        <span className="xs-colorbar" style={{ background: value ?? (icon === "color" ? "#000" : "transparent") }} />
        <span className="xs-caret">▾</span>
      </button>
      {open && (
        <div className="xs-ddmenu xs-palette" role="menu" onMouseLeave={() => setOpen(false)}>
          {PALETTE.map((c) => (
            <button key={c} type="button" className="xs-swatch" style={{ background: c }} aria-label={c} title={c} onClick={() => { onPick(c); setOpen(false); }} />
          ))}
          <button type="button" className="tk-btn tk-btn-ghost xs-nocolor" onClick={() => { onPick(null); setOpen(false); }}>
            {icon === "color" ? "Tự động" : "Không tô"}
          </button>
        </div>
      )}
    </div>
  );
}

function Group({ label, children }: { label: string; children: ReactNode }) {
  return (
    <div className="xs-rgroup" role="group" aria-label={label}>
      <div className="xs-rgroup-items">{children}</div>
      <div className="xs-rgroup-label">{label}</div>
    </div>
  );
}

function TB({ label, onClick, disabled, title, children, active }: { label: string; onClick?: () => void; disabled?: boolean; title?: string; children: ReactNode; active?: boolean }) {
  return (
    <button type="button" className={`xs-textbtn${active ? " is-active" : ""}`} onClick={onClick} disabled={disabled} title={title ?? label} aria-label={label} aria-pressed={active}>
      {children}
    </button>
  );
}

export function Ribbon({ s, act, tab, setTab }: { s: RibbonState; act(a: Act): void; tab: RibbonTab; setTab(t: RibbonTab): void }) {
  const ro = s.readOnly;
  const st = s.style;
  return (
    <div className="xs-ribbon">
      <div className="xs-tabs" role="tablist" aria-label="Thanh lệnh bảng tính">
        <div className="xs-undo">
          <ToolButton icon="undo" label="Hoàn tác" shortcut="Ctrl+Z" disabled={!s.canUndo} onClick={() => act({ a: "undo" })} />
          <ToolButton icon="redo" label="Làm lại" shortcut="Ctrl+Y" disabled={!s.canRedo} onClick={() => act({ a: "redo" })} />
        </div>
        {TABS.map((t) => (
          <button key={t.id} type="button" role="tab" aria-selected={tab === t.id} className={`xs-tab${tab === t.id ? " is-active" : ""}`} onClick={() => setTab(t.id)}>
            {t.label}
          </button>
        ))}
      </div>
      <div className="xs-rbody" role="tabpanel">
        {tab === "home" && (
          <>
            <Group label="Bộ nhớ tạm">
              <TB label="Dán" disabled={ro} onClick={() => act({ a: "paste" })}>
                <Icon name="copy" size={16} /> Dán
              </TB>
              <ToolButton icon="close" label="Cắt" shortcut="Ctrl+X" disabled={ro} onClick={() => act({ a: "cut" })} />
              <ToolButton icon="copy" label="Sao chép" shortcut="Ctrl+C" onClick={() => act({ a: "copy" })} />
              <ToolButton icon="pen" label="Sao chép định dạng (chọn ô rồi chọn vùng đích)" active={s.painter} disabled={ro} onClick={() => act({ a: "painter" })} />
            </Group>
            <Group label="Phông chữ">
              <select className="tk-select xs-font" aria-label="Phông chữ" disabled={ro} value={st.font ?? "Calibri"} onChange={(e) => act({ a: "font", v: e.target.value })}>
                {[...new Set([st.font ?? "Calibri", ...FONTS])].map((f) => (
                  <option key={f}>{f}</option>
                ))}
              </select>
              <select className="tk-select xs-size" aria-label="Cỡ chữ" disabled={ro} value={st.fontSize ?? 11} onChange={(e) => act({ a: "size", v: Number(e.target.value) })}>
                {[...new Set([st.fontSize ?? 11, ...SIZES])].sort((a, b) => a - b).map((n) => (
                  <option key={n} value={n}>{n}</option>
                ))}
              </select>
              <TB label="Tăng cỡ chữ" disabled={ro} onClick={() => act({ a: "fontUp" })}>A<sup>+</sup></TB>
              <TB label="Giảm cỡ chữ" disabled={ro} onClick={() => act({ a: "fontDown" })}>A<sup>−</sup></TB>
              <ToolButton icon="bold" label="Đậm" shortcut="Ctrl+B" active={!!st.bold} disabled={ro} onClick={() => act({ a: "bold" })} />
              <ToolButton icon="italic" label="Nghiêng" shortcut="Ctrl+I" active={!!st.italic} disabled={ro} onClick={() => act({ a: "italic" })} />
              <ToolButton icon="underline" label="Gạch chân" shortcut="Ctrl+U" active={!!st.underline} disabled={ro} onClick={() => act({ a: "underline" })} />
              <BorderPick disabled={ro} onPick={(v) => act({ a: "border", v })} />
              <ColorPick label="Màu tô" icon="highlight" value={st.fill} disabled={ro} onPick={(v) => act({ a: "fill", v })} />
              <ColorPick label="Màu chữ" icon="color" value={st.color} disabled={ro} onPick={(v) => act({ a: "color", v })} />
            </Group>
            <Group label="Căn lề">
              <TB label="Căn trên" disabled={ro} active={st.valign === "top"} onClick={() => act({ a: "valign", v: "top" })}>⤒</TB>
              <TB label="Căn giữa dọc" disabled={ro} active={st.valign === "middle"} onClick={() => act({ a: "valign", v: "middle" })}>⇕</TB>
              <TB label="Căn dưới" disabled={ro} active={st.valign === "bottom"} onClick={() => act({ a: "valign", v: "bottom" })}>⤓</TB>
              <ToolButton icon="alignLeft" label="Căn trái" active={st.align === "left"} disabled={ro} onClick={() => act({ a: "align", v: "left" })} />
              <ToolButton icon="alignCenter" label="Căn giữa" active={st.align === "center"} disabled={ro} onClick={() => act({ a: "align", v: "center" })} />
              <ToolButton icon="alignRight" label="Căn phải" active={st.align === "right"} disabled={ro} onClick={() => act({ a: "align", v: "right" })} />
              <TB label="Ngắt dòng" disabled={ro} active={!!st.wrap} onClick={() => act({ a: "wrap" })}>Ngắt dòng</TB>
              <TB label={s.merged ? "Tách ô" : "Gộp ô và căn giữa"} disabled={ro} active={s.merged} onClick={() => act({ a: "merge" })}>
                <Icon name="merge" size={16} /> {s.merged ? "Tách ô" : "Gộp ô và căn giữa"}
              </TB>
            </Group>
            <Group label="Số">
              <select className="tk-select xs-numfmt" aria-label="Định dạng số" disabled={ro} value={s.numFmtKey} onChange={(e) => act({ a: "numfmt", v: e.target.value })}>
                {FORMAT_OPTIONS.map((o) => (
                  <option key={o.key} value={o.key} disabled={o.key === "custom"}>{o.label}</option>
                ))}
              </select>
              <TB label="Định dạng tiền VND" disabled={ro} onClick={() => act({ a: "vnd" })}>₫</TB>
              <TB label="Định dạng phần trăm" disabled={ro} onClick={() => act({ a: "percent" })}>%</TB>
              <TB label="Dấu phân cách hàng nghìn" disabled={ro} onClick={() => act({ a: "thousands" })}>,</TB>
              <TB label="Tăng số chữ số thập phân" disabled={ro} onClick={() => act({ a: "decInc" })}>.0</TB>
              <TB label="Giảm số chữ số thập phân" disabled={ro} onClick={() => act({ a: "decDec" })}>.00</TB>
            </Group>
            <Group label="Kiểu">
              <TB label="Định dạng có điều kiện" disabled={ro} onClick={() => act({ a: "condFormat" })}>Định dạng có điều kiện</TB>
              <TB label="Định dạng dưới dạng bảng" disabled={ro} onClick={() => act({ a: "formatTable" })}>Định dạng dưới dạng bảng</TB>
            </Group>
            <Group label="Ô">
              <TB label="Chèn hàng phía trên" disabled={ro} onClick={() => act({ a: "insRowAbove" })}>Chèn</TB>
              <TB label="Xóa hàng đang chọn" disabled={ro} onClick={() => act({ a: "delRow" })}>Xóa</TB>
              <TB label="Xóa nội dung" disabled={ro} onClick={() => act({ a: "clear" })}>Xóa nội dung</TB>
            </Group>
          </>
        )}
        {tab === "insert" && (
          <>
            <Group label="Hàng">
              <TB label="Chèn hàng phía trên" disabled={ro} onClick={() => act({ a: "insRowAbove" })}>Chèn hàng trên</TB>
              <TB label="Chèn hàng phía dưới" disabled={ro} onClick={() => act({ a: "insRowBelow" })}>Chèn hàng dưới</TB>
              <TB label="Xóa hàng" disabled={ro} onClick={() => act({ a: "delRow" })}>Xóa hàng</TB>
            </Group>
            <Group label="Cột">
              <TB label="Chèn cột bên trái" disabled={ro} onClick={() => act({ a: "insColLeft" })}>Chèn cột trái</TB>
              <TB label="Chèn cột bên phải" disabled={ro} onClick={() => act({ a: "insColRight" })}>Chèn cột phải</TB>
              <TB label="Xóa cột" disabled={ro} onClick={() => act({ a: "delCol" })}>Xóa cột</TB>
            </Group>
            <Group label="Đối tượng">
              <TB label="Ảnh" disabled title={`Chèn ảnh — ${P1}`}><Icon name="image" size={16} /> Ảnh</TB>
              <TB label="Biểu đồ" active={s.analysisOn} disabled={!!orgOff("XLS-07")} title={orgOff("XLS-07")} onClick={() => act({ a: "insertChart" })}><Icon name="sheet" size={16} /> Biểu đồ</TB>
              <TB label="PivotTable — tạo hoặc sửa bảng tổng hợp" disabled={ro || !!orgOff("XLS-10")} title={orgOff("XLS-10") ?? "Tạo PivotTable từ vùng dữ liệu (hoặc sửa PivotTable tại ô đang chọn)"} onClick={() => act({ a: "pivot" })}>PivotTable</TB>
            </Group>
          </>
        )}
        {tab === "layout" && (
          <>
            <Group label="Kích thước">
              <TB label="Độ rộng cột" disabled={ro} onClick={() => act({ a: "colWidth" })}>Độ rộng cột…</TB>
              <TB label="Chiều cao hàng" disabled={ro} onClick={() => act({ a: "rowHeight" })}>Chiều cao hàng…</TB>
            </Group>
            <Group label="Thiết lập trang (xuất PDF)">
              <TB label="Hướng dọc" active={!s.landscape} onClick={() => act({ a: "landscape", v: false })}>Dọc</TB>
              <TB label="Hướng ngang" active={s.landscape} onClick={() => act({ a: "landscape", v: true })}>Ngang</TB>
              <TB label="In cả trang tính" active={s.printArea === "sheet"} onClick={() => act({ a: "printArea", v: "sheet" })}>Cả trang tính</TB>
              <TB label="In vùng chọn" active={s.printArea === "selection"} onClick={() => act({ a: "printArea", v: "selection" })}>Vùng chọn</TB>
            </Group>
          </>
        )}
        {tab === "formulas" && (
          <>
            <Group label="Hàm">
              <TB label="Tự động tính tổng" disabled={ro} onClick={() => act({ a: "autosum" })}>
                <Icon name="sum" size={16} /> Tổng tự động
              </TB>
              {["SUM", "AVERAGE", "COUNT", "IF", "SUMIF", "SUMIFS", "COUNTIF", "VLOOKUP", "INDEX", "MATCH", "ROUND", "MAX", "MIN"].map((f) => (
                <TB key={f} label={`Chèn hàm ${f}`} disabled={ro} onClick={() => act({ a: "insertFn", v: f })}>{f}</TB>
              ))}
            </Group>
            <Group label="Tính toán">
              <TB label="Tính lại toàn bộ" onClick={() => act({ a: "recalc" })}>Tính lại</TB>
              {s.stale > 0 && <span className="xs-muted" title="Hàm chưa hỗ trợ: đang hiển thị giá trị đã lưu trong tệp">{s.stale} ô chưa tính lại</span>}
            </Group>
            <Group label="Kiểm tra">
              <TB label="Quản lý tên" onClick={() => act({ a: "names" })}>Quản lý tên</TB>
              <TB label="Truy vết công thức, lỗi và liên kết ngoài" onClick={() => act({ a: "trace" })}>Truy vết</TB>
            </Group>
          </>
        )}
        {tab === "data" && (
          <>
            <Group label="Lấy dữ liệu">
              <TB label="Nhập CSV" disabled={ro} onClick={() => act({ a: "importCsv" })}><Icon name="folder" size={16} /> Nhập CSV</TB>
              <TB label="Xuất CSV trang tính này" onClick={() => act({ a: "exportCsv" })}><Icon name="export" size={16} /> Xuất CSV</TB>
            </Group>
            <Group label="Trợ lý">
              <TB label="AI hàng loạt — chạy một yêu cầu AI cho từng dòng của vùng chọn, ghi kết quả vào một cột" disabled={ro || !!orgOff("AG-07")} title={orgOff("AG-07") ?? "Phân loại, chuẩn hóa, dịch… từng dòng — duyệt từng dòng trước khi ghi"} onClick={() => act({ a: "aiBatch" })}><Icon name="spark" size={16} /> AI hàng loạt</TB>
            </Group>
            <Group label="Sắp xếp & lọc">
              <ToolButton icon="sortAsc" label="Sắp xếp A → Z" disabled={ro} onClick={() => act({ a: "sortAsc" })} />
              <ToolButton icon="sortDesc" label="Sắp xếp Z → A" disabled={ro} onClick={() => act({ a: "sortDesc" })} />
              <TB label="Sắp xếp tùy chỉnh" disabled={ro} onClick={() => act({ a: "sortDialog" })}>Sắp xếp…</TB>
              <TB label={s.filterOn ? "Tắt bộ lọc" : "Bật bộ lọc"} active={s.filterOn} onClick={() => act({ a: "filter" })}><Icon name="filter" size={16} /> Lọc</TB>
              <TB label="Xóa mọi điều kiện lọc" disabled={!s.filterOn} onClick={() => act({ a: "clearFilter" })}>Xóa lọc</TB>
            </Group>
            <Group label="Công cụ dữ liệu">
              <TB label="Văn bản thành cột" disabled={ro} onClick={() => act({ a: "textToCols" })}>Văn bản thành cột</TB>
              <TB label="Loại bỏ trùng" disabled={ro} onClick={() => act({ a: "removeDups" })}>Loại bỏ trùng</TB>
              <TB label="Xác thực dữ liệu" disabled={ro} onClick={() => act({ a: "validation" })}>Xác thực dữ liệu</TB>
              <TB label="Chuẩn hóa văn bản (bỏ khoảng trắng thừa, chuẩn Unicode NFC)" disabled={ro} onClick={() => act({ a: "trimText" })}>Chuẩn hóa</TB>
              <TB label="Ghép cột thành khóa" disabled={ro} onClick={() => act({ a: "joinCols" })}>Ghép cột</TB>
              <TB label="Tìm dòng lỗi" onClick={() => act({ a: "errorRows" })}>Dòng lỗi</TB>
              <TB label="Làm mới mọi PivotTable" disabled={ro || !!orgOff("XLS-10")} title={orgOff("XLS-10")} onClick={() => act({ a: "pivotRefresh" })}>Làm mới PivotTable</TB>
              <TB label="Chuyển kiểu sang Văn bản" disabled={ro} onClick={() => act({ a: "convertType", v: "text" })}>→ Văn bản</TB>
              <TB label="Chuyển kiểu sang Số" disabled={ro} onClick={() => act({ a: "convertType", v: "number" })}>→ Số</TB>
            </Group>
          </>
        )}
        {tab === "view" && (
          <>
            <Group label="Cố định">
              <TB label="Cố định hàng đầu" disabled={ro} onClick={() => act({ a: "freeze", v: "row" })}>Hàng đầu</TB>
              <TB label="Cố định cột đầu" disabled={ro} onClick={() => act({ a: "freeze", v: "col" })}>Cột đầu</TB>
              <TB label="Cố định tại ô đang chọn" disabled={ro} onClick={() => act({ a: "freeze", v: "sel" })}>Tại ô chọn</TB>
              <TB label="Bỏ cố định" disabled={ro || !s.frozen} onClick={() => act({ a: "freeze", v: "none" })}>Bỏ cố định</TB>
            </Group>
            <Group label="Hiển thị">
              <label className="xs-check"><input type="checkbox" checked={s.showGrid} onChange={() => act({ a: "grid" })} /> Đường lưới</label>
              <label className="xs-check"><input type="checkbox" checked={s.showFormulaBar} onChange={() => act({ a: "formulaBar" })} /> Thanh công thức</label>
            </Group>
            <Group label="Phân tích">
              <TB label="Bảng Phân tích (biểu đồ, tóm tắt, thống kê)" active={s.analysisOn} onClick={() => act({ a: "analysis" })}>Phân tích</TB>
            </Group>
            <Group label="Thu phóng">
              <select className="tk-select" aria-label="Thu phóng" value={s.zoom} onChange={(e) => act({ a: "zoom", v: Number(e.target.value) })}>
                {[0.5, 0.75, 0.9, 1, 1.1, 1.25, 1.5, 2].map((z) => (
                  <option key={z} value={z}>{Math.round(z * 100)}%</option>
                ))}
              </select>
            </Group>
          </>
        )}
      </div>
    </div>
  );
}
