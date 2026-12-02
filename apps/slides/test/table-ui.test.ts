// @vitest-environment happy-dom
import { act, createElement, useRef, useState } from "react";
import { createRoot, type Root } from "react-dom/client";
import { afterEach, describe, expect, it } from "vitest";
import { mergeCells, newTable, type Para, type Shape, type TableModel } from "@taki/pptx-engine";
import { nextCell, stepCell, TableEdit, type TableSel } from "../src/TableEdit";

(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;

const txt = (t: TableModel, r: number, c: number) => t.rows[r].cells[c].paras.map((p) => p.runs.map((x) => x.text).join("")).join("\n");

interface Log {
  selectOpts: ({ focus?: boolean } | undefined)[];
  commits: { r: number; c: number; text: string }[];
  appended: number;
  table: TableModel;
  sel: TableSel;
}

function mount(table0: TableModel) {
  const log: Log = { selectOpts: [], commits: [], appended: 0, table: table0, sel: { id: "t", ar: -1, ac: -1, fr: -1, fc: -1, editing: false } };
  function Harness() {
    const [table, setTable] = useState(table0);
    const [sel, setSel] = useState<TableSel>(log.sel);
    const editorRef = useRef<HTMLDivElement | null>(null);
    log.table = table;
    log.sel = sel;
    const shape: Shape = { id: "t", kind: "table", name: "Bảng", x: 0, y: 0, w: table.cols.reduce((a, b) => a + b, 0), h: table.rows.reduce((a, r) => a + r.h, 0), rot: 0, editable: true, table };
    return createElement(TableEdit, {
      shape,
      sel,
      zoom: 1,
      readOnly: false,
      editorRef,
      onSelect: (n: TableSel, opts?: { focus?: boolean }) => {
        log.selectOpts.push(opts);
        setSel(n);
      },
      onCellText: (r: number, c: number, paras: Para[]) => {
        log.commits.push({ r, c, text: paras.map((p) => p.runs.map((x) => x.text).join("")).join("\n") });
        setTable((t) => ({ ...t, rows: t.rows.map((row, ri) => (ri !== r ? row : { ...row, cells: row.cells.map((cell, ci) => (ci === c ? { ...cell, paras } : cell)) })) }));
      },
      onResize: () => undefined,
      onAppendRow: () => {
        log.appended++;
      },
    });
  }
  const container = document.createElement("div");
  document.body.appendChild(container);
  const root: Root = createRoot(container);
  act(() => root.render(createElement(Harness)));
  return { container, root, log };
}

let cleanup: (() => void) | null = null;
afterEach(() => {
  cleanup?.();
  cleanup = null;
});

const td = (c: HTMLElement, r: number, col: number) => c.querySelector(`td[data-r="${r}"][data-c="${col}"]`) as HTMLElement;
const down = (el: HTMLElement, shift = false) => el.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, button: 0, shiftKey: shift }));
const key = (el: HTMLElement, k: string, extra: KeyboardEventInit = {}) => el.dispatchEvent(new KeyboardEvent("keydown", { key: k, bubbles: true, cancelable: true, ...extra }));

describe("Bảng — điều hướng ô (thuần)", () => {
  const t = mergeCells(newTable(3, 3, 300, 30), { r0: 0, c0: 0, r1: 0, c1: 1 });
  it("Tab bỏ qua ô bị gộp, dừng ở ô cuối", () => {
    expect(nextCell(t, 0, 0, 1)).toEqual({ r: 0, c: 2 });
    expect(nextCell(t, 0, 2, -1)).toEqual({ r: 0, c: 0 });
    expect(nextCell(t, 2, 2, 1)).toBeNull();
  });
  it("mũi tên nhảy qua trọn ô gộp và về ô neo", () => {
    expect(stepCell(t, 0, 0, 0, 1)).toEqual({ r: 0, c: 2 });
    expect(stepCell(t, 1, 1, -1, 0)).toEqual({ r: 0, c: 0 });
    expect(stepCell(t, 2, 0, 1, 0)).toEqual({ r: 2, c: 0 });
  });
});

describe("Bảng — giao diện sửa ô", () => {
  it("nhấp chọn ô, Shift+nhấp mở rộng vùng chọn", () => {
    const m = mount(newTable(3, 3, 3 * 914400, 3 * 370840));
    cleanup = () => act(() => m.root.unmount());
    act(() => void down(td(m.container, 0, 0)));
    expect(td(m.container, 0, 0).className).toContain("is-cell-sel");
    act(() => void down(td(m.container, 1, 2), true));
    expect(m.container.querySelectorAll("td.is-cell-sel").length).toBe(6);
    expect(m.log.sel).toMatchObject({ ar: 0, ac: 0, fr: 1, fc: 2, editing: false });
  });

  it("nhấp đúp để gõ; Tab ghi ô và sang ô kế (một bước hoàn tác mỗi ô); Esc thoát", () => {
    const m = mount(newTable(2, 2, 2 * 914400, 2 * 370840));
    cleanup = () => act(() => m.root.unmount());
    act(() => void td(m.container, 0, 0).dispatchEvent(new MouseEvent("dblclick", { bubbles: true })));
    let ed = m.container.querySelector(".ps-cell-edit") as HTMLElement;
    expect(ed).toBeTruthy();
    expect(ed.getAttribute("contenteditable")).toBe("true");
    ed.querySelector("div")!.textContent = "Doanh thu";
    act(() => void key(ed, "Tab"));
    expect(m.log.commits).toEqual([{ r: 0, c: 0, text: "Doanh thu" }]);
    expect(m.log.sel).toMatchObject({ fr: 0, fc: 1, editing: true });
    ed = m.container.querySelector(".ps-cell-edit") as HTMLElement;
    ed.querySelector("div")!.textContent = "Quý 1";
    act(() => void key(ed, "Escape"));
    expect(m.log.commits[1]).toEqual({ r: 0, c: 1, text: "Quý 1" });
    expect(m.log.sel.editing).toBe(false);
    expect(m.container.querySelector(".ps-cell-edit")).toBeNull();
    expect(txt(m.log.table, 0, 0)).toBe("Doanh thu");
  });

  it("không ghi khi không đổi chữ (không đánh dấu thay đổi giả)", () => {
    const m = mount(newTable(2, 2, 2 * 914400, 2 * 370840));
    cleanup = () => act(() => m.root.unmount());
    act(() => void td(m.container, 1, 1).dispatchEvent(new MouseEvent("dblclick", { bubbles: true })));
    const ed = m.container.querySelector(".ps-cell-edit") as HTMLElement;
    act(() => void key(ed, "Escape"));
    expect(m.log.commits).toEqual([]);
  });

  it("đang soạn bằng bộ gõ (isComposing): Tab/Esc không bị xử lý", () => {
    const m = mount(newTable(2, 2, 2 * 914400, 2 * 370840));
    cleanup = () => act(() => m.root.unmount());
    act(() => void td(m.container, 0, 0).dispatchEvent(new MouseEvent("dblclick", { bubbles: true })));
    const ed = m.container.querySelector(".ps-cell-edit") as HTMLElement;
    act(() => void key(ed, "Tab", { isComposing: true }));
    act(() => void key(ed, "Escape", { isComposing: true }));
    expect(m.log.sel).toMatchObject({ fr: 0, fc: 0, editing: true });
  });

  it("ô tiêu đề đậm theo kiểu bảng: mở rồi đóng không ghi gì (không chèn b=true vào run)", () => {
    const t = newTable(2, 2, 2 * 914400, 2 * 370840);
    for (const c of t.rows[0].cells) {
      c.paras = [{ runs: [{ text: "Tiêu đề", sz: 18 }] }];
      c.styleBold = true;
      c.styleColor = "FFFFFF";
      delete c.fill;
    }
    const m = mount(t);
    cleanup = () => act(() => m.root.unmount());
    act(() => void td(m.container, 0, 0).dispatchEvent(new MouseEvent("dblclick", { bubbles: true })));
    const ed = m.container.querySelector(".ps-cell-edit") as HTMLElement;
    expect(ed.innerHTML).not.toContain('"b":true');
    act(() => void key(ed, "Escape"));
    expect(m.log.commits).toEqual([]);
  });

  it("rời ô sang điều khiển khác ngoài bảng: thoát sửa nhưng không kéo tiêu điểm về khung slide", () => {
    const m = mount(newTable(2, 2, 2 * 914400, 2 * 370840));
    const outside = document.createElement("textarea");
    document.body.appendChild(outside);
    cleanup = () => {
      act(() => m.root.unmount());
      outside.remove();
    };
    act(() => void td(m.container, 0, 0).dispatchEvent(new MouseEvent("dblclick", { bubbles: true })));
    const ed = m.container.querySelector(".ps-cell-edit") as HTMLElement;
    act(() => void ed.dispatchEvent(new FocusEvent("focusout", { bubbles: true, relatedTarget: outside })));
    expect(m.log.sel.editing).toBe(false);
    expect(m.log.selectOpts[m.log.selectOpts.length - 1]).toEqual({ focus: false });
  });

  it("Tab ở ô cuối thêm hàng mới", () => {
    const m = mount(newTable(1, 2, 2 * 914400, 370840));
    cleanup = () => act(() => m.root.unmount());
    act(() => void td(m.container, 0, 1).dispatchEvent(new MouseEvent("dblclick", { bubbles: true })));
    const ed = m.container.querySelector(".ps-cell-edit") as HTMLElement;
    act(() => void key(ed, "Tab"));
    expect(m.log.appended).toBe(1);
  });

  it("ô gộp hiển thị một ô với colSpan/rowSpan", () => {
    const m = mount(mergeCells(newTable(3, 3, 3 * 914400, 3 * 370840), { r0: 0, c0: 0, r1: 1, c1: 1 }));
    cleanup = () => act(() => m.root.unmount());
    const a = td(m.container, 0, 0);
    expect(a.getAttribute("colspan")).toBe("2");
    expect(a.getAttribute("rowspan")).toBe("2");
    expect(td(m.container, 1, 1)).toBeNull();
    expect(m.container.querySelectorAll("td").length).toBe(6);
  });
});
