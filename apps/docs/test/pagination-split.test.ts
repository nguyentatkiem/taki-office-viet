// @vitest-environment happy-dom
/** Tách đoạn theo dòng / bảng theo hàng trên màn hình soạn: phần tính điểm ngắt (thuần) + phần đệm không vào tài liệu. */
import { Editor } from "@tiptap/core";
import StarterKit from "@tiptap/starter-kit";
import { Table } from "@tiptap/extension-table";
import { TableRow } from "@tiptap/extension-table-row";
import { TableCell } from "@tiptap/extension-table-cell";
import { TableHeader } from "@tiptap/extension-table-header";
import { undo } from "@tiptap/pm/history";
import { afterEach, describe, expect, it } from "vitest";
import { groupLines, lineBoxes, MIN_WIDOW, pageLabels, paginationKey, Pagination, planSplit, sameSpacers, type Pager, type Part, type Spacer } from "../src/pagination";
import { NoteEditsAttr, NoteRef } from "../src/extensions";

/** Trang 1000 px, lề 100/100 → vùng nội dung [100, 900] trang 0, [1100, 1900] trang 1… */
const G = { PH: 1000, mt: 100, mb: 100 };
const lines = (n: number, lh = 20, notes: Record<number, string[]> = {}): Part[] => Array.from({ length: n }, (_, i) => ({ top: i * lh, bottom: (i + 1) * lh, notes: notes[i] ?? [] }));

/** Bộ xếp chú thích giả: mỗi chú thích cao `nh` px, đường phân cách 0. */
function fakePager(nh = 0) {
  const pages = new Map<number, string[]>();
  const entered: number[] = [];
  const pager: Pager = {
    need: (p, ids) => (pages.get(p)?.length ?? 0) * nh + ids.filter((x, i) => ids.indexOf(x) === i).length * nh,
    place: (p, ids) => pages.set(p, [...(pages.get(p) ?? []), ...ids]),
    enter: (p) => entered.push(p),
  };
  return { pager, pages, entered };
}

describe("planSplit — đoạn văn", () => {
  it("đoạn vắt qua cuối trang: các dòng vừa ở lại, phần còn lại sang đầu trang sau", () => {
    const { pager, entered } = fakePager();
    // Đỉnh 800, 10 dòng × 20 px → vừa 5 dòng (đến 900).
    const r = planSplit(lines(10), 200, 800, 0, G, pager, { kind: "lines", canMove: true })!;
    expect(r.breaks).toEqual([{ index: 5, gap: 1100 - 900, page: 1, rep: false }]);
    expect(r.page).toBe(1);
    expect(r.bottom).toBe(1100 + 100);
    expect(entered).toEqual([1]);
  });

  it("đoạn ngắn: chỉ vừa 1 dòng (mồ côi) → đẩy nguyên đoạn (null, không đổi pager)", () => {
    const { pager, pages, entered } = fakePager();
    expect(planSplit(lines(6), 120, 885, 0, G, pager, { kind: "lines", canMove: true })).toBeNull();
    expect(pages.size + entered.length).toBe(0);
  });

  it("góa: dòng cuối không đứng một mình ở trang sau (giữ ≥ 2 dòng)", () => {
    const { pager } = fakePager();
    // 6 dòng, vừa 5 → chỉ 1 dòng sang trang → lùi điểm ngắt còn 4.
    const r = planSplit(lines(6), 120, 800, 0, G, pager, { kind: "lines", canMove: true })!;
    expect(r.breaks[0].index).toBe(6 - MIN_WIDOW);
  });

  it("chạm vùng chú thích: vừa < 3 dòng → đẩy nguyên đoạn; vừa ≥ 3 dòng → tách (như PDF)", () => {
    // Dòng 0 có tham chiếu tới chú thích cao 50 px → vùng nội dung trang 0 còn tới 850.
    const notes = { 0: ["7"] };
    const a = fakePager(50);
    expect(planSplit(lines(8, 20, notes), 160, 800, 0, G, a.pager, { kind: "lines", canMove: true })).toBeNull();
    const b = fakePager(50);
    const r = planSplit(lines(8, 20, notes), 160, 780, 0, G, b.pager, { kind: "lines", canMove: true })!;
    expect(r.breaks[0].index).toBe(3);
    expect(b.pages.get(0)).toEqual(["7"]);
  });

  it("chú thích của dòng sang trang sau đi theo dòng đó", () => {
    const { pager, pages } = fakePager(30);
    const r = planSplit(lines(10, 20, { 1: ["1"], 8: ["2"] }), 200, 700, 0, G, pager, { kind: "lines", canMove: true })!;
    expect(r.breaks).toHaveLength(1);
    expect(pages.get(0)).toEqual(["1"]);
    expect(pages.get(1)).toEqual(["2"]);
    // Vùng chú thích trang 0 (30 px) không bị chữ chồng: dòng cuối trang 0 kết thúc ≤ 870.
    expect(700 + r.breaks[0].index * 20).toBeLessThanOrEqual(870);
  });

  it("đoạn đầu trang dài hơn một trang: tách nhiều lần, mỗi phần bắt đầu ở đầu trang", () => {
    const { pager } = fakePager();
    const r = planSplit(lines(100), 2000, 100, 0, G, pager, { kind: "lines", canMove: false })!;
    expect(r.breaks.map((b) => b.index)).toEqual([40, 80]);
    expect(r.breaks.map((b) => b.page)).toEqual([1, 2]);
    expect(r.page).toBe(2);
    expect(r.bottom).toBe(2100 + 400);
  });

  it("vừa hết trong trang: không tách", () => {
    const { pager, pages } = fakePager();
    const r = planSplit(lines(5, 20, { 2: ["3"] }), 100, 300, 0, G, pager, { kind: "lines", canMove: true })!;
    expect(r.breaks).toEqual([]);
    expect(pages.get(0)).toEqual(["3"]);
  });
});

describe("planSplit — bảng", () => {
  it("ngắt giữa các hàng; hàng tiêu đề lặp lại ở trang sau", () => {
    const { pager } = fakePager();
    const rows = lines(30, 40);
    const r = planSplit(rows, 1200, 300, 0, G, pager, { kind: "rows", canMove: true, headerRows: 1, repeat: 40 })!;
    // Vừa (900-300)/40 = 15 hàng → ngắt trước hàng 15; trang sau: tiêu đề 40 px rồi các hàng.
    expect(r.breaks[0]).toEqual({ index: 15, gap: 1100 - 900, page: 1, rep: true });
    // Trang 1: 1100 + 40 (tiêu đề) → còn 760 px = 19 hàng; ngắt trước hàng 34 > 30 → không ngắt nữa.
    expect(r.breaks).toHaveLength(1);
    expect(r.bottom).toBe(1140 + 15 * 40);
  });

  it("chỉ hàng tiêu đề vừa → đẩy nguyên bảng", () => {
    const { pager } = fakePager();
    expect(planSplit(lines(10, 40), 400, 850, 0, G, pager, { kind: "rows", canMove: true, headerRows: 1, repeat: 40 })).toBeNull();
  });
});

describe("đo dòng, nhãn mỗi trang", () => {
  it("groupLines gom mảnh cùng dòng, lineBoxes chia ranh giới giữa hai dòng", () => {
    const g = groupLines([
      { top: 3, bottom: 17 },
      { top: 4, bottom: 16 },
      { top: 23, bottom: 37 },
      { top: 43, bottom: 57 },
    ]);
    expect(g.map((x) => [x.top, x.bottom])).toEqual([
      [3, 17],
      [23, 37],
      [43, 57],
    ]);
    expect(lineBoxes(g, 61)).toEqual([
      { top: 0, bottom: 20 },
      { top: 20, bottom: 40 },
      { top: 40, bottom: 61 },
    ]);
  });

  it("pageLabels: đánh số lại từ 1 mỗi trang, dấu tùy chỉnh không chiếm số", () => {
    const l = pageLabels(["1", "2", "3", "4", "5"], { "1": 1, "2": 1, "3": 2, "4": 2, "5": 3 }, (n) => String(n), { "2": "*" });
    expect(l).toEqual({ "1": "1", "3": "1", "4": "2", "5": "1" });
  });

  it("sameSpacers so cả loại và hàng tiêu đề", () => {
    const a: Spacer[] = [{ pos: 5, h: 100, kind: "line" }];
    expect(sameSpacers(a, [{ pos: 5, h: 100.6, kind: "line" }])).toBe(true);
    expect(sameSpacers(a, [{ pos: 5, h: 100 }])).toBe(false);
    expect(sameSpacers([{ pos: 5, h: 10, kind: "row", rep: { pos: 2, h: 30 } }], [{ pos: 5, h: 10, kind: "row" }])).toBe(false);
  });
});

let editor: Editor | null = null;
afterEach(() => {
  editor?.destroy();
  editor = null;
});

describe("phần đệm không vào tài liệu", () => {
  it("phần đệm dòng/hàng/khối + nhãn: không đổi HTML, không vào hoàn tác, không phát update; gõ vẫn được", () => {
    editor = new Editor({
      extensions: [StarterKit, Table, TableRow, TableHeader, TableCell, NoteRef, NoteEditsAttr, Pagination],
      content:
        '<p>Doanh thu quý một của Công ty TNHH Ví Dụ tăng đều qua các tháng<span data-tk-opaque="fn:1" data-label="1">1</span> nhờ mở thêm chi nhánh.</p><table><tr><th><p>Mục</p></th><th><p>Số</p></th></tr><tr><td><p>A</p></td><td><p>1</p></td></tr><tr><td><p>B</p></td><td><p>2</p></td></tr></table><p>Hết.</p>',
    });
    const html = editor.getHTML();
    const text = editor.state.doc.textContent;
    let updates = 0;
    editor.on("update", () => updates++);
    // Vị trí: giữa đoạn (đầu chữ "nhờ"), trước hàng 3 của bảng (lặp tiêu đề), trước đoạn cuối.
    let mid = -1;
    let row3 = -1;
    let last = -1;
    let hdr = -1;
    let rows = 0;
    editor.state.doc.descendants((n, pos) => {
      if (n.isText && n.text!.includes("nhờ")) mid = pos + n.text!.indexOf("nhờ");
      if (n.type.name === "tableRow" && rows++ === 0) hdr = pos;
      if (n.type.name === "tableRow" && rows === 3) row3 = pos;
      if (n.type.name === "paragraph" && n.textContent === "Hết.") last = pos;
      return true;
    });
    const spacers: Spacer[] = [
      { pos: mid, h: 180, kind: "line" },
      { pos: row3, h: 120, kind: "row", rep: { pos: hdr, h: 30 } },
      { pos: last, h: 50 },
    ];
    editor.view.dispatch(editor.state.tr.setMeta(paginationKey, { spacers, labels: { "1": "a" } }).setMeta("addToHistory", false));
    const dom = editor.view.dom;
    // Dòng/hàng: phần tử đệm; khối: đệm trên của chính khối (không thêm phần tử).
    expect(dom.querySelectorAll(".dx-pgsp").length).toBe(2);
    const pad = dom.querySelector("p.dx-pgpad") as HTMLElement;
    expect(pad.textContent).toBe("Hết.");
    expect(pad.style.paddingTop).toBe("50px");
    const line = dom.querySelector("p .dx-pgsp.is-line") as HTMLElement;
    expect(line).not.toBeNull();
    expect(line.style.height).toBe("180px");
    const row = dom.querySelector("tr.dx-pgsp.is-row")!;
    expect(row.querySelector("table.dx-pgrep th")?.textContent).toBe("Mục");
    expect(dom.querySelector(".dx-noteref")?.textContent).toBe("a");
    expect(editor.getHTML()).toBe(html);
    expect(editor.state.doc.textContent).toBe(text);
    expect(updates).toBe(0);
    expect(undo(editor.state)).toBe(false);
    // Gõ trước phần đệm dòng: chữ vào tài liệu, phần đệm đi theo (ánh xạ), tài liệu không chứa phần đệm.
    editor.view.dispatch(editor.state.tr.insertText("X", mid));
    expect(updates).toBe(1);
    expect(editor.getHTML()).toContain("Xnhờ");
    expect(editor.getHTML()).not.toContain("dx-pgsp");
    expect(editor.getHTML()).not.toContain("dx-pgpad");
    const st = paginationKey.getState(editor.state)!;
    expect(st.spacers[0].pos).toBe(mid);
    expect(st.spacers[1].pos).toBe(row3 + 1);
    expect(st.spacers[1].rep?.pos).toBe(hdr + 1);
  });
});
