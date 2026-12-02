// Dán đối tượng sang bản trình chiếu khác: giữ diện mạo nguồn. Dữ liệu hư cấu.
import { describe, expect, it } from "vitest";
import { loadPptx, newDeck, newTable, savePptx, setTableStyle, type Shape, type TableStyleDef, type ThemeModel } from "@taki/pptx-engine";
import { adaptForDeck } from "../src/clipboard";

const T1: ThemeModel = { colors: { dk1: "000000", lt1: "FFFFFF", dk2: "44546A", lt2: "E7E6E6", accent1: "4472C4", accent2: "ED7D31", accent3: "A5A5A5", accent4: "FFC000", accent5: "5B9BD5", accent6: "70AD47", hlink: "0563C1", folHlink: "954F72" }, major: "Calibri Light", minor: "Calibri" };
const T2: ThemeModel = { ...T1, colors: { ...T1.colors, accent1: "2E7D32" } };
const CUSTOM: TableStyleDef = { id: "{0D1E2F30-AAAA-4BBB-8CCC-123456789ABC}", name: "Riêng", parts: { wholeTbl: { fill: { hex: "FFF8E1" } }, firstRow: { fill: { hex: "8E24AA" }, text: { hex: "FFFFFF" }, bold: true } } };

const tableShape = (t = newTable(3, 2, 2 * 914400, 3 * 370840, T1.colors)): Shape => ({ id: "t1", kind: "table", name: "Bảng", x: 0, y: 0, w: 2 * 914400, h: 3 * 370840, rot: 0, editable: true, table: t });

describe("adaptForDeck", () => {
  it("kiểu dựng sẵn, cùng theme: giữ tableStyleId", () => {
    const r = adaptForDeck([tableShape()], T1, { theme: T1, tableStyleIds: new Set() });
    expect(r.baked).toBe(0);
    expect(r.shapes[0].table!.styleInfo?.styleId).toBe("{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}");
  });

  it("theme đích khác: nướng màu tiêu đề theo theme nguồn", () => {
    const r = adaptForDeck([tableShape()], T1, { theme: T2, tableStyleIds: new Set() });
    expect(r.baked).toBe(1);
    const c = r.shapes[0].table!.rows[0].cells[0];
    expect(r.shapes[0].table!.styleInfo).toBeUndefined();
    expect(c.fill).toBe("4472C4");
    expect(c.paras[0].runs[0]).toMatchObject({ color: "FFFFFF", b: true });
  });

  it("kiểu tùy biến không có trong tệp đích: nướng; có trong tệp đích: giữ", () => {
    const t = setTableStyle(newTable(2, 2, 914400, 740000, T1.colors), { styleId: CUSTOM.id, def: CUSTOM }, T1.colors);
    expect(t.rows[0].cells[0].styleFill).toBe("8E24AA");
    const a = adaptForDeck([tableShape(t)], T1, { theme: T1, tableStyleIds: new Set() });
    expect(a.shapes[0].table!.rows[0].cells[0].fill).toBe("8E24AA");
    expect(a.shapes[0].table!.rows[1].cells[0].fill).toBe("FFF8E1");
    const b = adaptForDeck([tableShape(t)], T1, { theme: T1, tableStyleIds: new Set([CUSTOM.id]) });
    expect(b.shapes[0].table!.styleInfo?.styleId).toBe(CUSTOM.id);
  });

  it("video bị bỏ qua; ảnh và biểu đồ không giữ đường dẫn part của tệp nguồn", () => {
    const img: Shape = { id: "i", kind: "image", name: "Ảnh", x: 0, y: 0, w: 10, h: 10, rot: 0, editable: true, image: { dataUri: "data:image/png;base64,AAAA", target: "ppt/media/image9.png" } };
    const vid: Shape = { ...img, id: "v", kind: "media" as Shape["kind"], media: { kind: "video", target: "ppt/media/media1.mp4" } };
    const r = adaptForDeck([img, vid], T1, { theme: T1, tableStyleIds: new Set() });
    expect(r.skipped).toBe(1);
    expect(r.shapes).toHaveLength(1);
    expect(r.shapes[0].image).toEqual({ dataUri: "data:image/png;base64,AAAA" });
  });

  it("dán bảng đã nướng vào tệp mới, lưu và mở lại: nền/chữ giữ nguyên", async () => {
    const { deck, handle } = await loadPptx(await newDeck());
    const t = setTableStyle(newTable(2, 2, 914400, 740000, T1.colors), { styleId: CUSTOM.id, def: CUSTOM }, T1.colors);
    const r = adaptForDeck([tableShape(t)], T1, { theme: deck.theme, tableStyleIds: new Set() });
    deck.slides[0].shapes.push(r.shapes[0]);
    const re = await loadPptx(await savePptx(deck, handle));
    const nt = re.deck.slides[0].shapes.find((s) => s.kind === "table")!.table!;
    expect(nt.rows[0].cells[0].fill).toBe("8E24AA");
    expect(nt.rows[1].cells[1].fill).toBe("FFF8E1");
    expect(nt.rows[0].cells[0].paras[0].runs[0]).toMatchObject({ color: "FFFFFF", b: true });
  });
});

