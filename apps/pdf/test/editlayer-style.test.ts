// Hộp "Sửa chữ đã thêm" phải mang đúng phông/cỡ/căn lề của chữ đã thêm NGAY lần vẽ đầu (trước khi effect nào chạy):
// lớp sửa được dựng lại sau mỗi thay đổi; nếu kiểu chữ chỉ được nạp trong useEffect thì bấm lưu sớm sẽ ghi phông mặc định.
// renderToStaticMarkup không chạy effect → mô phỏng đúng khoảnh khắc đó.
import { createElement } from "react";
import { renderToStaticMarkup } from "react-dom/server";
import { describe, expect, it } from "vitest";
import { EditLayer, type EditLayerProps } from "../src/EditLayer";

const noop = () => undefined;
const props = (over: Partial<EditLayerProps> = {}): EditLayerProps =>
  ({
    objects: {
      runs: [],
      images: [],
      added: [{ id: 7, kind: "text", box: { x0: 100, y0: 100, x1: 300, y1: 130 }, text: "Ghi chú: Đã duyệt", font: "mono", size: 11, color: [0.8, 0, 0], align: "center" }],
      contentHash: "x",
      formXObjects: 0,
    },
    selected: { kind: "added", id: 7 },
    readOnly: false,
    busy: false,
    adding: null,
    cssRect: (b) => ({ left: b.x0, top: b.y0, width: b.x1 - b.x0, height: b.y1 - b.y0 }),
    toPdf: (pt) => pt,
    pageW: 600,
    pageH: 800,
    onSelect: noop,
    onText: noop,
    onDeleteText: noop,
    onDeleteImage: noop,
    onReplaceImage: noop,
    onMoveImage: noop,
    onAddText: noop,
    onPlaceImage: noop,
    onEditAdded: noop,
    onDeleteAdded: noop,
    onCancelAdd: noop,
    ...over,
  }) as EditLayerProps;

describe("EditLayer — kiểu chữ của chữ đã thêm", () => {
  it("lần vẽ đầu đã chọn đúng phông, cỡ, màu, căn lề và nội dung", () => {
    const html = renderToStaticMarkup(createElement(EditLayer, props()));
    expect(html).toMatch(/<option value="mono" selected="">/);
    expect(html).not.toMatch(/<option value="sans" selected="">/);
    expect(html).toMatch(/aria-label="Cỡ chữ \(pt\)"[^>]*value="11"/);
    expect(html).toMatch(/value="#cc0000"/);
    expect(html).toMatch(/<option value="center" selected="">/);
    expect(html).toContain("Ghi chú: Đã duyệt");
  });
});
