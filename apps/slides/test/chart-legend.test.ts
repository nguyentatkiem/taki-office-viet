import { createElement } from "react";
import { renderToStaticMarkup } from "react-dom/server";
import { describe, expect, it } from "vitest";
import { ChartView } from "../src/chart";

describe("chú giải biểu đồ tròn", () => {
  it("đủ rộng cho tên danh mục dài thay vì cố định 160px", () => {
    const chart = {
      type: "pie",
      title: "Tỷ trọng",
      categories: ["Bàn ghế văn phòng", "Sofa và phòng khách"],
      series: [{ name: "DT", values: [61.5, 41] }],
      showLegend: true,
    } as unknown as Parameters<typeof ChartView>[0]["chart"];
    const html = renderToStaticMarkup(createElement(ChartView, { chart, width: 900, height: 500 }));
    const x = Number(/translate\(([\d.]+),/.exec(html)?.[1]);
    // cỡ chữ 16px (giới hạn trên); nhãn 19 ký tự cần ~170px chữ ⇒ chú giải phải rộng hơn 160px cũ
    expect(x).toBeLessThan(900 - 160);
    expect(900 - x).toBeGreaterThan(19 * 16 * 0.55);
  });
});
