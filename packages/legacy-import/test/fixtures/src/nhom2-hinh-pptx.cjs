// Nguồn tệp thử nhom2-hinh.ppt (dữ liệu hư cấu): hình dựng sẵn OOXML → LibreOffice lưu PPT (kiểu 0xFFF + công thức).
//   node nhom2-hinh-pptx.cjs nhom2-hinh.pptx && soffice --headless --convert-to ppt nhom2-hinh.pptx
const PptxGenJS = require("pptxgenjs");
(async () => {
  const p = new PptxGenJS();
  p.layout = "LAYOUT_16x9";
  const s = p.addSlide();
  s.addText("Hình theo công thức", { x: 0.4, y: 0.2, w: 9, h: 0.6, fontSize: 24, bold: true });
  const list = [["diamond", "10B981"], ["star5", "EF4444"], ["rightArrow", "F59E0B"], ["triangle", "6366F1"], ["chevron", "EC4899"], ["hexagon", "A855F7"],
    ["ellipse", "0EA5E9"], ["roundRect", "84CC16"], ["can", "64748B"], ["donut", "3B82F6"], ["heart", "DC2626"], ["moon", "94A3B8"],
    ["leftRightArrow", "14B8A6"], ["star8", "EAB308"], ["plus", "22C55E"], ["flowChartTerminator", "F97316"], ["pie", "0F766E"], ["smileyFace", "FACC15"]];
  list.forEach(([t, c], i) => s.addShape(p.ShapeType[t], { x: 0.4 + (i % 6) * 1.55, y: 1.0 + Math.floor(i / 6) * 1.5, w: 1.3, h: 1.2, fill: { color: c }, line: { color: "1F2937", width: 1 } }));
  await p.writeFile({ fileName: process.argv[2] || "nhom2-hinh.pptx" });
})();
