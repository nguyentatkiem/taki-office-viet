// Nguồn tệp thử nhom1.ppt (dữ liệu hư cấu): dựng PPTX bằng pptxgenjs rồi LibreOffice lưu thành PPT 97–2003:
//   node nhom1-pptx.cjs nhom1.pptx && soffice --headless --convert-to ppt nhom1.pptx
// Gồm: slide cái có hình trang trí, xoay/lật, nhiều loại hình dựng sẵn, lề chữ, bảng có ô gộp và tô màu, biểu đồ.
const PptxGenJS = require("pptxgenjs");
(async () => {
  const p = new PptxGenJS();
  p.layout = "LAYOUT_16x9";
  p.defineSlideMaster({
    title: "CAI",
    background: { color: "F8FAFC" },
    objects: [
      { rect: { x: 0, y: 0, w: 10, h: 0.35, fill: { color: "1E3A8A" } } },
      { text: { text: "Công ty Hư Cấu Sao Mai", options: { x: 6.2, y: 5.2, w: 3.6, h: 0.35, fontSize: 11, color: "1E3A8A", align: "right" } } },
    ],
  });
  const s1 = p.addSlide({ masterName: "CAI" });
  s1.addText("Hình và xoay", { x: 0.5, y: 0.5, w: 9, h: 0.8, fontSize: 30, bold: true, color: "111827" });
  s1.addShape(p.ShapeType.rightArrow, { x: 0.6, y: 1.6, w: 2, h: 1, fill: { color: "F59E0B" }, rotate: 30 });
  s1.addShape(p.ShapeType.diamond, { x: 3, y: 1.6, w: 1.5, h: 1.5, fill: { color: "10B981" } });
  s1.addShape(p.ShapeType.star5, { x: 5, y: 1.6, w: 1.5, h: 1.5, fill: { color: "EF4444" } });
  s1.addShape(p.ShapeType.triangle, { x: 7, y: 1.6, w: 1.5, h: 1.2, fill: { color: "6366F1" }, flipV: true });
  s1.addText("Lề chữ rộng", { x: 0.6, y: 3.4, w: 3.5, h: 1.2, fontSize: 16, fill: { color: "DBEAFE" }, margin: [36, 6, 6, 24], valign: "top" });
  s1.addText("Xoay 90°", { x: 5, y: 3.4, w: 2.4, h: 0.8, fontSize: 16, fill: { color: "FDE68A" }, rotate: 90, align: "center" });
  s1.addShape(p.ShapeType.line, { x: 7.8, y: 3.4, w: 1.5, h: 1.2, line: { color: "DC2626", width: 3 } });
  const s2 = p.addSlide({ masterName: "CAI" });
  s2.addText("Bảng số liệu", { x: 0.5, y: 0.5, w: 9, h: 0.8, fontSize: 30, bold: true });
  s2.addTable(
    [
      [{ text: "Hạng mục", options: { fill: { color: "1E3A8A" }, color: "FFFFFF", bold: true } }, { text: "Quý 1", options: { fill: { color: "1E3A8A" }, color: "FFFFFF" } }, { text: "Quý 2", options: { fill: { color: "1E3A8A" }, color: "FFFFFF" } }],
      [{ text: "Doanh thu" }, { text: "120" }, { text: "135" }],
      [{ text: "Tổng hợp hai quý", options: { colspan: 2, fill: { color: "FEF3C7" } } }, { text: "255" }],
    ],
    { x: 0.8, y: 1.5, w: 6, colW: [3, 1.5, 1.5], fontSize: 16, border: { type: "solid", pt: 1, color: "333333" } },
  );
  const s3 = p.addSlide({ masterName: "CAI" });
  s3.addText("Biểu đồ", { x: 0.5, y: 0.5, w: 9, h: 0.8, fontSize: 30, bold: true });
  s3.addChart(p.ChartType.bar, [{ name: "Doanh thu", labels: ["Q1", "Q2", "Q3"], values: [120, 135, 150] }], { x: 1, y: 1.4, w: 6, h: 3.6 });
  await p.writeFile({ fileName: process.argv[2] });
})();
