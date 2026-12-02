import { BASES, toned } from "../src/tables";

/** Mọi nguyên âm × 6 thanh (72 chữ), chữ thường và HOA. */
export const ALL_LETTERS: string[] = BASES.flatMap((b) => [0, 1, 2, 3, 4, 5].map((t) => toned(b, t)));

export const SENTENCES = [
  "Công ty Cổ phần Phát triển Giải pháp TAKI",
  "Báo cáo kết quả kinh doanh quý I năm 2025",
  "Doanh thu đạt 12.350 triệu đồng, tăng 15,2% so với cùng kỳ.",
  "Các hoạt động trọng tâm: đầu tư sản phẩm mới, mở rộng thị trường.",
  "Đề xuất điều chỉnh kế hoạch nhân sự trong quý II.",
  "Trân trọng cảm ơn!",
  "Cộng hòa xã hội chủ nghĩa Việt Nam — Độc lập, Tự do, Hạnh phúc",
  "Người lao động được hưởng đầy đủ quyền lợi theo quy định của pháp luật.",
  "Thủ trưởng đơn vị ký tên, đóng dấu và ghi rõ họ tên.",
  "Hồ sơ gồm: đơn đề nghị, bản sao chứng minh nhân dân, giấy khám sức khỏe.",
  "Quyết định này có hiệu lực kể từ ngày ký; các ông, bà chịu trách nhiệm thi hành.",
  "Tiếng Việt có sáu thanh: ngang, huyền, sắc, hỏi, ngã, nặng.",
  "Khuya rồi, gió thổi lồng lộng qua những rặng tre xanh mướt.",
  "Ngoài trời mưa rả rích, chuyện trò khe khẽ bên ấm trà nóng hổi.",
  "Nguyễn Thị Hường, Trần Văn Quyết, Lê Thị Thuỷ, Phạm Ngọc Huyền, Vũ Đức Thắng.",
  "Khoảng cách, chuyển khoản, khuyến mãi, quyển sách, nghiêng ngả, xoẹt, ngoằn ngoèo, khuỷu tay, quều quào.",
  "Giữ gìn, giếng nước, gì cũng được, gỉ sét, giường ngủ, yểu điệu, yêu thương, oái oăm, ngoẹo.",
  "Thuở ấy, chuyện khuya, huơ tay, quặt quẹo, thuyền buồm, khuya khoắt, nguệch ngoạc.",
  "Ước mơ, ưỡn ngực, ửng hồng, ực một hơi, ừ hử, mưa phùn, lưỡi liềm, rượu nếp, bướu cổ.",
  "Ổn định, ỡm ờ, ợ hơi, ở lại, ống nhòm, ồn ào, ỗi, ộc ạch, ơi à.",
  "Ăn uống, ắt hẳn, ằm ừ, ẳng ẳng, ẵm bế, ặc ặc, âm ấm, ầm ĩ, ẩm ướt, ẫm, ậm ừ.",
  "Êm đềm, ế ẩm, ềnh, ể oải, ễnh ương, ệch, ỳ ạch, ý kiến, ỷ lại, ỹ, ỵ.",
];

/** ≥300 từ phủ mọi chữ + thanh. */
export const WORDS: string[] = (() => {
  const words = new Set<string>();
  for (const s of SENTENCES) for (const w of s.split(/[^\p{L}]+/u)) if (w) words.add(w);
  const initials = ["b", "c", "d", "đ", "g", "h", "l", "m", "n", "ng", "nh", "ph", "th", "tr", "x", "v", "kh", "s", "r", "t"];
  for (const l of ALL_LETTERS) for (const ini of initials.slice(0, 5)) words.add(ini + l);
  return [...words];
})();
