/** ≥ 200 câu tiếng Việt Unicode bình thường (hư cấu), phần lớn chỉ dùng dấu có trong Latin-1 (à á â ã è é ê ì í ò ó ô õ ù ú ý). */
const SUBJECTS = ["Bà Tâm", "Cô Hà", "Anh Tú", "Chú Tâm", "Chị Lê", "Ông Tài", "Em Mai", "Bác Toàn", "Cô giáo Thu", "Bé Tí", "Mẹ tôi"];
const PREDICATES = [
  "mua cà phê sáng nay",
  "bán máy tính cho khách",
  "xem lại giá bán",
  "ghi tên công ty vào sổ",
  "về quê ăn Tết",
  "làm bài tập về nhà",
  "chào cô giáo",
  "nói là sáng mai sẽ về",
  "có hai con mèo",
  "thích màu xanh",
  "gọi xe ra ga",
  "hái chè trên đồi",
  "tìm nhà cho thuê",
  "nghe nhạc lúc tối",
  "mang quà cho bé",
  "kê bàn ghế",
  "đi làm từ sáng",
  "trả tiền nhà",
  "xin giấy phép kinh doanh",
  "nhận hàng tại kho",
];
const FIXED = [
  "Giá bán", "Tên công ty", "Bà Tâm", "Hà Nội", "Tôi là Hà", "Máy tính bàn", "Chào cô", "Cà phê", "Hôm nay", "Xin chào",
  "Giá bán lẻ: 120.000 đồng", "Tên công ty: Công ty TNHH Tâm An", "Bà Tâm bán cá ở chợ", "Hà Nội mùa thu", "Tôi là kế toán",
  "Mã số thuế của công ty", "Số tài khoản ngân hàng", "Bàn giao tài sản", "Hóa đơn giá trị gia tăng", "Phiếu thu tiền mặt",
];
export const UNICODE_CORPUS: string[] = [
  ...FIXED,
  ...SUBJECTS.flatMap((s, i) => PREDICATES.map((p, j) => `${s} ${p}${(i + j) % 3 === 0 ? "?" : (i + j) % 3 === 1 ? "." : ""}`)),
];
