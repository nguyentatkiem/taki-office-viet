/**
 * Kiểm tra chính tả tiếng Việt (VN-08) — chạy hoàn toàn trên máy.
 * Dựa trên cấu trúc âm tiết (không phải từ điển đầy đủ): đánh dấu âm tiết sai luật (ví dụ "Viêt", "cuôc"),
 * gợi ý bằng cách đổi dấu thanh / dấu mũ-móc-trăng, xếp theo tần suất âm tiết thông dụng.
 * Không bao giờ tự thay hàng loạt: người dùng chấp nhận từng gợi ý.
 */
import { hasVietnameseDiacritics, isValidVietnameseSyllable, splitTone, toned } from "@taki/vn-encoding";

/** ~400 âm tiết thông dụng (xếp gần theo tần suất) để xếp hạng gợi ý. */
const COMMON = `của và các có là được trong cho không người những một với này để đã khi đến từ theo về như
năm việt nam nhà ra làm đó thì sẽ cũng phải công ty ta tại sau trên đi nhiều hơn vào còn nước lại
nhưng nếu bị số nhất đang việc chính cùng thể giữa đây hiện mình rất cần biết hai sự quốc thời gian
học sinh đồng tiền giá báo cáo kế hoạch dự án triển khai quản lý thông tin hệ thống dữ liệu khách
hàng tháng ngày tuần quý kinh doanh phát doanh nghiệp đề xuất mục tiêu nội dung kết quả chi phí thu
cuộc họp ý kiến phòng ban giám đốc nhân viên văn bản hợp tác trình bày tổ chức hướng dẫn thực đánh
giá chất lượng sản phẩm dịch vụ thị trường đầu tư bán điện thoại địa chỉ mã thuế hóa đơn thanh toán
chuyển khoản tài khoản ngân xin cảm ơn trân trọng kính gửi anh chị em ông bà các bạn tôi chúng
được đã đang sẽ vẫn mới cũ lớn nhỏ tốt xấu cao thấp nhanh chậm đúng sai trước sau trên dưới trong
ngoài bên cạnh giữa cuối đầu tiên thứ mỗi mọi toàn bộ phần chung riêng tổng cộng khác nhau giống
viết đọc nói nghe nhìn thấy hiểu muốn nghĩ cách nào sao gì đâu bao nhiêu vì nên mà rồi lúc
chưa bao giờ luôn thường đôi khi hay đều chỉ ngay vừa sắp xong hết nữa thôi lắm quá khá hơi
một hai ba bốn năm sáu bảy tám chín mười trăm nghìn triệu tỷ đồng phần trăm
học tập đào tạo giáo dục trường lớp thầy cô giáo viên sinh viên bài kiểm tra thi điểm
sức khỏe bệnh viện bác sĩ thuốc chăm sóc an toàn môi trường xã hội pháp luật quy định
đất nước thành phố hà nội hồ chí minh đà nẵng huế cần thơ tỉnh huyện xã phường quận
gia đình bố mẹ con cháu vợ chồng bạn bè yêu thương hạnh phúc vui buồn
sáng chiều tối đêm hôm nay mai qua sớm muộn giờ phút giây
tạo dựng xây phát triển nâng cấp cải tiến đổi mới sáng tạo ứng dụng công nghệ phần mềm
máy tính điện tử trí tuệ nhân tạo mạng internet trang web tệp tài liệu
cuốc mặt mắt một mất mật mực lực tốt tức tiếp tập tất thật thuộc thức sức sách sạch học
bắt đầu kết thúc tiếp tục thực hiện chuẩn bị kiểm soát tính toán xác định cập nhật lập`
  .split(/\s+/)
  .filter(Boolean);
const RANK = new Map<string, number>();
COMMON.forEach((w, i) => {
  const k = w.normalize("NFC");
  if (!RANK.has(k)) RANK.set(k, i);
});

const VOWELS = new Set(["a", "ă", "â", "e", "ê", "i", "o", "ô", "ơ", "u", "ư", "y"]);
const MODIFIED = new Set(["ă", "â", "ê", "ô", "ơ", "ư"]);
const SWAPS: Record<string, string[]> = { a: ["ă", "â"], ă: ["a", "â"], â: ["a", "ă"], e: ["ê"], ê: ["e"], o: ["ô", "ơ"], ô: ["o", "ơ"], ơ: ["o", "ô"], u: ["ư"], ư: ["u"], d: ["đ"], đ: ["d"] };

/** Tách thanh khỏi âm tiết: chuỗi không dấu thanh (giữ mũ/móc/trăng) + thanh (0 ngang,1 sắc,2 huyền,3 hỏi,4 ngã,5 nặng). */
export function stripTone(word: string): { plain: string; tone: number } {
  let tone = 0;
  let plain = "";
  for (const ch of word.normalize("NFC")) {
    const { base, tone: t } = splitTone(ch);
    if (t) tone = t;
    plain += base;
  }
  return { plain, tone };
}

/** Đặt dấu thanh vào đúng nguyên âm theo quy tắc chính tả (kiểu "hòa", "thủy"). */
export function placeTone(plain: string, tone: number): string {
  if (!tone) return plain;
  const chars = [...plain];
  const lower = chars.map((c) => c.toLocaleLowerCase("vi"));
  // Bỏ qua phụ âm đầu; "qu" và "gi" (khi còn nguyên âm phía sau) coi là phụ âm đầu.
  let start = 0;
  while (start < lower.length && !VOWELS.has(lower[start])) start++;
  if (start > 0 && lower[start - 1] === "q" && lower[start] === "u") start++;
  else if (start > 0 && lower[start - 1] === "g" && lower[start] === "i" && start + 1 < lower.length && VOWELS.has(lower[start + 1])) start++;
  let end = start;
  while (end < lower.length && VOWELS.has(lower[end])) end++;
  const cluster = lower.slice(start, end);
  if (!cluster.length) return plain;
  let pos: number;
  const mod = cluster.findIndex((c, i) => MODIFIED.has(c) && !(c === "ư" && cluster[i + 1] === "ơ"));
  if (cluster.includes("ơ") && cluster.includes("ư")) pos = start + cluster.indexOf("ơ");
  else if (mod >= 0) pos = start + mod;
  else if (cluster.length === 1) pos = start;
  else if (end < lower.length) pos = end - 1; // có phụ âm cuối → nguyên âm cuối cụm
  else if (cluster.length === 3) pos = start + 1;
  else pos = start; // âm tiết mở hai nguyên âm: hòa, thủy, khỏe
  const ch = chars[pos];
  const isUpper = ch !== ch.toLocaleLowerCase("vi");
  const t = toned(ch.toLocaleLowerCase("vi"), tone);
  chars[pos] = isUpper ? t.toLocaleUpperCase("vi") : t;
  return chars.join("").normalize("NFC");
}

/** Âm tiết hợp lệ chặt: cấu trúc hợp lệ, âm tiết tắc (p/t/c/ch) chỉ mang sắc hoặc nặng. */
export function strictValid(word: string): boolean {
  const w = word.normalize("NFC").toLocaleLowerCase("vi");
  if (!isValidVietnameseSyllable(w)) return false;
  const { plain, tone } = stripTone(w);
  if (/(p|t|c|ch)$/.test(plain) && tone !== 1 && tone !== 5) return false;
  // "uơ" chỉ đứng cuối âm tiết (thuở, huơ); có âm/vần theo sau thì phải là "ươ" (trường, người, nước).
  if (/uơ./.test(plain)) return false;
  // Không quá một dấu thanh (isValid đã kiểm), dấu đặt đúng chỗ
  return placeTone(plain, tone) === w || placeToneOldStyle(plain, tone) === w;
}

/** Kiểu bỏ dấu cũ ("hoà", "thuỷ") vẫn coi là đúng. */
function placeToneOldStyle(plain: string, tone: number): string {
  if (!tone) return plain;
  const m = /(oa|oe|uy)$/i.exec(plain);
  if (!m) return placeTone(plain, tone);
  const chars = [...plain];
  const pos = chars.length - 1;
  chars[pos] = toned(chars[pos].toLocaleLowerCase("vi"), tone);
  return chars.join("").normalize("NFC");
}

function matchCase(src: string, out: string): string {
  if (src === src.toLocaleUpperCase("vi") && src !== src.toLocaleLowerCase("vi") && [...src].length > 1) return out.toLocaleUpperCase("vi");
  const first = [...src][0];
  if (first && first !== first.toLocaleLowerCase("vi")) {
    const [h, ...rest] = [...out];
    return h.toLocaleUpperCase("vi") + rest.join("");
  }
  return out;
}

/** Gợi ý sửa: đổi thanh và/hoặc một dấu mũ-móc-trăng; xếp theo độ thông dụng rồi số ký tự thay đổi. */
export function suggest(word: string, max = 5): string[] {
  const src = word.normalize("NFC");
  const lower = src.toLocaleLowerCase("vi");
  const { plain, tone } = stripTone(lower);
  const plains = new Set<string>([plain]);
  const chars = [...plain];
  chars.forEach((c, i) => {
    for (const s of SWAPS[c] ?? []) {
      const copy = [...chars];
      copy[i] = s;
      plains.add(copy.join(""));
    }
  });
  const cands = new Map<string, number>();
  for (const p of plains) {
    for (let t = 0; t <= 5; t++) {
      const c = placeTone(p, t);
      if (c === lower || !strictValid(c)) continue;
      const cost = (p === plain ? 0 : 1) + (t === tone ? 0 : 1);
      const rank = RANK.get(c) ?? 10000;
      const score = rank + cost * 50;
      if (!cands.has(c) || cands.get(c)! > score) cands.set(c, score);
    }
  }
  return [...cands.entries()]
    .sort((a, b) => a[1] - b[1])
    .slice(0, max)
    .map(([c]) => matchCase(src, c));
}

export interface SpellOptions {
  /** Bỏ qua từ viết hoa chữ đầu giữa câu (tên riêng) không dấu. Mặc định true. */
  skipProperNames?: boolean;
  /** Kiểm cả từ không dấu (thường là tiếng nước ngoài). Mặc định false. */
  checkUnaccented?: boolean;
  /** Từ đã bỏ qua / từ điển riêng (chữ thường, NFC). */
  ignore?: Set<string>;
}

export interface SpellIssue {
  from: number;
  to: number;
  word: string;
}

const SKIP_SPANS = /(https?:\/\/\S+|www\.\S+|[\w.+-]+@[\w-]+\.[\w.-]+|\S*\d\S*)/giu;
const WORD = /[\p{L}\p{M}]+/gu;

const VI_LETTER = /^[a-zàáảãạăằắẳẵặâầấẩẫậbcdđèéẻẽẹêềếểễệghìíỉĩịklmnòóỏõọôồốổỗộơờớởỡợpqrstùúủũụưừứửữựvxỳýỷỹỵ]$/u;
const VI_VOWEL = /[aàáảãạăằắẳẵặâầấẩẫậeèéẻẽẹêềếểễệiìíỉĩịoòóỏõọôồốổỗộơờớởỡợuùúủũụưừứửữựyỳýỷỹỵ]/u;

/**
 * Từ có dấu nhưng rõ là tiếng nước ngoài: có chữ không thuộc bảng chữ Việt (f, j, w, z, ç, ñ, ü, ë…)
 * hoặc có từ hai cụm nguyên âm tách rời (âm tiết tiếng Việt chỉ có một cụm nguyên âm), ví dụ "café", "résumé".
 */
export function looksForeign(lowerWord: string): boolean {
  const chars = [...lowerWord.normalize("NFC")];
  if (chars.some((c) => c === "f" || c === "j" || c === "w" || c === "z" || !VI_LETTER.test(c))) return true;
  let clusters = 0;
  let inV = false;
  for (const c of chars) {
    const v = VI_VOWEL.test(c);
    if (v && !inV) clusters++;
    inV = v;
  }
  // "gi"/"qu" + nguyên âm vẫn là một cụm liền nên không bị đếm hai lần.
  return clusters >= 2;
}

/** Tìm từ nghi sai trong một đoạn văn bản (chỉ số theo chuỗi `text`). */
export function checkText(text: string, opts: SpellOptions = {}): SpellIssue[] {
  const skipProper = opts.skipProperNames ?? true;
  const masked = text.replace(SKIP_SPANS, (m) => " ".repeat(m.length));
  const out: SpellIssue[] = [];
  for (const m of masked.matchAll(WORD)) {
    const word = m[0];
    const from = m.index ?? 0;
    const key = word.normalize("NFC").toLocaleLowerCase("vi");
    if (opts.ignore?.has(key)) continue;
    const accented = hasVietnameseDiacritics(word);
    if (accented && looksForeign(key)) continue; // café, résumé, naïve… không phải âm tiết tiếng Việt
    if (!accented) {
      if (word.length <= 5 && word === word.toUpperCase() && word.length > 1) continue; // viết tắt
      if (!opts.checkUnaccented) continue;
      const first = word[0];
      const midSentence = from > 0 && !/[.!?:\n]\s*$/.test(text.slice(Math.max(0, from - 3), from));
      if (skipProper && first !== first.toLowerCase() && midSentence) continue;
    }
    if (strictValid(key)) continue;
    out.push({ from, to: from + word.length, word });
  }
  return out;
}
