// Phím di chuyển con trỏ theo hệ điều hành cho E2E (Playwright).
// Phím tắt thường dùng "ControlOrMeta+…" (Ctrl trên Windows/Linux, ⌘ trên macOS). Riêng Home/End: trên macOS phím Home/End
// cuộn trang chứ không đưa con trỏ về đầu/cuối dòng → dùng ⌘←/⌘→ (dòng) và ⌘↑/⌘↓ (cả văn bản).
const mac = process.platform === "darwin";

export const KEY = {
  /** Cuối dòng. */
  lineEnd: mac ? "Meta+ArrowRight" : "End",
  /** Đầu dòng. */
  lineStart: mac ? "Meta+ArrowLeft" : "Home",
  /** Cuối văn bản. */
  docEnd: mac ? "Meta+ArrowDown" : "Control+End",
  /** Đầu văn bản. */
  docStart: mac ? "Meta+ArrowUp" : "Control+Home",
};
