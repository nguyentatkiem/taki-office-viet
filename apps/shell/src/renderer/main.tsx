import { Component, type ReactNode } from "react";
import { createRoot } from "react-dom/client";
// Font mono đóng gói sẵn, đủ chữ tiếng Việt dựng sẵn (DejaVu Sans Mono trên Linux thiếu glyph như ử, ố, ẫ).
import "@fontsource/jetbrains-mono/400.css";
import "@fontsource/jetbrains-mono/700.css";
// Phông tiếng Việt đóng gói cho trình soạn (danh sách ở @taki/ui › BUNDLED_FONTS).
import { installBundledFonts } from "./fonts";
import "@taki/ui/styles.css";
import "./shell.css";
import { setOrgPolicy } from "@taki/ui";
import { App } from "./App";
import { taki } from "./bridge";

installBundledFonts();

/** Lớp bắt lỗi gốc: lỗi giao diện không bao giờ để lại cửa sổ trống. Bản nháp phục hồi vẫn được giữ. */
class RootBoundary extends Component<{ children: ReactNode }, { error: Error | null }> {
  override state = { error: null as Error | null };
  static getDerivedStateFromError(error: Error) {
    return { error };
  }
  override componentDidCatch(error: Error) {
    console.error("[taki] lỗi giao diện", error);
  }
  override render() {
    if (!this.state.error) return this.props.children;
    return (
      <div className="sh-fatal" role="alert">
        <h1>Giao diện gặp lỗi</h1>
        <p>Tệp trên đĩa không bị thay đổi. Các thay đổi chưa lưu vẫn còn trong bản nháp phục hồi — tải lại cửa sổ để mở lại.</p>
        <pre>{String(this.state.error.message).slice(0, 500)}</pre>
        <button type="button" className="tk-btn tk-btn-primary" onClick={() => location.reload()}>
          Tải lại cửa sổ
        </button>
      </div>
    );
  }
}

// Chính sách tổ chức (ORG-01) nạp trước khi vẽ để nút/năng lực bị tắt không “nháy” bật rồi tắt.
void taki
  .policy()
  .then(setOrgPolicy, () => undefined)
  .finally(() =>
    createRoot(document.getElementById("root")!).render(
      <RootBoundary>
        <App />
      </RootBoundary>,
    ),
  );
