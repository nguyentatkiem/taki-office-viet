import { Component, type ReactNode } from "react";
import { createRoot } from "react-dom/client";
// Font mono đóng gói sẵn, đủ chữ tiếng Việt dựng sẵn (DejaVu Sans Mono trên Linux thiếu glyph như ử, ố, ẫ).
import "@fontsource/jetbrains-mono/400.css";
import "@fontsource/jetbrains-mono/700.css";
import "@taki/ui/styles.css";
import "./shell.css";
import { App } from "./App";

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

createRoot(document.getElementById("root")!).render(
  <RootBoundary>
    <App />
  </RootBoundary>,
);
