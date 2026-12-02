import { Component, useEffect, useState, type ReactNode } from "react";
import { t } from "@taki/i18n";
import { Banner, Button, type EditorHandle, type EditorHost, type EditorModule } from "@taki/ui";
import { lockText } from "./collab";
import { ConvertedBanner } from "./ConvertedBanner";
import { loadEditor } from "./editors";
import type { Tab } from "./state";

class Boundary extends Component<{ children: ReactNode; name: string }, { error: Error | null }> {
  override state = { error: null as Error | null };
  static getDerivedStateFromError(error: Error) {
    return { error };
  }
  override componentDidCatch(error: Error) {
    console.error("[editor crash]", error);
  }
  override render() {
    if (this.state.error)
      return (
        <div className="sh-crash" role="alert">
          <h2>Trình biên tập gặp lỗi khi hiển thị “{this.props.name}”.</h2>
          <p>Tệp gốc không bị thay đổi. Bản nháp phục hồi gần nhất (nếu có) vẫn được giữ.</p>
          <pre>{String(this.state.error.message).slice(0, 400)}</pre>
        </div>
      );
    return this.props.children;
  }
}

export function EditorPane({ tab, active, host, onHandle, onReload, onSaveCopy, onDismissExternal, onReconvert, onDismissConverted }: {
  tab: Tab;
  active: boolean;
  host: EditorHost;
  onHandle: (h: EditorHandle | null) => void;
  onReload: () => void;
  onSaveCopy: () => void;
  onDismissExternal: () => void;
  onReconvert?: () => void;
  onDismissConverted?: () => void;
}) {
  const [mod, setMod] = useState<EditorModule | null>(null);
  const [err, setErr] = useState<string | null>(null);
  useEffect(() => {
    let alive = true;
    loadEditor(tab.editor).then(
      (m) => alive && setMod(m),
      (e) => alive && setErr(String(e?.message ?? e)),
    );
    return () => {
      alive = false;
    };
  }, [tab.editor]);

  const dirty = tab.revision > tab.savedRevision;
  return (
    <div className={`sh-editor sh-kind-${tab.editor}`}>
      {tab.external && (
        <Banner kind="warning" onClose={onDismissExternal}>
          {tab.external.by && !tab.external.deleted && <strong>{tab.external.by} vừa lưu tệp này. </strong>}
          {tab.external.deleted ? (
            <>Tệp gốc đã bị xóa hoặc di chuyển. Nội dung đang mở vẫn được giữ — hãy dùng Lưu thành để lưu lại.</>
          ) : dirty ? (
            <>
              {t("dialogs.externalChangeDirty", { name: tab.ref.displayName })}{" "}
              <Button onClick={onSaveCopy}>{t("dialogs.conflictSaveCopy")}</Button> <Button onClick={onDismissExternal}>{t("actions.keepDraft")}</Button>{" "}
              <Button variant="danger" onClick={onReload}>
                Tải bản ngoài (bỏ nháp)
              </Button>
            </>
          ) : (
            <>
              {t("dialogs.externalChangeClean", { name: tab.ref.displayName })} <Button variant="primary" onClick={onReload}>{t("actions.reload")}</Button>
            </>
          )}
        </Banner>
      )}
      {tab.converted && (
        <ConvertedBanner info={tab.converted} format={tab.ref.format} busy={tab.reconverting} onReconvert={onReconvert} onClose={() => onDismissConverted?.()} />
      )}
      {tab.doc.readOnly &&
        (tab.lockReadOnly ? (
          <Banner kind="info">
            {tab.collab
              ? `Mở chỉ đọc vì ${lockText(tab.collab).replace(/^Đang được/, "tệp đang được")}. Lưu (Ctrl+S) sẽ mở Lưu thành để lưu thành tệp khác.`
              : "Mở chỉ đọc. Hiện không còn ai giữ khóa sửa tệp này — đóng tab rồi mở lại để sửa, hoặc dùng Lưu thành để lưu thành tệp khác."}
          </Banner>
        ) : (
          <Banner kind="info">Tệp chỉ đọc (không có quyền ghi). Bạn vẫn có thể xem, xuất hoặc Lưu bản sao.</Banner>
        ))}
      <div className="sh-editor-host">
        {err && <div className="sh-crash">Không nạp được trình biên tập: {err}</div>}
        {!mod && !err && <div className="sh-loading">Đang mở…</div>}
        {mod && (
          <Boundary name={tab.ref.displayName}>
            <mod.Component ref={onHandle} doc={tab.doc} host={host} active={active} />
          </Boundary>
        )}
      </div>
    </div>
  );
}
