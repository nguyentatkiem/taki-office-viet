import { useCallback, useEffect, useState } from "react";
import { Banner, Button, Icon, OrgLock } from "@taki/ui";
import type { SyncConflict, SyncStatus } from "../shared/api";
import { taki } from "./bridge";
import { toast } from "./toasts";

/** Tên dễ đọc của dữ liệu được đồng bộ (namespace). */
export const SYNC_NS_LABEL: Record<string, string> = {
  profiles: "Hồ sơ doanh nghiệp",
  "recon.mappings": "Ánh xạ cột đối soát",
  "template-catalogs": "Danh sách danh mục mẫu trực tuyến (không gồm khóa đã tin)",
  settings: "Cài đặt giao diện (chủ đề, ngôn ngữ, chu kỳ bản nháp, mở lại phiên)",
};

const ERROR_TEXT: Record<string, string> = {
  folderUnreachable: "Không truy cập được thư mục đồng bộ — kiểm tra ổ mạng/ứng dụng đám mây. Ứng dụng sẽ thử lại sau.",
  formatNewer: "Thư mục được tạo bởi phiên bản TAKI Office mới hơn — hãy cập nhật ứng dụng.",
  formatForeign: "Thư mục “TAKI Office Sync” bên trong không phải của TAKI Office — hãy chọn thư mục khác.",
  io: "Lỗi đọc/ghi thư mục đồng bộ",
};

const SKIP_TEXT: Record<string, string> = {
  conflictCopy: "bản sao xung đột do ứng dụng đám mây tạo",
  tooLarge: "tệp quá lớn (> 1 MB)",
  invalidJson: "tệp đang tải dở hoặc hỏng",
  invalidItem: "nội dung không hợp lệ",
  foreign: "tệp lạ",
};

/** Mô tả lỗi đồng bộ bằng tiếng Việt (thuần — dùng chung cho thanh trạng thái/kiểm thử). */
export function syncErrorText(e: SyncStatus["error"]): string | null {
  if (!e) return null;
  return `${ERROR_TEXT[e.code] ?? "Lỗi đồng bộ"}${e.code === "io" && e.detail ? `: ${e.detail}` : ""}`;
}

const fmtTime = (t: number | null) => (t ? new Date(t).toLocaleString("vi-VN", { hour: "2-digit", minute: "2-digit", day: "2-digit", month: "2-digit", year: "numeric" }) : "Chưa đồng bộ");

/** Cài đặt → Đồng bộ (SYNC-01, docs/P2_DAC_TA.md §3). */
export function SyncSettings() {
  const [st, setSt] = useState<SyncStatus | null>(null);
  const [conflicts, setConflicts] = useState<SyncConflict[]>([]);
  const [busy, setBusy] = useState(false);

  const refresh = useCallback(async () => {
    const s = await taki.sync.status();
    setSt(s);
    setConflicts(s.conflictCount ? await taki.sync.conflicts() : []);
  }, []);

  useEffect(() => {
    void refresh();
    return taki.on((e) => {
      if (e.type === "sync-status" || e.type === "sync-applied") void refresh();
    });
  }, [refresh]);

  if (!st) return <section><h1>Đồng bộ</h1></section>;

  const choose = async () => {
    const r = await taki.sync.chooseFolder();
    if (!r.ok) toast(r.error.detail === "syncPolicyLocked" ? "Tổ chức không cho đổi thư mục đồng bộ." : "Không dùng được thư mục này.", "error");
    else setSt(r.value);
  };
  const disable = async () => {
    const r = await taki.sync.disable();
    if (!r.ok) toast("Tổ chức không cho tắt đồng bộ.", "error");
    else {
      setSt(r.value);
      setConflicts([]);
      toast("Đã tắt đồng bộ. Dữ liệu trên máy này và trong thư mục vẫn giữ nguyên.", "info");
    }
  };
  const now = async () => {
    setBusy(true);
    try {
      const s = await taki.sync.syncNow();
      setSt(s);
      if (s.error) toast(syncErrorText(s.error)!, "error");
      else toast(s.lastReport?.conflicts ? `Đồng bộ xong — ${s.lastReport.conflicts} mục xung đột, đã giữ bản mới hơn.` : "Đồng bộ xong.", s.lastReport?.conflicts ? "warning" : "success");
      setConflicts(s.conflictCount ? await taki.sync.conflicts() : []);
    } finally {
      setBusy(false);
    }
  };

  const err = syncErrorText(st.error);
  const skipped = st.lastReport?.skipped ?? [];

  return (
    <section>
      <h1>Đồng bộ</h1>
      <p className="st-p">
        Đồng bộ hồ sơ doanh nghiệp, cấu hình và cài đặt giữa các máy qua một thư mục mà OneDrive, Google Drive, Dropbox hoặc ổ mạng/NAS đã đồng bộ sẵn. Không cần tài khoản, không có máy chủ TAKI. Tài liệu của bạn không được đồng bộ bằng chức năng này.
      </p>
      {st.disabledByPolicy && <Banner kind="info">Tổ chức của bạn đã tắt đồng bộ.</Banner>}
      {err && <Banner kind="error">{err}</Banner>}

      <div className="st-row">
        <div>
          <strong>Thư mục đồng bộ</strong>
          <p data-testid="sync-folder">{st.folder ?? "Chưa chọn — đồng bộ đang tắt"}</p>
        </div>
        {st.folderSource === "policy" || (!st.canChangeFolder && !st.disabledByPolicy) ? (
          <OrgLock />
        ) : st.canChangeFolder ? (
          <div className="st-inline">
            <Button onClick={() => void choose()}>{st.folder ? "Đổi thư mục…" : "Chọn thư mục…"}</Button>
            {st.folder && <Button onClick={() => void disable()}>Tắt đồng bộ</Button>}
          </div>
        ) : null}
      </div>

      {st.enabled && (
        <>
          <div className="st-row">
            <div>
              <strong>Lần đồng bộ cuối</strong>
              <p data-testid="sync-last">
                {st.running ? "Đang đồng bộ…" : fmtTime(st.lastSync)}
                {st.lastReport && !st.running && ` · gửi ${st.lastReport.pushed}, nhận ${st.lastReport.pulled} mục`} · tự động khi có thay đổi và 5 phút một lần
              </p>
            </div>
            <Button variant="primary" disabled={busy || st.running} onClick={() => void now()}>
              <Icon name="rotate" size={16} /> Đồng bộ ngay
            </Button>
          </div>

          <div className="st-row">
            <div>
              <strong>Các máy đã đồng bộ</strong>
              <table className="st-table" aria-label="Các máy đã đồng bộ">
                <tbody>
                  {st.devices.map((d) => (
                    <tr key={d.deviceId}>
                      <td>
                        {d.name}
                        {d.self && " (máy này)"}
                      </td>
                      <td className="cap-reason">{fmtTime(d.lastSync)}</td>
                    </tr>
                  ))}
                  {!st.devices.length && (
                    <tr>
                      <td>{st.deviceName} (máy này)</td>
                      <td className="cap-reason">Chưa đồng bộ</td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          </div>

          {(conflicts.length > 0 || skipped.length > 0 || (st.lastReport?.tooLargeLocal.length ?? 0) > 0) && (
            <div className="st-row">
              <div>
                <strong>Xung đột và tệp bị bỏ qua</strong>
                {conflicts.length > 0 && (
                  <>
                    <p>Khi hai máy cùng sửa một mục, ứng dụng giữ bản mới hơn và lưu bản còn lại vào thư mục xung đột để bạn đối chiếu.</p>
                    <table className="st-table" aria-label="Xung đột">
                      <tbody>
                        {conflicts.slice(0, 20).map((c) => (
                          <tr key={c.file}>
                            <td>{SYNC_NS_LABEL[c.ns] ?? c.ns}</td>
                            <td className="cap-reason">
                              {c.id} · {fmtTime(c.time)}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </>
                )}
                {skipped.length > 0 && (
                  <p>
                    Bỏ qua {skipped.length} tệp: {[...new Set(skipped.map((s) => SKIP_TEXT[s.reason] ?? s.reason))].join("; ")}. Dữ liệu trên máy này không bị ảnh hưởng.
                  </p>
                )}
                {(st.lastReport?.tooLargeLocal.length ?? 0) > 0 && <p>{st.lastReport!.tooLargeLocal.length} mục lớn hơn 1 MB không được đồng bộ (thường do logo quá lớn).</p>}
              </div>
              {conflicts.length > 0 && <Button
                  onClick={() =>
                    void taki.sync.openConflictsFolder().then((r) => {
                      if (!r.ok) toast("Không mở được: thư mục xung đột không phải thư mục thật (có thể là liên kết do người khác đặt).", "error");
                    })
                  }
                >
                  Mở thư mục xung đột
                </Button>}
            </div>
          )}
        </>
      )}

      <h2 className="st-h2">Được đồng bộ</h2>
      <ul className="st-p">
        {st.namespaces.map((ns) => (
          <li key={ns}>{SYNC_NS_LABEL[ns] ?? ns}</li>
        ))}
      </ul>
      <h2 className="st-h2">Không bao giờ đồng bộ</h2>
      <ul className="st-p">
        <li>Khóa API và cấu hình Trợ lý AI</li>
        <li>Đường dẫn tệp: danh sách Gần đây, thư mục xuất</li>
        <li>Bản nháp phục hồi, lịch sử phiên bản, nội dung tài liệu</li>
        <li>Cài đặt do tổ chức quản lý</li>
      </ul>
    </section>
  );
}
