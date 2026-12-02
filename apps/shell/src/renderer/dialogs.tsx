import { useEffect, useRef, useState } from "react";
import { EXPORTS, NATIVE_SAVE, replaceExt, type DocFormat, type EditorKind, type ExportFormat, type RecoverySnapshotMeta } from "@taki/core";
import { formatBytes, t } from "@taki/i18n";
import { Button, Icon, Modal } from "@taki/ui";
import type { ClassifiedFile } from "../shared/api";
import { FileBadge } from "./FileBadge";
import { formatWhen } from "./Home";

export interface ConfirmRequest {
  title: string;
  message: string;
  buttons: { id: string; label: string; primary?: boolean; danger?: boolean }[];
  resolve: (v: string | null) => void;
}

export function ConfirmDialog({ req }: { req: ConfirmRequest }) {
  return (
    <Modal title={req.title} onClose={() => req.resolve(null)}>
      <div className="dlg-confirm">
        <span className="dlg-q" aria-hidden="true">
          <Icon name="question" size={30} />
        </span>
        <div className="dlg-msg">{req.message}</div>
      </div>
      <div className="dlg-actions">
        {req.buttons.map((b) => (
          <Button key={b.id} variant={b.primary ? "primary" : b.danger ? "danger" : "default"} onClick={() => req.resolve(b.id)}>
            {b.label}
          </Button>
        ))}
        <Button onClick={() => req.resolve(null)}>{t("actions.cancel")}</Button>
      </div>
    </Modal>
  );
}

export function ConflictDialog({ name, onChoose }: { name: string; onChoose: (c: "copy" | "overwrite" | "reload" | "cancel") => void }) {
  return (
    <Modal
      title="Xung đột khi lưu"
      onClose={() => onChoose("cancel")}
      footer={
        <>
          <Button variant="primary" onClick={() => onChoose("copy")}>
            Lưu bản nháp thành bản sao…
          </Button>
          <Button onClick={() => onChoose("reload")}>Tải bản ngoài (bỏ nháp)</Button>
          <Button variant="danger" onClick={() => onChoose("overwrite")}>
            Vẫn ghi đè
          </Button>
          <Button onClick={() => onChoose("cancel")}>{t("actions.cancel")}</Button>
        </>
      }
    >
      <p>
        “{name}” đã bị chương trình khác thay đổi hoặc xóa sau khi bạn mở. Ứng dụng không tự ghi đè tệp mới hơn. Bản nháp của bạn vẫn được giữ nguyên.
      </p>
    </Modal>
  );
}

export function QuitDialog({ names, onCancel, onQuit }: { names: string[]; onCancel: () => void; onQuit: (keepDrafts: boolean) => void }) {
  return (
    <Modal
      title="Thoát TAKI Office Việt?"
      onClose={onCancel}
      footer={
        <>
          <Button variant="primary" onClick={onCancel}>
            Quay lại để lưu
          </Button>
          <Button onClick={() => onQuit(true)}>Thoát, giữ bản nháp phục hồi</Button>
          <Button variant="danger" onClick={() => onQuit(false)}>
            Thoát, bỏ thay đổi
          </Button>
        </>
      }
    >
      <p>{t("dialogs.quitDirtyBody", { count: names.length })}</p>
      <ul className="dlg-list">
        {names.map((n) => (
          <li key={n}>{n}</li>
        ))}
      </ul>
    </Modal>
  );
}

/** UI-23 · Khôi phục tài liệu. */
export function RecoveryDialog({ items, onAction, onClose }: { items: RecoverySnapshotMeta[]; onAction: (m: RecoverySnapshotMeta, a: "recover" | "original" | "discard") => void; onClose: () => void }) {
  const [sel, setSel] = useState(items[0]?.docId);
  const cur = items.find((x) => x.docId === sel) ?? items[0];
  return (
    <Modal
      title={t("dialogs.recoveryTitle")}
      onClose={onClose}
      wide
      footer={
        cur && (
          <>
            <Button variant="primary" onClick={() => onAction(cur, "recover")}>
              {t("dialogs.recoveryOpen")}
            </Button>
            <Button disabled={!cur.sourcePath} onClick={() => onAction(cur, "original")} title={cur.sourcePath ? "" : "Tài liệu chưa từng được lưu"}>
              {t("dialogs.recoveryOpenOriginal")}
            </Button>
            <Button onClick={() => onAction(cur, "discard")}>{t("dialogs.recoveryDiscard")}</Button>
          </>
        )
      }
    >
      <p className="dlg-sub">TAKI Office Việt đã tìm thấy các bản nháp (tự động lưu) cho những tài liệu chưa được lưu. Bạn có thể mở bản khôi phục, mở bản gốc hoặc bỏ bản nháp.</p>
      <div className="rc-list" role="listbox" aria-label="Bản nháp">
        {items.map((m) => (
          <button key={m.docId} type="button" role="option" aria-selected={m.docId === cur?.docId} className={`rc-item ${m.docId === cur?.docId ? "is-active" : ""}`} onClick={() => setSel(m.docId)}>
            <FileBadge format={m.format} size={44} />
            <span className="rc-text">
              <strong>{m.displayName}</strong>
              <span>
                Bản nháp: {formatWhen(m.time)} · revision {m.revision} · {formatBytes(m.size)}
              </span>
              <span>Đường dẫn gốc: {m.sourcePath ?? "Chưa lưu vào đĩa"}</span>
            </span>
          </button>
        ))}
      </div>
    </Modal>
  );
}

const STATUS_VIEW: Record<string, { icon: string; cls: string; label: string }> = {
  editable: { icon: "checkCircle", cls: "ok", label: "Sẵn sàng" },
  readOnly: { icon: "eye", cls: "ok", label: "Chỉ xem" },
  needsConversion: { icon: "warning", cls: "warn", label: "Cần chuyển đổi" },
  unsupported: { icon: "xCircle", cls: "bad", label: "Không mở được" },
};

/** UI-02 · Mở nhiều tệp và kết quả phân loại. */
export function OpenFilesDialog({ files, onOpen, onCancel }: { files: ClassifiedFile[]; onOpen: (paths: string[]) => void; onCancel: () => void }) {
  // "Cần chuyển đổi" (định dạng cũ/ODF/có macro) mở được thành bản sao OOXML.
  const ready = files.filter((f) => f.sniff.status === "editable" || f.sniff.status === "readOnly" || f.sniff.status === "needsConversion");
  return (
    <Modal
      title="Mở nhiều tệp"
      onClose={onCancel}
      wide
      footer={
        <>
          <Button onClick={onCancel}>{t("actions.cancel")}</Button>
          <Button variant="primary" disabled={!ready.length} onClick={() => onOpen(ready.map((f) => f.path))}>
            Mở {ready.length} tệp
          </Button>
        </>
      }
    >
      <p className="dlg-sub">
        Đã phân loại {files.length} tệp. {ready.length ? "Chọn mở các tệp sẵn sàng." : "Không có tệp nào mở được."}
      </p>
      <div className="of-table" role="table">
        <div className="of-tr of-th" role="row">
          <span role="columnheader">Tệp</span>
          <span role="columnheader">Loại</span>
          <span role="columnheader">Trạng thái</span>
          <span role="columnheader">Chi tiết</span>
        </div>
        {files.map((f) => {
          const locked = f.sniff.reasonKey === "sniff.encrypted" || f.sniff.reasonKey === "sniff.pdfEncrypted";
          const pdfPass = f.sniff.warnings.includes("encrypted");
          const v = locked ? { icon: "lock", cls: "warn", label: "Có bảo vệ" } : pdfPass ? { icon: "lock", cls: "ok", label: "Sẵn sàng · có mật khẩu" } : STATUS_VIEW[f.sniff.status];
          const detail = f.sniff.reasonKey
            ? t(f.sniff.reasonKey, { actual: (f.sniff.warnings[0] ?? "").toUpperCase() })
            : pdfPass
              ? t("sniff.encryptedWarning")
              : f.sniff.warnings.includes("macro")
              ? t("sniff.macroWarning")
              : f.sniff.warnings.includes("signature")
                ? t("sniff.signatureWarning")
                : `Có thể mở · ${formatBytes(f.size)}`;
          return (
            <div className="of-tr" role="row" key={f.path}>
              <span role="cell" className="of-name" title={f.path}>
                <FileBadge format={f.sniff.format ?? f.name.split(".").pop() ?? ""} size={22} />
                {f.name}
              </span>
              <span role="cell">{(f.sniff.format ?? f.name.split(".").pop() ?? "?").toUpperCase()}</span>
              <span role="cell" className={`of-status of-${v.cls}`}>
                <Icon name={v.icon} size={17} /> {v.label}
              </span>
              <span role="cell" className="of-detail">
                {detail}
              </span>
            </div>
          );
        })}
      </div>
    </Modal>
  );
}

export interface ExportJob {
  id: number;
  name: string;
  format: string;
  state: "running" | "done" | "failed" | "canceled";
  path?: string;
  error?: string;
}

const EXPORT_LABEL: Record<string, string> = { pdf: "PDF (.pdf)", docx: "DOCX (.docx)", xlsx: "XLSX (.xlsx)", pptx: "PPTX (.pptx)", html: "HTML (.html)", md: "MD (.md)", csv: "CSV (.csv)" };

/** UI-22 · In, xuất và tác vụ. */
export function ExportDialog({ editor, displayName, preview, jobs, onPreview, onExport, onClose, onShow, onClearDone }: {
  editor: EditorKind;
  displayName: string;
  preview: string | null;
  jobs: ExportJob[];
  onPreview: (f: ExportFormat) => void;
  onExport: (f: ExportFormat | DocFormat, name: string, openAfter: boolean) => void;
  onClose: () => void;
  onShow: (p: string) => void;
  onClearDone: () => void;
}) {
  const formats: (ExportFormat | DocFormat)[] = [...new Set([...(EXPORTS[editor] as string[]), NATIVE_SAVE[editor]])] as (ExportFormat | DocFormat)[];
  const [fmt, setFmt] = useState<ExportFormat | DocFormat>(formats.includes("pdf") ? "pdf" : formats[0]);
  const [name, setName] = useState(replaceExt(displayName, "." + fmt));
  const [openAfter, setOpenAfter] = useState(false);
  useEffect(() => {
    setName((n) => replaceExt(n, "." + fmt));
    if (fmt === "pdf") onPreview("pdf");
  }, [fmt, onPreview]);
  return (
    <Modal
      title="Xuất tệp"
      onClose={onClose}
      wide
      footer={
        <>
          <Button onClick={onClose}>Đóng</Button>
          <Button variant="primary" onClick={() => onExport(fmt, name, openAfter)}>
            Xuất…
          </Button>
        </>
      }
    >
      <div className="ex-grid">
        <div className="ex-formats" role="radiogroup" aria-label="Định dạng">
          <div className="ex-h">Định dạng</div>
          {formats.map((f) => (
            <button key={f} type="button" role="radio" aria-checked={f === fmt} className={`ex-fmt ${f === fmt ? "is-active" : ""}`} onClick={() => setFmt(f)}>
              <FileBadge format={f} size={22} /> {EXPORT_LABEL[f] ?? f}
            </button>
          ))}
        </div>
        <div className="ex-opts">
          <div className="ex-h">Phạm vi</div>
          <label className="ex-radio">
            <input type="radio" checked readOnly /> Toàn bộ tài liệu
          </label>
          <p className="ex-note">Bản xuất được chốt từ trạng thái hiện tại; tệp nguồn không bị thay đổi.</p>
          <label className="tk-field">
            <span className="tk-field-label">Tên tệp</span>
            <input className="tk-input" value={name} onChange={(e) => setName(e.target.value)} />
          </label>
          <p className="ex-note">Thư mục lưu được chọn trong hộp thoại hệ thống sau khi bấm Xuất (mặc định theo Cài đặt).</p>
          <label className="ex-check">
            <input type="checkbox" checked={openAfter} onChange={(e) => setOpenAfter(e.target.checked)} /> Mở tệp sau khi xuất
          </label>
        </div>
        <div className="ex-preview">
          <div className="ex-h">Xem trước khi in</div>
          {fmt === "pdf" ? (
            preview ? <PagePreview html={preview} /> : <div className="ex-empty">Đang dựng bản xem trước…</div>
          ) : (
            <div className="ex-empty">
              <FileBadge format={fmt} size={64} />
              <span>Không có xem trước cho định dạng này.</span>
            </div>
          )}
        </div>
      </div>
      <div className="ex-queue">
        <div className="ex-queue-head">
          <strong>Hàng đợi xuất ({jobs.length} tác vụ)</strong>
          <Button onClick={onClearDone} disabled={!jobs.some((j) => j.state !== "running")}>
            Xóa hoàn tất
          </Button>
        </div>
        {!jobs.length && <div className="ex-note">Chưa có tác vụ trong phiên này.</div>}
        {jobs.map((j) => (
          <div key={j.id} className="ex-job">
            <FileBadge format={j.format} size={28} />
            <div className="ex-job-text">
              <strong>{j.name}</strong>
              <span>{j.path ?? (j.error ? `Lỗi: ${j.error}` : "—")}</span>
            </div>
            <span className={`ex-state ex-${j.state}`}>
              {j.state === "done" ? (
                <>
                  <Icon name="checkCircle" size={16} /> Hoàn tất
                </>
              ) : j.state === "running" ? (
                <>
                  <Icon name="clock" size={16} /> Đang xử lý…
                </>
              ) : j.state === "canceled" ? (
                "Đã hủy"
              ) : (
                <>
                  <Icon name="xCircle" size={16} /> Thất bại
                </>
              )}
            </span>
            {j.path && (
              <button type="button" className="tk-tool" aria-label="Mở thư mục" onClick={() => onShow(j.path!)}>
                <Icon name="folder" size={17} />
              </button>
            )}
          </div>
        ))}
      </div>
    </Modal>
  );
}

/** Xem trước trang in thu nhỏ vừa khung (A4 ≈ 794 px rộng), cuộn được để xem các trang sau. */
function PagePreview({ html }: { html: string }) {
  const box = useRef<HTMLDivElement>(null);
  const [scale, setScale] = useState(0.34);
  useEffect(() => {
    const el = box.current;
    if (!el) return;
    const ro = new ResizeObserver(() => setScale(Math.max(0.2, (el.clientWidth - 2) / 794)));
    ro.observe(el);
    return () => ro.disconnect();
  }, []);
  return (
    <div className="ex-page" ref={box}>
      <iframe title="Xem trước" sandbox="" srcDoc={html} style={{ width: 794, height: `${100 / scale}%`, transform: `scale(${scale})` }} />
    </div>
  );
}

/** Lịch sử phiên bản (CORE-12): khôi phục luôn mở thành bản sao, không ghi đè tệp. */
export function HistoryDialog({ name, items, onOpen, onClose }: { name: string; items: { id: string; time: number; size: number }[]; onOpen: (id: string) => void; onClose: () => void }) {
  return (
    <Modal title={`Lịch sử phiên bản — ${name}`} onClose={onClose} wide footer={<Button onClick={onClose}>Đóng</Button>}>
      <p className="dlg-sub">Mỗi lần Lưu đè, bản trước đó được giữ lại (tối đa 20 bản mỗi tệp, tổng 300 MB). Mở một phiên bản sẽ tạo bản sao chưa đặt tên — tệp hiện tại không bị thay đổi.</p>
      {!items.length && <div className="hm-empty">Chưa có phiên bản cũ. Lịch sử bắt đầu từ lần Lưu đè đầu tiên trong ứng dụng.</div>}
      <div className="hi-list">
        {items.map((h, i) => (
          <div key={h.id} className="hi-item">
            <Icon name="clock" size={18} />
            <div>
              <strong>{formatWhen(h.time)}</strong>
              <span>
                {formatBytes(h.size)}
                {i === 0 ? " · bản ngay trước lần lưu gần nhất" : ""}
              </span>
            </div>
            <Button onClick={() => onOpen(h.id)}>Mở thành bản sao</Button>
          </div>
        ))}
      </div>
    </Modal>
  );
}
