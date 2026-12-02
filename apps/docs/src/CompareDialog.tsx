import { useState } from "react";
import { compareHtml, exportDocx, importDocx, resolveRevisions, type CompareResult, type ExportOptions } from "@taki/docx-engine";
import { sanitizeHtml } from "@taki/markup";
import { Banner, Button, Field, Modal, type EditorHost } from "@taki/ui";

/** So sánh (DOC-07): kết quả là tài liệu MỚI có đánh dấu; hai bản nguồn không đổi. */
export function CompareDialog({ currentHtml, currentName, setup, host, onClose }: { currentHtml: string; currentName: string; setup: ExportOptions; host: EditorHost; onClose: () => void }) {
  const [other, setOther] = useState<{ name: string; html: string } | null>(null);
  const [currentIsNew, setCurrentIsNew] = useState(true);
  const [result, setResult] = useState<CompareResult | null>(null);
  const [err, setErr] = useState("");
  const [busy, setBusy] = useState(false);
  const run = (o = other, isNew = currentIsNew) => {
    if (!o) return;
    const cur = resolveRevisions(currentHtml, "accept");
    const oth = resolveRevisions(o.html, "accept");
    setResult(isNew ? compareHtml(oth, cur) : compareHtml(cur, oth));
  };
  const base = currentName.replace(/\.docx$/i, "");
  return (
    <Modal
      title="So sánh tài liệu"
      wide
      onClose={onClose}
      footer={
        <>
          <Button onClick={onClose}>Đóng</Button>
          <Button
            variant="primary"
            disabled={!result || busy}
            onClick={async () => {
              if (!result) return;
              setBusy(true);
              try {
                await host.saveOutput("docx", await exportDocx(result.html, setup), `${base} - so sánh.docx`);
              } finally {
                setBusy(false);
              }
            }}
          >
            Lưu kết quả thành DOCX…
          </Button>
        </>
      }
    >
      <Field label="Tài liệu để so sánh (DOCX)">
        <input
          type="file"
          accept=".docx"
          onChange={async (e) => {
            const f = e.target.files?.[0];
            if (!f) return;
            setErr("");
            try {
              const r = await importDocx(new Uint8Array(await f.arrayBuffer()));
              const o = { name: f.name, html: r.html };
              setOther(o);
              run(o);
            } catch {
              setErr("Không đọc được tệp DOCX này.");
            }
          }}
        />
      </Field>
      <label className="dx-check">
        <input
          type="checkbox"
          checked={currentIsNew}
          onChange={(e) => {
            setCurrentIsNew(e.target.checked);
            run(other, e.target.checked);
          }}
        />
        Tài liệu đang mở là bản <strong>mới</strong> (bỏ chọn nếu là bản cũ)
      </label>
      {err && <Banner kind="error">{err}</Banner>}
      {result && (
        <>
          <p className="dx-mm-sub">
            {other?.name} ↔ {currentName}: <span className="dx-ins">{result.stats.inserted} đoạn thêm</span> · <span className="dx-del">{result.stats.deleted} đoạn bớt</span> · {result.stats.modified} đoạn sửa ·{" "}
            {result.stats.unchanged} đoạn giữ nguyên
          </p>
          <div className="dx-mm-preview dx-doc dx-compare" dangerouslySetInnerHTML={{ __html: sanitizeHtml(result.html) }} />
          <p className="dx-mm-note">Kết quả là tài liệu mới có đánh dấu theo dõi thay đổi (tác giả “So sánh”). Hai tệp nguồn không bị thay đổi.</p>
        </>
      )}
    </Modal>
  );
}
