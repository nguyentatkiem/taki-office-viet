import { useMemo, useState } from "react";
import { acceptAllChanges, fillMergeFields, mergeDocx, mergeFieldsIn, recordsFromTable, type ExportOptions, type MergeRecord } from "@taki/docx-engine";
import { decodeText, detectDelimiter, parseCsv } from "@taki/vn-tools";
import { sanitizeHtml } from "@taki/markup";
import { Banner, Button, Field, Modal, getOrgPolicy, type EditorHost } from "@taki/ui";
import { orgProfiles } from "@taki/core";

/** Nguồn dữ liệu trộn thư đã đọc. */
export interface MergeData {
  name: string;
  header: string[];
  records: MergeRecord[];
}

/** Đọc CSV/TSV/XLSX thành bảng (dòng đầu là tiêu đề). */
export async function readMergeFile(file: File, sheetName?: string): Promise<MergeData & { sheets?: string[] }> {
  const bytes = new Uint8Array(await file.arrayBuffer());
  if (/\.xlsx$/i.test(file.name)) {
    const { loadXlsx, formatValue, key, usedExtent } = await import("@taki/xlsx-gateway");
    const { model } = await loadXlsx(bytes);
    const visible = model.sheets.filter((s) => s.state === "visible");
    const sheet = visible.find((s) => s.name === sheetName) ?? visible[0];
    if (!sheet) throw new Error("Workbook không có trang tính hiển thị.");
    const ext = usedExtent(sheet);
    const rows: string[][] = [];
    for (let r = 0; r < ext.rows; r++) {
      const row: string[] = [];
      for (let c = 0; c < ext.cols; c++) row.push(formatValue(sheet.cells.get(key(r, c))));
      rows.push(row);
    }
    const header = (rows[0] ?? []).map((h, i) => h.trim() || `Cột ${i + 1}`);
    return { name: `${file.name} › ${sheet.name}`, header, records: recordsFromTable(header, rows.slice(1)), sheets: visible.map((s) => s.name) };
  }
  const dec = decodeText(bytes);
  const table = parseCsv(dec.text, /\.tsv$/i.test(file.name) ? "\t" : detectDelimiter(dec.text));
  const header = (table[0] ?? []).map((h, i) => h.trim() || `Cột ${i + 1}`);
  return { name: file.name, header, records: recordsFromTable(header, table.slice(1)) };
}

const PROFILE_FIELDS: [string, string][] = [
  ["name", "Tên doanh nghiệp"],
  ["taxCode", "Mã số thuế"],
  ["address", "Địa chỉ"],
  ["phone", "Điện thoại"],
  ["email", "Email"],
  ["signer", "Người ký"],
  ["signerTitle", "Chức vụ"],
];

/** Hồ sơ doanh nghiệp (VN-04) làm nguồn trộn: mỗi hồ sơ một bản ghi. */
export async function readProfiles(): Promise<MergeData | null> {
  const bridge = (window as unknown as { taki?: { kv?: { get(ns: string): Promise<unknown> } } }).taki;
  if (!bridge?.kv) return null;
  const store = (await bridge.kv.get("profiles").catch(() => null)) as { profiles?: Record<string, unknown>[] } | null;
  // Hồ sơ do tổ chức cấp (ORG-01) đứng đầu, chỉ đọc.
  const list: Record<string, unknown>[] = [...orgProfiles(getOrgPolicy()), ...(store?.profiles ?? [])];
  if (!list.length) return null;
  const header = PROFILE_FIELDS.map(([, label]) => label);
  return { name: "Hồ sơ doanh nghiệp", header, records: list.map((p) => Object.fromEntries(PROFILE_FIELDS.map(([k, label]) => [label, String(p[k] ?? "")]))) };
}

/** Hộp thoại trộn thư: xem trước từng bản ghi, cảnh báo trường thiếu, tạo một DOCX (mỗi bản ghi một trang). */
export function MailMergeDialog({ html: rawHtml, data, setup, baseName, host, onClose }: { html: string; data: MergeData; setup: ExportOptions; baseName: string; host: EditorHost; onClose: () => void }) {
  // Mẫu có thay đổi theo dõi: trộn trên bản đã chấp nhận hết (không chép lịch sử sửa vào từng thư).
  const accepted = useMemo(() => acceptAllChanges(rawHtml), [rawHtml]);
  const html = accepted.html;
  const fields = useMemo(() => mergeFieldsIn(html), [html]);
  const [i, setI] = useState(0);
  const [busy, setBusy] = useState(false);
  const n = data.records.length;
  const preview = n ? fillMergeFields(html, data.records[Math.min(i, n - 1)]) : { html, missing: fields };
  const unknown = fields.filter((f) => !data.header.includes(f));
  const missingCount = data.records.filter((r) => fillMergeFields(html, r).missing.length).length;
  const run = async () => {
    setBusy(true);
    try {
      const r = await mergeDocx(html, data.records, { ...setup, mode: "single" });
      await host.saveOutput("docx", r.bytes, `${baseName} - trộn thư.docx`);
    } catch (e) {
      host.notify(`Không trộn được: ${(e as Error).message}`, "error");
    } finally {
      setBusy(false);
    }
  };
  return (
    <Modal
      title="Trộn thư"
      wide
      onClose={onClose}
      footer={
        <>
          <Button onClick={onClose}>Đóng</Button>
          <Button variant="primary" disabled={!n || !fields.length || busy} onClick={() => void run()}>
            {busy ? "Đang tạo…" : `Tạo ${n} bản (một DOCX)…`}
          </Button>
        </>
      }
    >
      <p className="dx-mm-sub">
        Nguồn: <strong>{data.name}</strong> · {n} bản ghi · {fields.length} trường trong tài liệu
      </p>
      {accepted.count > 0 && (
        <Banner kind="warning">Mẫu đang có {accepted.count} thay đổi được theo dõi — khi trộn, mọi thay đổi được coi là đã chấp nhận (phần xóa bị bỏ, phần chèn giữ lại). Tài liệu gốc không bị sửa.</Banner>
      )}
      {!fields.length && <Banner kind="warning">Tài liệu chưa có trường trộn. Dùng Tham chiếu → Chèn trường để thêm «Tên cột».</Banner>}
      {unknown.length > 0 && <Banner kind="warning">Trường không có trong nguồn dữ liệu: {unknown.map((f) => `«${f}»`).join(", ")}.</Banner>}
      {missingCount > 0 && <Banner kind="info">{missingCount} bản ghi thiếu giá trị ở ít nhất một trường — chỗ thiếu được giữ nguyên «Tên trường».</Banner>}
      <div className="dx-mm-nav" role="group" aria-label="Xem trước theo bản ghi">
        <Button disabled={i <= 0} onClick={() => setI((x) => Math.max(0, x - 1))} aria-label="Bản ghi trước">
          ‹
        </Button>
        <span aria-live="polite">
          Bản ghi {n ? Math.min(i, n - 1) + 1 : 0} / {n}
        </span>
        <Button disabled={i >= n - 1} onClick={() => setI((x) => Math.min(n - 1, x + 1))} aria-label="Bản ghi sau">
          ›
        </Button>
        {preview.missing.length > 0 && <span className="dx-mm-missing">Thiếu: {preview.missing.join(", ")}</span>}
      </div>
      <div className="dx-mm-preview dx-doc" dangerouslySetInnerHTML={{ __html: sanitizeHtml(preview.html) }} />
      <p className="dx-mm-note">Bản này tạo một tệp DOCX, mỗi bản ghi một trang. Tạo nhiều tệp riêng (ZIP) có trong dòng lệnh; giao diện chưa hỗ trợ lưu ZIP.</p>
    </Modal>
  );
}

/** Chọn nguồn dữ liệu (tệp hoặc hồ sơ). */
export function MergeSourceDialog({ onLoaded, onClose }: { onLoaded: (d: MergeData) => void; onClose: () => void }) {
  const [err, setErr] = useState("");
  const [file, setFile] = useState<File | null>(null);
  const [sheets, setSheets] = useState<string[] | null>(null);
  const [sheet, setSheet] = useState<string>("");
  const load = async (f: File, s?: string) => {
    setErr("");
    try {
      const d = await readMergeFile(f, s);
      if (d.sheets && d.sheets.length > 1) setSheets(d.sheets);
      if (!d.records.length) throw new Error("Không có dòng dữ liệu nào (dòng đầu là tiêu đề).");
      onLoaded(d);
    } catch (e) {
      setErr((e as Error).message);
    }
  };
  return (
    <Modal title="Nguồn dữ liệu trộn thư" onClose={onClose} footer={<Button onClick={onClose}>Hủy</Button>}>
      <Field label="Tệp CSV, TSV hoặc XLSX" hint="Dòng đầu tiên là tên cột. Mã số (MST, điện thoại) được giữ nguyên dạng chữ.">
        <input
          type="file"
          accept=".csv,.tsv,.xlsx"
          onChange={(e) => {
            const f = e.target.files?.[0];
            if (!f) return;
            setFile(f);
            void load(f);
          }}
        />
      </Field>
      {sheets && file && (
        <Field label="Trang tính">
          <select
            className="tk-select"
            value={sheet}
            onChange={(e) => {
              setSheet(e.target.value);
              void load(file, e.target.value);
            }}
          >
            {sheets.map((s) => (
              <option key={s}>{s}</option>
            ))}
          </select>
        </Field>
      )}
      <Button
        onClick={async () => {
          const d = await readProfiles();
          if (d) onLoaded(d);
          else setErr("Chưa có hồ sơ doanh nghiệp. Tạo hồ sơ trong Công cụ → Hồ sơ và điền mẫu.");
        }}
      >
        Dùng hồ sơ doanh nghiệp
      </Button>
      {err && <Banner kind="error">{err}</Banner>}
    </Modal>
  );
}
