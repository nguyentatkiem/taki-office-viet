import { useMemo, useState } from "react";
import { Button, Modal } from "@taki/ui";
import { applySchema, isAmbiguousDate, isAmbiguousNumber, looksLikeFormula, suggestSchema, type ColumnSpec, type CsvEncoding, type Delimiter, type ImportResult } from "@taki/vn-tools";
import { csvToModel, formatCellValue, previewCsv, type CsvImportOutcome } from "@taki/xlsx-gateway";

type TypeChoice = "text" | "number" | "integerVND" | "date-dmy" | "date-mdy" | "skip";

const TYPE_LABEL: Record<TypeChoice, string> = {
  text: "Văn bản",
  number: "Số",
  integerVND: "Số nguyên VND",
  "date-dmy": "Ngày dd/MM/yyyy",
  "date-mdy": "Ngày MM/dd/yyyy",
  skip: "Bỏ qua",
};

const DELIMS: { v: Delimiter; label: string }[] = [
  { v: ";", label: "Chấm phẩy ( ; )" },
  { v: ",", label: "Phẩy ( , )" },
  { v: "\t", label: "Tab" },
  { v: "|", label: "Gạch đứng ( | )" },
];
const ENCODINGS: { v: CsvEncoding; label: string }[] = [
  { v: "utf-8", label: "UTF-8" },
  { v: "utf-16le", label: "UTF-16 LE" },
  { v: "utf-16be", label: "UTF-16 BE" },
  { v: "windows-1258", label: "Windows-1258 (Tiếng Việt)" },
  { v: "windows-1252", label: "Windows-1252" },
];

const toChoice = (s: ColumnSpec): TypeChoice => (s.type === "date" ? (s.datePolicy === "mdy" ? "date-mdy" : "date-dmy") : (s.type as TypeChoice));
const toSpec = (name: string, t: TypeChoice, numberPolicy: "vi" | "en" = "vi"): ColumnSpec =>
  t === "date-dmy" ? { name, type: "date", datePolicy: "dmy" } : t === "date-mdy" ? { name, type: "date", datePolicy: "mdy" } : { name, type: t, numberPolicy };

export interface CsvImportDone {
  outcome: CsvImportOutcome;
  target: "current" | "new";
}

export function CsvImportDialog(props: {
  bytes: Uint8Array | null;
  fileName: string;
  /** open: mở tệp CSV thành workbook · insert: nhập vào workbook đang mở. */
  mode: "open" | "insert";
  defaultDelimiter?: Delimiter;
  onCancel(): void;
  onImport(done: CsvImportDone): void;
}) {
  const [bytes, setBytes] = useState<Uint8Array | null>(props.bytes);
  const [fileName, setFileName] = useState(props.fileName);
  const [step, setStep] = useState(props.bytes ? 2 : 1);
  const initial = useMemo(() => (props.bytes ? previewCsv(props.bytes, { delimiter: props.defaultDelimiter }) : null), [props.bytes, props.defaultDelimiter]);
  const [delimiter, setDelimiter] = useState<Delimiter>(initial?.delimiter ?? ",");
  const [encoding, setEncoding] = useState<CsvEncoding>(initial?.encoding ?? "utf-8");
  const [hasHeader, setHasHeader] = useState(true);
  const [types, setTypes] = useState<Record<number, TypeChoice>>({});
  const [numPolicy, setNumPolicy] = useState<"vi" | "en">("vi");
  const [target, setTarget] = useState<"current" | "new">(props.mode === "insert" ? "new" : "new");
  const [rejectedSheet, setRejectedSheet] = useState(true);
  const [confirmed, setConfirmed] = useState(false);

  const parsed = useMemo(() => (bytes ? previewCsv(bytes, { delimiter, encoding }) : null), [bytes, delimiter, encoding]);
  const table = parsed?.table ?? [];
  const width = Math.max(0, ...table.slice(0, 200).map((r) => r.length));
  const header = Array.from({ length: width }, (_, i) => (hasHeader ? table[0]?.[i] : undefined) || `Cột ${i + 1}`);
  const body = hasHeader ? table.slice(1) : table;
  const suggested = useMemo(() => suggestSchema(header, body), [table, hasHeader]); // eslint-disable-line react-hooks/exhaustive-deps
  const choice = (i: number): TypeChoice => types[i] ?? toChoice(suggested[i] ?? { name: "", type: "text" });
  const schema: ColumnSpec[] = header.map((h, i) => toSpec(h, choice(i), numPolicy));

  const result: ImportResult | null = useMemo(() => {
    if (!table.length) return null;
    const lines = parsed?.lines ?? [];
    return applySchema([header, ...body], { hasHeader: true, schema, lines: hasHeader ? lines.slice(1) : lines });
  }, [table, hasHeader, JSON.stringify(schema)]); // eslint-disable-line react-hooks/exhaustive-deps

  const warnings = useMemo(() => {
    const w: string[] = [];
    schema.forEach((s, i) => {
      const vals = body.map((r) => (r[i] ?? "").trim()).filter(Boolean);
      if (s.type === "date") {
        const amb = vals.find(isAmbiguousDate);
        if (amb) {
          const [a, b, c] = amb.split(/[/.\-]/);
          const yy = c.length === 2 ? `20${c}` : c;
          w.push(`Cột "${s.name}" có giá trị "${amb}" có thể được hiểu là ${a.padStart(2, "0")}/${b.padStart(2, "0")}/${yy} (dd/MM/yyyy) hoặc ${b.padStart(2, "0")}/${a.padStart(2, "0")}/${yy} (MM/dd/yyyy). Vui lòng xác nhận định dạng.`);
        }
      }
      if (s.type === "number" || s.type === "integerVND") {
        const amb = vals.find(isAmbiguousNumber);
        if (amb) w.push(`Cột "${s.name}" có giá trị "${amb}" có thể là số theo kiểu Việt Nam (dấu chấm phân nhóm) hoặc kiểu quốc tế (dấu chấm thập phân). Đang dùng: ${numPolicy === "vi" ? "kiểu Việt Nam" : "kiểu quốc tế"}.`);
      }
      if (s.type === "text" && vals.some((v) => /^0\d+$/.test(v))) {
        /* giữ số 0 đầu — không cần cảnh báo */
      }
    });
    const formulaLike = body.slice(0, 2000).flatMap((r, ri) => r.map((v, ci) => (looksLikeFormula(v) && schema[ci]?.type === "text" ? `${header[ci]} (dòng ${ri + (hasHeader ? 2 : 1)})` : null))).filter(Boolean);
    if (formulaLike.length) w.push(`${formulaLike.length} ô bắt đầu bằng = + - @ (ví dụ ${formulaLike.slice(0, 2).join(", ")}) sẽ được giữ dạng văn bản, không chạy như công thức.`);
    return w;
  }, [JSON.stringify(schema), table, numPolicy]); // eslint-disable-line react-hooks/exhaustive-deps

  const ambiguous = warnings.some((w) => w.includes("Vui lòng xác nhận") || w.includes("có thể là số"));

  const pickFile = async (f: File | undefined) => {
    if (!f) return;
    const b = new Uint8Array(await f.arrayBuffer());
    const pv = previewCsv(b);
    setBytes(b);
    setFileName(f.name);
    setDelimiter(pv.delimiter);
    setEncoding(pv.encoding);
    setTypes({});
    setStep(2);
  };

  const doImport = () => {
    if (!bytes) return;
    const outcome = csvToModel(bytes, { delimiter, encoding, hasHeader, schema, rejectedSheet, sheetName: fileName.replace(/\.(csv|tsv|txt)$/i, "").slice(0, 31) || "Dữ liệu" });
    props.onImport({ outcome, target });
  };

  const preview = (result?.rows ?? []).slice(0, 20);
  const visibleCols = schema.map((s, i) => ({ s, i })).filter((x) => x.s.type !== "skip");

  return (
    <Modal
      title="Nhập dữ liệu CSV"
      wide
      onClose={props.onCancel}
      footer={
        <>
          {step === 2 && props.mode === "open" && (
            <Button variant="ghost" onClick={props.onCancel} title="Mở như văn bản thô, mọi cột là Văn bản">
              Mở dạng văn bản thô
            </Button>
          )}
          <span style={{ flex: 1 }} />
          {step > 1 && !(step === 2 && props.bytes) && <Button onClick={() => setStep(step - 1)}>Quay lại</Button>}
          {step === 1 && <Button onClick={props.onCancel}>Hủy</Button>}
          {step === 2 && (
            <Button variant="primary" disabled={!table.length} onClick={() => setStep(3)}>
              Tiếp tục
            </Button>
          )}
          {step === 3 && (
            <Button variant="primary" disabled={!result || (ambiguous && !confirmed)} onClick={doImport} title={ambiguous && !confirmed ? "Hãy xác nhận định dạng trước khi nhập" : undefined}>
              Nhập dữ liệu
            </Button>
          )}
        </>
      }
    >
      <ol className="xs-stepper" aria-label="Các bước nhập">
        {["Chọn tệp", "Thiết lập dữ liệu", "Xem trước và nhập"].map((s, i) => (
          <li key={s} className={step === i + 1 ? "is-current" : step > i + 1 ? "is-done" : ""} aria-current={step === i + 1 ? "step" : undefined}>
            <span className="xs-stepnum">{i + 1}</span>
            {s}
          </li>
        ))}
      </ol>

      {step === 1 && (
        <div className="xs-step">
          <p>Chọn tệp CSV/TSV trên máy. Dữ liệu chỉ được xử lý trên máy của bạn.</p>
          <input type="file" accept=".csv,.tsv,.txt,text/csv" aria-label="Chọn tệp CSV" onChange={(e) => pickFile(e.target.files?.[0])} />
        </div>
      )}

      {step === 2 && (
        <div className="xs-step">
          <p className="xs-muted">
            Tệp: <strong>{fileName}</strong> · {table.length} dòng (kể cả tiêu đề) · {width} cột
          </p>
          <div className="xs-formrow">
            <label>
              Dấu phân cách
              <select className="tk-select" value={delimiter} onChange={(e) => { setDelimiter(e.target.value as Delimiter); setTypes({}); }}>
                {DELIMS.map((d) => (
                  <option key={d.label} value={d.v}>{d.label}</option>
                ))}
              </select>
            </label>
            <label>
              Bảng mã
              <select className="tk-select" value={encoding} onChange={(e) => setEncoding(e.target.value as CsvEncoding)}>
                {ENCODINGS.map((d) => (
                  <option key={d.v} value={d.v}>{d.label}{d.v === parsed?.encoding && parsed?.bom ? " (BOM)" : ""}</option>
                ))}
              </select>
            </label>
            <label>
              Kiểu số
              <select className="tk-select" value={numPolicy} onChange={(e) => setNumPolicy(e.target.value as "vi" | "en")}>
                <option value="vi">1.234.567,89 (Việt Nam)</option>
                <option value="en">1,234,567.89 (quốc tế)</option>
              </select>
            </label>
            <label className="xs-check">
              <input type="checkbox" checked={hasHeader} onChange={(e) => { setHasHeader(e.target.checked); setTypes({}); }} />
              Dòng đầu là tiêu đề
            </label>
          </div>
          <div className="xs-tablewrap">
            <table className="xs-ptable">
              <thead>
                <tr>
                  <th>Cột</th>
                  <th>Giá trị mẫu</th>
                  <th>Kiểu dữ liệu</th>
                </tr>
              </thead>
              <tbody>
                {header.map((h, i) => {
                  const samples = body.slice(0, 3).map((r) => r[i] ?? "").filter(Boolean);
                  const sug = suggested[i];
                  return (
                    <tr key={i}>
                      <td><strong>{h}</strong></td>
                      <td className="xs-mono">{samples.join(" · ")}</td>
                      <td>
                        <select className="tk-select" aria-label={`Kiểu của cột ${h}`} value={choice(i)} onChange={(e) => setTypes({ ...types, [i]: e.target.value as TypeChoice })}>
                          {(Object.keys(TYPE_LABEL) as TypeChoice[]).map((t) => (
                            <option key={t} value={t}>{TYPE_LABEL[t]}</option>
                          ))}
                        </select>{" "}
                        {sug?.ambiguous && <span className="xs-badge is-warn">mơ hồ</span>}
                        {sug?.leadingZeros && <span className="xs-badge">giữ số 0 đầu</span>}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {step === 3 && result && (
        <div className="xs-step">
          {warnings.length > 0 && (
            <div className="xs-warnbox" role="alert">
              <strong>Cần kiểm tra</strong>
              <ul>
                {warnings.map((w) => (
                  <li key={w}>{w}</li>
                ))}
              </ul>
              {ambiguous && (
                <label className="xs-check">
                  <input type="checkbox" checked={confirmed} onChange={(e) => setConfirmed(e.target.checked)} /> Tôi đã kiểm tra và xác nhận định dạng ở bước 2
                </label>
              )}
            </div>
          )}
          <div className="xs-schemabox">
            <strong>Sơ đồ dữ liệu (Schema)</strong>
            <ul>
              {schema.map((s, i) => (
                <li key={i}>
                  {s.name} → <em>{TYPE_LABEL[choice(i)]}</em>
                </li>
              ))}
            </ul>
          </div>
          <p>
            Sẽ nhập <strong>{result.importedCount}</strong> dòng hợp lệ
            {result.rejectedRows.length > 0 && (
              <>
                , <strong className="xs-danger">{result.rejectedRows.length}</strong> dòng lỗi
              </>
            )}
            .
          </p>
          <div className="xs-sidebyside">
            <div>
              <h4>Dữ liệu nguồn (CSV)</h4>
              <div className="xs-tablewrap">
                <table className="xs-ptable">
                  <thead>
                    <tr>{header.map((h, i) => <th key={i}>{h}</th>)}</tr>
                  </thead>
                  <tbody>
                    {body.slice(0, 20).map((r, ri) => (
                      <tr key={ri}>{header.map((_, ci) => <td key={ci} className="xs-mono">{r[ci] ?? ""}</td>)}</tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
            <div className="xs-arrow" aria-hidden="true">→</div>
            <div>
              <h4>Dữ liệu sau khi phân tích</h4>
              <div className="xs-tablewrap">
                <table className="xs-ptable">
                  <thead>
                    <tr>{visibleCols.map(({ s, i }) => <th key={i}>{s.name}</th>)}</tr>
                  </thead>
                  <tbody>
                    {preview.map((r, ri) => (
                      <tr key={ri}>
                        {r.map((v, ci) => {
                          const t = visibleCols[ci]?.s.type;
                          const text = v === null ? "" : v instanceof Date ? formatCellValue(v, "dd/mm/yyyy") : typeof v === "number" ? formatCellValue(v, t === "integerVND" ? '#,##0 "₫"' : undefined) : String(v);
                          return <td key={ci} className={typeof v === "number" || v instanceof Date ? "is-num" : ""}>{text}</td>;
                        })}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
          {result.errors.length > 0 && (
            <details className="xs-errors">
              <summary>Danh sách lỗi ({result.errors.length})</summary>
              <ul>
                {result.errors.slice(0, 100).map((e, i) => (
                  <li key={i}>
                    Dòng {e.line}, cột “{e.column}”: “{e.value}” — {REASON[e.reason] ?? e.reason}
                  </li>
                ))}
              </ul>
            </details>
          )}
          <div className="xs-formrow">
            <label>
              Nhập vào:
              <select className="tk-select" value={target} disabled={props.mode === "open"} onChange={(e) => setTarget(e.target.value as "current" | "new")}>
                {props.mode === "insert" && <option value="current">Trang tính hiện tại (từ ô đang chọn)</option>}
                <option value="new">{props.mode === "open" ? "Bảng tính mới" : "Trang tính mới"}</option>
              </select>
            </label>
            {result.rejectedRows.length > 0 && (
              <label className="xs-check">
                <input type="checkbox" checked={rejectedSheet} onChange={(e) => setRejectedSheet(e.target.checked)} />
                Đưa dòng lỗi sang trang tính “Dòng lỗi”
              </label>
            )}
          </div>
        </div>
      )}
    </Modal>
  );
}

export const REASON: Record<string, string> = {
  number: "không phải số hợp lệ",
  notInteger: "không phải số nguyên",
  date: "không phải ngày hợp lệ",
  invalidDate: "ngày không tồn tại",
};

export function ImportSummary({ result, onClose }: { result: ImportResult; onClose(): void }) {
  return (
    <Modal title="Kết quả nhập" onClose={onClose} footer={<Button variant="primary" onClick={onClose}>Đóng</Button>}>
      <p>
        Đã nhập <strong>{result.importedCount}</strong> dòng, <strong>{result.rejectedRows.length}</strong> dòng lỗi.
      </p>
      {result.errors.length > 0 && (
        <ul className="xs-errlist">
          {result.errors.slice(0, 50).map((e, i) => (
            <li key={i}>
              Dòng {e.line}, cột “{e.column}”: “{e.value}” — {REASON[e.reason] ?? e.reason}
            </li>
          ))}
        </ul>
      )}
      {result.formulaWarnings.length > 0 && <p className="xs-muted">{result.formulaWarnings.length} ô trông như công thức được giữ dạng văn bản.</p>}
    </Modal>
  );
}
