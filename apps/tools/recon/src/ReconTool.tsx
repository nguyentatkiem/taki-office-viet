import { useEffect, useMemo, useRef, useState } from "react";
import {
  ADAPTERS,
  CHANNEL_LABEL,
  FIELD_LABEL,
  LINE_STATUSES,
  adapterById,
  applyMapping,
  buildReportPptx,
  computeTotals,
  detectSchema,
  exportWorkbook,
  fmtMoney,
  missingRequired,
  periodLabel,
  readTable,
  reconcile,
  shopsOf,
  toIsoDate,
  toMinor,
  type Channel,
  type DatePolicy,
  type Detection,
  type Field,
  type FileConfig,
  type LineStatus,
  type Mapping,
  type NormalizedRow,
  type RawTable,
  type ReconLine,
  type ReconResult,
  type RowError,
  type SourceRef,
} from "@taki/recon";
import { Banner, Button, Icon, Modal, type ToolProps } from "@taki/ui";
import { vnIncludes } from "@taki/vn-tools";

interface SrcFile {
  id: string;
  name: string;
  size: number;
  table: RawTable & { sheets?: string[]; headerLineNo?: number };
  bytes: Uint8Array;
  detection: Detection;
  cfg: FileConfig;
  confirmed: boolean;
  ambiguousDates: number;
}

type Step = 1 | 2 | 3 | 4 | 5;
const STEPS: [Step, string][] = [
  [1, "Chọn nguồn"],
  [2, "Thiết lập kỳ"],
  [3, "Đối soát"],
  [4, "Kết quả"],
  [5, "Báo cáo"],
];
const KV_MAPPINGS = "recon.mappings";
const FIELDS: Exclude<Field, "fee">[] = ["orderId", "shop", "orderDate", "orderAmount", "refund", "status", "currency", "settleDate", "paidAmount", "payout"];
const THEMES: [string, string][] = [
  ["1A5FD6", "Xanh dương"],
  ["1E7D45", "Xanh lá"],
  ["C2541B", "Cam"],
  ["374151", "Xám than"],
];

/** Chữ ký tiêu đề để nhớ mapping đã xác nhận cho cùng loại tệp. */
function headerSig(header: string[]): string {
  return header.map((h) => h.trim().toLowerCase()).join("|");
}

const dmyOf = (iso: string) => `${iso.slice(8, 10)}/${iso.slice(5, 7)}/${iso.slice(0, 4)}`;
function parseDmy(s: string): string | null {
  const r = toIsoDate(s.trim(), "dmy");
  return r.ok ? r.value : null;
}
const srcKey = (s: SourceRef) => `${s.fileId}#${s.lineNo}`;

export function ReconTool({ host, active }: ToolProps) {
  const [step, setStep] = useState<Step>(1);
  const [files, setFiles] = useState<SrcFile[]>([]);
  const [editing, setEditing] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  const [from, setFrom] = useState("");
  const [to, setTo] = useState("");
  const [currency, setCurrency] = useState("VND");
  const [channels, setChannels] = useState<Channel[]>([]);
  const [shops, setShops] = useState<string[]>([]);
  const [cost, setCost] = useState("");
  const [costOk, setCostOk] = useState(false);
  const [result, setResult] = useState<ReconResult | null>(null);
  const [rawBySource, setRawBySource] = useState<Map<string, Record<string, string>>>(new Map());
  const [statusFilter, setStatusFilter] = useState<LineStatus | "all">("all");
  const [q, setQ] = useState("");
  const [detail, setDetail] = useState<ReconLine | null>(null);
  const [theme, setTheme] = useState(THEMES[0][0]);
  const [topN, setTopN] = useState(8);
  const [profileName, setProfileName] = useState("");
  const input = useRef<HTMLInputElement>(null);

  // Chuẩn hóa toàn bộ tệp với cấu hình hiện tại (dùng ở bước 2–3).
  const normalized = useMemo(() => {
    const rows: NormalizedRow[] = [];
    const errors: RowError[] = [];
    for (const f of files) {
      const r = applyMapping(f.table, f.cfg);
      rows.push(...r.rows);
      errors.push(...r.errors);
    }
    return { rows, errors };
  }, [files]);

  const allChannels = useMemo(() => [...new Set(files.map((f) => f.cfg.channel))], [files]);
  const allShops = useMemo(() => shopsOf(normalized.rows), [normalized]);

  useEffect(() => {
    if (!active) return;
    const n = normalized.rows.length;
    const per = from && to ? ` · Kỳ: ${from} – ${to}` : "";
    const ch = (channels.length ? channels : allChannels).map((c) => CHANNEL_LABEL[c]).join(", ");
    host.setStatus(n ? `${n.toLocaleString("vi-VN")} giao dịch${per}${ch ? ` · Kênh: ${ch}` : ""}` : "Đối soát · chọn tệp nguồn");
  }, [active, normalized, from, to, channels, allChannels, host]);

  async function addFiles(list: FileList | null) {
    if (!list?.length) return;
    setBusy(true);
    const saved = ((await host.kv.get<Record<string, Omit<FileConfig, "datePolicy"> & { datePolicy?: DatePolicy }>>(KV_MAPPINGS)) ?? {}) as Record<string, FileConfig>;
    const added: SrcFile[] = [];
    for (const file of Array.from(list)) {
      try {
        const bytes = new Uint8Array(await file.arrayBuffer());
        const id = `${file.name}#${Date.now()}#${Math.random().toString(36).slice(2, 6)}`;
        const table = await readTable(bytes, file.name, { fileId: id });
        if (!table.header.length) throw new Error("Tệp trống hoặc không có dòng tiêu đề");
        const detection = detectSchema(table.header, file.name);
        const remembered = saved[headerSig(table.header)];
        const b = detection.best!;
        // Mapping nhớ lại không mang theo shop (shop thay đổi theo từng tệp). Adapter đổi phiên bản → bỏ mapping cũ, xác nhận lại.
        const remAdapter = remembered ? adapterById(remembered.schemaId) : undefined;
        const remValid = !!remembered && !!remAdapter && remAdapter.schemaVersion === remembered.schemaVersion;
        const cfg: FileConfig = remValid
          ? { ...remembered, shop: "", datePolicy: remembered.datePolicy ?? "dmy" }
          : { schemaId: b.schemaId, schemaVersion: b.schemaVersion, channel: b.channel, role: b.role, mapping: b.mapping, currency: "VND", shop: "", datePolicy: "dmy" };
        const amb = applyMapping(table, cfg).ambiguousDates;
        const confirmed = remValid ? amb === 0 : !detection.ambiguous && amb === 0;
        added.push({ id, name: file.name, size: file.size, table, bytes, detection, cfg, confirmed, ambiguousDates: amb });
      } catch (e) {
        host.notify(`Không đọc được “${file.name}”: ${(e as Error).message}`, "error");
      }
    }
    setFiles((l) => [...l, ...added]);
    const firstAmb = added.find((f) => !f.confirmed);
    if (firstAmb) setEditing(firstAmb.id);
    setBusy(false);
    if (input.current) input.current.value = "";
  }

  /** Đổi dòng tiêu đề → đọc lại tệp, nhận diện lại, bắt buộc xác nhận lại. */
  async function setHeaderRow(id: string, lineNo: number) {
    const f = files.find((x) => x.id === id);
    if (!f || !Number.isInteger(lineNo) || lineNo < 1) return;
    const table = await readTable(f.bytes, f.name, { fileId: f.id, sheet: f.table.sheet, headerRow: lineNo });
    if (!table.header.length) return host.notify("Dòng tiêu đề không hợp lệ.", "warning");
    const detection = detectSchema(table.header, f.name);
    const b = detection.best!;
    const cfg: FileConfig = { ...f.cfg, schemaId: b.schemaId, schemaVersion: b.schemaVersion, channel: b.channel, role: b.role, mapping: b.mapping };
    setFiles((l) => l.map((x) => (x.id === id ? { ...x, table, detection, cfg, confirmed: false, ambiguousDates: applyMapping(table, cfg).ambiguousDates } : x)));
  }

  function updateCfg(id: string, patch: Partial<FileConfig>) {
    setFiles((l) =>
      l.map((f) => {
        if (f.id !== id) return f;
        const cfg = { ...f.cfg, ...patch };
        if (patch.schemaId) {
          const a = adapterById(patch.schemaId)!;
          cfg.channel = a.channel;
          cfg.role = a.role;
          cfg.schemaVersion = a.schemaVersion;
          const cand = f.detection.candidates.find((c) => c.schemaId === a.id);
          if (cand) cfg.mapping = cand.mapping;
        }
        // Mọi thay đổi (shop, schema, mapping, loại tiền, ngày) đều cần xác nhận lại.
        return { ...f, cfg, confirmed: false, ambiguousDates: applyMapping(f.table, cfg).ambiguousDates };
      }),
    );
  }

  async function confirmMapping(f: SrcFile) {
    const a = adapterById(f.cfg.schemaId)!;
    const miss = missingRequired(f.cfg.mapping, a);
    if (miss.length) return host.notify(`Chưa chọn cột bắt buộc: ${miss.map((m) => m.split("|").map((x) => FIELD_LABEL[x as Field]).join(" hoặc ")).join(", ")}`, "warning");
    setFiles((l) => l.map((x) => (x.id === f.id ? { ...x, confirmed: true } : x)));
    setEditing(null);
    const saved = ((await host.kv.get<Record<string, FileConfig>>(KV_MAPPINGS)) ?? {}) as Record<string, FileConfig>;
    saved[headerSig(f.table.header)] = { ...f.cfg, shop: "" };
    await host.kv.set(KV_MAPPINGS, saved);
  }

  function goPeriod() {
    if (!files.length) return host.notify("Hãy thêm ít nhất một tệp đơn hàng và một tệp quyết toán.", "warning");
    if (files.some((f) => !f.confirmed)) return host.notify("Còn tệp chưa xác nhận mapping.", "warning");
    if (!from || !to) {
      const ds = normalized.rows.filter((r) => r.role === "orders" && r.orderDate).map((r) => r.orderDate!).sort();
      if (ds.length) {
        const first = ds[0];
        const y = Number(first.slice(0, 4));
        const mo = Number(first.slice(5, 7));
        const last = new Date(Date.UTC(y, mo, 0)).getUTCDate();
        setFrom(`01/${first.slice(5, 7)}/${y}`);
        setTo(`${last}/${first.slice(5, 7)}/${y}`);
      }
    }
    setStep(2);
  }

  async function run() {
    const pf = parseDmy(from);
    const pt = parseDmy(to);
    if (!pf || !pt || pf > pt) return host.notify("Kỳ đối soát không hợp lệ (dd/mm/yyyy, từ ≤ đến).", "warning");
    // Chi phí nhập theo đơn vị chính của loại tiền đối soát → đơn vị nhỏ nhất (USD × 100). Số mơ hồ → không tính lợi nhuận.
    const costMinor = cost.trim() ? toMinor(cost.trim(), currency) : null;
    if (costMinor && !costMinor.ok) host.notify(`Chi phí “${cost}” không rõ ràng với ${currency} — chưa tính lợi nhuận.`, "warning");
    setBusy(true);
    setStep(3);
    await new Promise((r) => setTimeout(r, 30));
    const raw = new Map<string, Record<string, string>>();
    for (const r of normalized.rows) raw.set(srcKey(r.source), r.raw);
    const res = reconcile(
      {
        rows: normalized.rows,
        errors: normalized.errors,
        files: files.map((f) => ({ fileId: f.id, fileName: f.name, schemaId: f.cfg.schemaId, schemaVersion: f.cfg.schemaVersion, channel: f.cfg.channel, role: f.cfg.role, mapping: f.cfg.mapping, header: f.table.header, rows: f.table.rows.length, errors: normalized.errors.filter((e) => e.source.fileId === f.id).length })),
      },
      {
        period: { from: pf, to: pt },
        currency,
        channels: channels.length ? channels : undefined,
        shops: shops.length ? shops : undefined,
        costs: costMinor?.ok ? { amount: costMinor.value, confirmed: costOk } : undefined,
      },
    );
    setRawBySource(raw);
    setResult(res);
    setBusy(false);
  }

  async function exportXlsx(open: boolean) {
    if (!result) return;
    const bytes = await exportWorkbook(result);
    const name = `Doi-soat-${result.options.period.from}_${result.options.period.to}.xlsx`;
    if (open) await host.openDocument("xlsx", bytes, name);
    else await host.saveOutput("xlsx", bytes, name);
  }

  async function makeReport(open: boolean) {
    if (!result) return;
    setBusy(true);
    try {
      const bytes = await buildReportPptx(result, { theme, topN, profileName: profileName.trim() || undefined });
      const name = `Bao-cao-doi-soat-${result.options.period.from}_${result.options.period.to}.pptx`;
      if (open) await host.openDocument("pptx", bytes, name);
      else await host.saveOutput("pptx", bytes, name);
    } finally {
      setBusy(false);
    }
  }

  const shown = useMemo(() => {
    if (!result) return [];
    return result.lines.filter((l) => (statusFilter === "all" || l.status === statusFilter) && (!q || vnIncludes(l.orderId, q) || vnIncludes(l.shop, q) || vnIncludes(l.note, q)));
  }, [result, statusFilter, q]);
  // Dòng tổng theo đúng các dòng đang hiển thị (bộ lọc trạng thái/tìm kiếm).
  const shownTotals = useMemo(() => computeTotals(shown, result?.options.currency ?? currency), [shown, result, currency]);

  return (
    <div className="rc2">
      <div className="rc2-head">
        <h1>Đối soát và báo cáo</h1>
        <ol className="rc2-stepper" aria-label="Các bước">
          {STEPS.map(([n, label]) => (
            <li key={n} className={n < step ? "is-done" : n === step ? "is-current" : ""} aria-current={n === step ? "step" : undefined}>
              <span className="rc2-dot">{n < step ? <Icon name="check" size={14} /> : n}</span>
              <span>{label}</span>
            </li>
          ))}
        </ol>
      </div>

      {step === 1 && (
        <section className="rc2-panel">
          <h2>1. Chọn nguồn</h2>
          <Banner kind="warning">
            Mapping đã kiểm tra với tệp mẫu hư cấu; hãy xác nhận cột trước khi đối soát. Tên cột trong tệp xuất thật của Shopee/TikTok Shop có thể khác.
          </Banner>
          <p className="rc2-muted">Thêm tệp đơn hàng và tệp quyết toán (CSV, TSV hoặc XLSX) đã tải từ trang người bán. Tệp được đọc trên máy, không gửi đi đâu.</p>
          <div className="rc2-row">
            <Button variant="primary" icon="folder" onClick={() => input.current?.click()} disabled={busy}>
              Thêm tệp…
            </Button>
            <input ref={input} type="file" multiple accept=".csv,.tsv,.xlsx,text/csv" hidden onChange={(e) => void addFiles(e.target.files)} />
            {busy && <span className="rc2-muted">Đang đọc…</span>}
          </div>
          {!files.length && <div className="rc2-empty">Chưa có tệp. Cần ít nhất một tệp đơn hàng và một tệp quyết toán của cùng sàn.</div>}
          <div className="rc2-files">
            {files.map((f) => {
              const a = adapterById(f.cfg.schemaId);
              const cand = f.detection.candidates.find((c) => c.schemaId === f.cfg.schemaId);
              return (
                <div key={f.id} className={`rc2-file ${f.confirmed ? "" : "is-pending"}`}>
                  <div className="rc2-file-main">
                    <Icon name={f.name.endsWith(".xlsx") ? "sheet" : "doc"} size={20} />
                    <div>
                      <strong>{f.name}</strong>
                      <div className="rc2-muted">
                        {a?.label ?? f.cfg.schemaId} · {f.table.rows.length.toLocaleString("vi-VN")} dòng{f.table.sheet ? ` · sheet “${f.table.sheet}”` : ""} · độ tin cậy {Math.round((cand?.confidence ?? 0) * 100)}%
                      </div>
                      {!f.confirmed && f.detection.reasons.length > 0 && <div className="rc2-warn">{f.detection.reasons.join(" · ")}</div>}
                      {f.ambiguousDates > 0 && <div className="rc2-warn">Có {f.ambiguousDates} ngày có hai cách hiểu (ví dụ 03/04/26) — chọn định dạng ngày trong Mapping.</div>}
                    </div>
                  </div>
                  <div className="rc2-file-act">
                    <span className={`rc2-chip ${f.confirmed ? "is-ok" : "is-warn"}`}>{f.confirmed ? "Đã xác nhận" : "Cần xác nhận"}</span>
                    <Button onClick={() => setEditing(f.id)}>Mapping…</Button>
                    <button type="button" className="tk-tool" aria-label={`Bỏ ${f.name}`} onClick={() => setFiles((l) => l.filter((x) => x.id !== f.id))}>
                      <Icon name="trash" size={16} />
                    </button>
                  </div>
                </div>
              );
            })}
          </div>
          <div className="rc2-foot">
            <span />
            <Button variant="primary" onClick={goPeriod} disabled={!files.length}>
              Tiếp theo
            </Button>
          </div>
        </section>
      )}

      {step === 2 && (
        <section className="rc2-panel">
          <h2>2. Thiết lập kỳ</h2>
          <div className="rc2-grid2">
            <label className="tk-field">
              <span className="tk-field-label">Từ ngày (dd/mm/yyyy)</span>
              <input className="tk-input" value={from} onChange={(e) => setFrom(e.target.value)} placeholder="01/01/2026" />
            </label>
            <label className="tk-field">
              <span className="tk-field-label">Đến ngày (dd/mm/yyyy)</span>
              <input className="tk-input" value={to} onChange={(e) => setTo(e.target.value)} placeholder="31/01/2026" />
            </label>
            <label className="tk-field">
              <span className="tk-field-label">Loại tiền đối soát</span>
              <select className="tk-select" value={currency} onChange={(e) => setCurrency(e.target.value)}>
                {["VND", "USD"].map((c) => (
                  <option key={c}>{c}</option>
                ))}
              </select>
            </label>
          </div>
          <div className="tk-field">
            <span className="tk-field-label">Kênh bán (bỏ trống = tất cả)</span>
            <div className="rc2-chips">
              {allChannels.map((c) => (
                <button key={c} type="button" className={`rc2-chipbtn ${channels.includes(c) ? "is-on" : ""}`} aria-pressed={channels.includes(c)} onClick={() => setChannels((l) => (l.includes(c) ? l.filter((x) => x !== c) : [...l, c]))}>
                  {CHANNEL_LABEL[c]}
                </button>
              ))}
            </div>
          </div>
          {allShops.length > 1 && (
            <div className="tk-field">
              <span className="tk-field-label">Shop (bỏ trống = tất cả)</span>
              <div className="rc2-chips">
                {allShops.map((s) => (
                  <button key={s} type="button" className={`rc2-chipbtn ${shops.includes(s) ? "is-on" : ""}`} aria-pressed={shops.includes(s)} onClick={() => setShops((l) => (l.includes(s) ? l.filter((x) => x !== s) : [...l, s]))}>
                    {s}
                  </button>
                ))}
              </div>
            </div>
          )}
          <details className="rc2-details">
            <summary>Lợi nhuận (tùy chọn)</summary>
            <p className="rc2-muted">Lợi nhuận chỉ được tính khi bạn nhập đủ chi phí (giá vốn, vận hành…) của kỳ và xác nhận quy tắc.</p>
            <div className="rc2-row">
              <input className="tk-input" value={cost} onChange={(e) => setCost(e.target.value)} placeholder="Tổng chi phí kỳ, ví dụ 3.500.000" aria-label="Tổng chi phí" />
              <label className="rc2-check">
                <input type="checkbox" checked={costOk} onChange={(e) => setCostOk(e.target.checked)} /> Tôi xác nhận: Lợi nhuận = Thực nhận − Chi phí đã nhập
              </label>
            </div>
          </details>
          <div className="rc2-foot">
            <Button onClick={() => setStep(1)}>Quay lại</Button>
            <Button variant="primary" onClick={() => void run()}>
              Đối soát
            </Button>
          </div>
        </section>
      )}

      {step === 3 && (
        <section className="rc2-panel">
          <h2>3. Đối soát</h2>
          {busy || !result ? (
            <div className="rc2-progress" role="status">
              <span className="rc2-spinner" /> Đang đối soát {normalized.rows.length.toLocaleString("vi-VN")} giao dịch…
            </div>
          ) : (
            <>
              <p>
                Đã đối soát <strong>{result.lines.length.toLocaleString("vi-VN")}</strong> đơn trong kỳ {periodLabel(result.options.period)}.{" "}
                {LINE_STATUSES.filter((s) => result.kpis.counts[s]).map((s) => `${s}: ${result.kpis.counts[s]}`).join(" · ")}
              </p>
              {result.errors.length > 0 && (
                <>
                  <h3>Dòng lỗi dữ liệu ({result.errors.length}) — không đưa vào đối soát</h3>
                  <table className="rc2-table rc2-small">
                    <thead>
                      <tr>
                        <th>Tệp</th>
                        <th>Dòng</th>
                        <th>Trường</th>
                        <th>Giá trị</th>
                        <th>Lý do</th>
                      </tr>
                    </thead>
                    <tbody>
                      {result.errors.slice(0, 200).map((e, i) => (
                        <tr key={i}>
                          <td>{e.source.fileName}</td>
                          <td>{e.source.lineNo}</td>
                          <td>{FIELD_LABEL[e.field as Field] ?? e.field}</td>
                          <td>{e.value}</td>
                          <td>{e.reason}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </>
              )}
              {result.review.length > 0 && (
                <>
                  <h3>Dòng cần kiểm tra ({result.review.length})</h3>
                  <ul className="rc2-list">
                    {result.review.slice(0, 100).map((r, i) => (
                      <li key={i}>
                        <strong>{r.orderId}</strong> · {r.source.fileName}:{r.source.lineNo} — {r.reason}
                      </li>
                    ))}
                  </ul>
                </>
              )}
              <div className="rc2-foot">
                <Button onClick={() => setStep(2)}>Quay lại</Button>
                <Button variant="primary" onClick={() => setStep(4)}>
                  Xem kết quả
                </Button>
              </div>
            </>
          )}
        </section>
      )}

      {step === 4 && result && (
        <section className="rc2-panel">
          <div className="rc2-results-head">
            <h2>Kết quả đối soát</h2>
            <div className="rc2-row">
              <span className="rc2-pill">
                <Icon name="clock" size={15} /> {periodLabel(result.options.period)}
              </span>
              {(result.options.channels ?? allChannels).map((c) => (
                <span key={c} className="rc2-pill">
                  {CHANNEL_LABEL[c]}
                </span>
              ))}
              <Button onClick={() => void exportXlsx(true)}>Mở trong Bảng tính</Button>
              <Button variant="primary" icon="sheet" onClick={() => void exportXlsx(false)}>
                Xuất Excel
              </Button>
            </div>
          </div>
          <div className="rc2-kpis">
            <Kpi label="Doanh thu đơn hàng" value={result.kpis.orderRevenue} cur={currency} icon="sum" />
            <Kpi label="Đã thanh toán" value={result.kpis.paid} cur={currency} icon="check" />
            <Kpi label="Hoàn / hủy" value={result.kpis.refundsAndCancels} cur={currency} icon="undo" />
            <Kpi label="Phí sàn & dịch vụ" value={result.kpis.fees} cur={currency} icon="tools" />
            <Kpi label="Chênh lệch đối soát" value={result.kpis.diff} cur={currency} icon="warning" danger={result.kpis.diff < 0} />
          </div>
          <p className="rc2-muted">
            {result.kpis.profit === null ? result.kpis.profitNote : `Lợi nhuận: ${fmtMoney(result.kpis.profit, currency)} (${result.kpis.profitNote})`} · Chênh lệch chỉ cộng các dòng có đủ hai vế cùng kỳ, cùng sàn, cùng loại tiền.
          </p>
          <div className="rc2-row rc2-filter">
            <select className="tk-select" value={statusFilter} onChange={(e) => setStatusFilter(e.target.value as LineStatus | "all")} aria-label="Lọc trạng thái">
              <option value="all">Tất cả trạng thái ({result.lines.length})</option>
              {LINE_STATUSES.filter((s) => result.kpis.counts[s]).map((s) => (
                <option key={s} value={s}>
                  {s} ({result.kpis.counts[s]})
                </option>
              ))}
            </select>
            <input className="tk-input" value={q} onChange={(e) => setQ(e.target.value)} placeholder="Tìm mã đơn, shop, ghi chú" aria-label="Tìm" />
            <span className="rc2-muted">Bấm một dòng để xem dòng nguồn.</span>
          </div>
          <div className="rc2-tablewrap">
            <table className="rc2-table">
              <thead>
                <tr>
                  <th>#</th>
                  <th>Mã đơn hàng</th>
                  <th>Kênh bán</th>
                  <th>Ngày đặt</th>
                  <th className="num">Giá trị đơn</th>
                  <th className="num">Đã thanh toán</th>
                  <th className="num">Phí sàn</th>
                  <th className="num">Thực nhận</th>
                  <th className="num">Chênh lệch</th>
                  <th>Trạng thái</th>
                </tr>
              </thead>
              <tbody>
                {shown.map((l, i) => (
                  <tr key={l.key} onClick={() => setDetail(l)} tabIndex={0} onKeyDown={(e) => e.key === "Enter" && setDetail(l)} title={l.note}>
                    <td>{i + 1}</td>
                    <td className="mono">{l.orderId}</td>
                    <td>
                      {CHANNEL_LABEL[l.channel]}
                      {l.shop && l.shop !== "(mặc định)" ? <span className="rc2-muted"> · {l.shop}</span> : null}
                    </td>
                    <td>{l.orderDate ? dmyOf(l.orderDate) : "—"}</td>
                    <td className="num">{fmtMoney(l.orderAmount, l.currency)}</td>
                    <td className="num">{fmtMoney(l.settled, l.currency)}</td>
                    <td className="num">{fmtMoney(l.fees, l.currency)}</td>
                    <td className="num">{fmtMoney(l.net, l.currency)}</td>
                    <td className={`num ${(l.diff ?? 0) < 0 ? "neg" : ""}`}>{l.diff === null ? "—" : fmtMoney(l.diff, l.currency)}</td>
                    <td>
                      <span className={`rc2-status st-${statusClass(l.status)}`}>{l.status}</span>
                    </td>
                  </tr>
                ))}
              </tbody>
              <tfoot>
                <tr>
                  <td />
                  <td colSpan={3}>{shown.length === result.lines.length ? `Tổng (${currency})` : `Tổng ${shown.length} dòng đang lọc (${currency})`}</td>
                  <td className="num">{fmtMoney(shownTotals.orderAmount, currency)}</td>
                  <td className="num">{fmtMoney(shownTotals.settled, currency)}</td>
                  <td className="num">{fmtMoney(shownTotals.fees, currency)}</td>
                  <td className="num">{fmtMoney(shownTotals.net, currency)}</td>
                  <td className={`num ${shownTotals.diff < 0 ? "neg" : ""}`}>{fmtMoney(shownTotals.diff, currency)}</td>
                  <td />
                </tr>
              </tfoot>
            </table>
          </div>
          <div className="rc2-foot">
            <Button onClick={() => setStep(3)}>Quay lại</Button>
            <Button variant="primary" onClick={() => setStep(5)}>
              Báo cáo
            </Button>
          </div>
        </section>
      )}

      {step === 5 && result && (
        <section className="rc2-panel">
          <h2>5. Báo cáo slide</h2>
          <p className="rc2-muted">Tạo bản trình chiếu 16:9 từ kết quả đã chốt ({periodLabel(result.options.period)}). Mọi số liệu lấy từ dữ liệu nguồn; mỗi slide dữ liệu ghi rõ nguồn và kỳ.</p>
          <div className="rc2-grid2">
            <label className="tk-field">
              <span className="tk-field-label">Màu chủ đạo</span>
              <select className="tk-select" value={theme} onChange={(e) => setTheme(e.target.value)}>
                {THEMES.map(([v, l]) => (
                  <option key={v} value={v}>
                    {l}
                  </option>
                ))}
              </select>
            </label>
            <label className="tk-field">
              <span className="tk-field-label">Số đơn chênh lệch lớn nhất</span>
              <input className="tk-input" type="number" min={1} max={20} value={topN} onChange={(e) => setTopN(Math.max(1, Math.min(20, Number(e.target.value) || 8)))} />
            </label>
            <label className="tk-field">
              <span className="tk-field-label">Tên doanh nghiệp (tùy chọn)</span>
              <input className="tk-input" value={profileName} onChange={(e) => setProfileName(e.target.value)} placeholder="Công ty …" />
            </label>
          </div>
          <div className="rc2-foot">
            <Button onClick={() => setStep(4)}>Quay lại</Button>
            <div className="rc2-row">
              <Button onClick={() => void makeReport(false)} disabled={busy}>
                Lưu PPTX…
              </Button>
              <Button variant="primary" icon="slide" onClick={() => void makeReport(true)} disabled={busy}>
                Tạo slide báo cáo
              </Button>
            </div>
          </div>
        </section>
      )}

      {editing && files.find((f) => f.id === editing) && (
        <MappingDialog
          file={files.find((f) => f.id === editing)!}
          onChange={(p) => updateCfg(editing, p)}
          onMapping={(m) => updateCfg(editing, { mapping: m })}
          onHeaderRow={(n) => void setHeaderRow(editing, n)}
          onConfirm={() => void confirmMapping(files.find((f) => f.id === editing)!)}
          onClose={() => setEditing(null)}
        />
      )}
      {detail && (
        <Modal title={`Nguồn của đơn ${detail.orderId}`} onClose={() => setDetail(null)} wide>
          <p>
            <span className={`rc2-status st-${statusClass(detail.status)}`}>{detail.status}</span> {detail.note}
          </p>
          <p className="rc2-muted">
            Kỳ vọng {fmtMoney(detail.expected, detail.currency)} (giá trị {fmtMoney(detail.orderAmount, detail.currency)} − hoàn {fmtMoney(detail.refund, detail.currency)}) · Đã thanh toán {fmtMoney(detail.settled, detail.currency)} · Phí {fmtMoney(detail.fees, detail.currency)}
          </p>
          {detail.sources.map((s) => {
            const raw = rawBySource.get(srcKey(s));
            return (
              <div key={srcKey(s)} className="rc2-src">
                <strong>
                  {s.fileName}
                  {s.sheet ? ` [${s.sheet}]` : ""} · dòng {s.lineNo}
                </strong>
                {raw && (
                  <table className="rc2-table rc2-small">
                    <tbody>
                      {Object.entries(raw).map(([k, v]) => (
                        <tr key={k}>
                          <th>{k}</th>
                          <td className="mono">{v}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                )}
              </div>
            );
          })}
        </Modal>
      )}
    </div>
  );
}

function statusClass(s: LineStatus): string {
  return { "Khớp": "ok", "Lệch": "bad", "Chờ quyết toán": "wait", "Chưa đủ dữ liệu": "miss", "Cần kiểm tra": "check", "Đã hủy": "cancel" }[s];
}

function Kpi({ label, value, cur, icon, danger }: { label: string; value: number; cur: string; icon: string; danger?: boolean }) {
  return (
    <div className="rc2-kpi">
      <span className="rc2-kpi-icon">
        <Icon name={icon} size={20} />
      </span>
      <div>
        <div className="rc2-kpi-label">{label}</div>
        <div className={`rc2-kpi-val ${danger ? "neg" : ""}`}>{fmtMoney(value, cur)}</div>
      </div>
    </div>
  );
}

function MappingDialog({ file, onChange, onMapping, onHeaderRow, onConfirm, onClose }: { file: SrcFile; onChange: (p: Partial<FileConfig>) => void; onMapping: (m: Mapping) => void; onHeaderRow: (lineNo: number) => void; onConfirm: () => void; onClose: () => void }) {
  const a = adapterById(file.cfg.schemaId)!;
  const m = file.cfg.mapping;
  const miss = new Set(missingRequired(m, a).flatMap((x) => x.split("|")));
  const sample = file.table.rows.slice(0, 3);
  const setField = (f: Exclude<Field, "fee">, v: string) => {
    const next = { ...m } as Mapping;
    if (v === "") delete (next as Record<string, unknown>)[f];
    else (next as Record<string, number>)[f] = Number(v);
    onMapping(next);
  };
  const toggleFee = (i: number) => {
    const cur = new Set(m.fee ?? []);
    if (cur.has(i)) cur.delete(i);
    else cur.add(i);
    onMapping({ ...m, fee: [...cur].sort((x, y) => x - y) });
  };
  const preview = applyMapping({ ...file.table, rows: sample }, file.cfg);
  return (
    <Modal
      title={`Mapping cột · ${file.name}`}
      onClose={onClose}
      wide
      footer={
        <>
          <Button onClick={onClose}>Để sau</Button>
          <Button variant="primary" onClick={onConfirm}>
            Xác nhận mapping
          </Button>
        </>
      }
    >
      <Banner kind="warning">Mapping đã kiểm tra với tệp mẫu hư cấu; hãy xác nhận cột trước khi đối soát.</Banner>
      {file.detection.reasons.length > 0 && <p className="rc2-warn">{file.detection.reasons.join(" · ")}</p>}
      <div className="rc2-grid3">
        <label className="tk-field">
          <span className="tk-field-label">Sàn và loại tệp</span>
          <select className="tk-select" value={file.cfg.schemaId} onChange={(e) => onChange({ schemaId: e.target.value })}>
            {ADAPTERS.map((x) => (
              <option key={x.id} value={x.id}>
                {x.label} (v{x.schemaVersion})
              </option>
            ))}
          </select>
        </label>
        <label className="tk-field">
          <span className="tk-field-label">Loại tiền mặc định</span>
          <select className="tk-select" value={file.cfg.currency} onChange={(e) => onChange({ currency: e.target.value })}>
            {["VND", "USD"].map((c) => (
              <option key={c}>{c}</option>
            ))}
          </select>
        </label>
        <label className="tk-field">
          <span className="tk-field-label">Định dạng ngày {file.ambiguousDates > 0 && <span className="rc2-badge">{file.ambiguousDates} ngày mơ hồ</span>}</span>
          <select className="tk-select" value={file.cfg.datePolicy} onChange={(e) => onChange({ datePolicy: e.target.value as DatePolicy })}>
            <option value="dmy">dd/mm/yyyy (Việt Nam)</option>
            <option value="mdy">mm/dd/yyyy</option>
          </select>
        </label>
        <label className="tk-field">
          <span className="tk-field-label">Shop mặc định (khi tệp không có cột shop)</span>
          <input className="tk-input" value={file.cfg.shop} onChange={(e) => onChange({ shop: e.target.value })} placeholder="Tên shop" />
        </label>
        <label className="tk-field">
          <span className="tk-field-label">Dòng tiêu đề (số dòng trong tệp)</span>
          <input
            className="tk-input"
            type="number"
            min={1}
            key={file.table.headerLineNo ?? 0}
            defaultValue={file.table.headerLineNo ?? ""}
            onBlur={(e) => {
              const n = Number(e.target.value);
              if (n && n !== file.table.headerLineNo) onHeaderRow(n);
            }}
            aria-label="Dòng tiêu đề"
          />
        </label>
      </div>
      <table className="rc2-table rc2-small">
        <thead>
          <tr>
            <th>Trường</th>
            <th>Cột nguồn</th>
            <th>Giá trị mẫu</th>
          </tr>
        </thead>
        <tbody>
          {FIELDS.filter((f) => f !== "settleDate" || a.role === "settlement")
            .filter((f) => !(a.role === "orders" && (f === "paidAmount" || f === "payout")))
            .map((f) => (
              <tr key={f} className={miss.has(f) ? "is-missing" : ""}>
                <th>
                  {FIELD_LABEL[f]}
                  {a.required.includes(f) || (a.requiredAny ?? []).includes(f) ? " *" : ""}
                </th>
                <td>
                  <select className="tk-select" value={m[f] ?? ""} onChange={(e) => setField(f, e.target.value)} aria-label={FIELD_LABEL[f]}>
                    <option value="">— Không dùng —</option>
                    {file.table.header.map((h, i) => (
                      <option key={i} value={i}>
                        {h || `Cột ${i + 1}`}
                      </option>
                    ))}
                  </select>
                </td>
                <td className="mono">{m[f] !== undefined ? sample.map((r) => String(r.cells[m[f]!] ?? "")).join(" · ") : ""}</td>
              </tr>
            ))}
          <tr>
            <th>{FIELD_LABEL.fee}</th>
            <td colSpan={2}>
              <div className="rc2-chips">
                {file.table.header.map((h, i) => (
                  <label key={i} className="rc2-check">
                    <input type="checkbox" checked={(m.fee ?? []).includes(i)} onChange={() => toggleFee(i)} /> {h || `Cột ${i + 1}`}
                  </label>
                ))}
              </div>
            </td>
          </tr>
        </tbody>
      </table>
      <p className="rc2-muted">* bắt buộc. Mã đơn luôn được giữ dạng chuỗi; số tiền lưu dạng số nguyên theo đơn vị nhỏ nhất ({file.cfg.currency}).</p>
      {preview.errors.length > 0 && (
        <p className="rc2-warn">
          Thử 3 dòng đầu: {preview.errors.length} lỗi — {preview.errors.slice(0, 3).map((e) => `dòng ${e.source.lineNo} ${FIELD_LABEL[e.field as Field] ?? e.field}: ${e.reason}`).join("; ")}
        </p>
      )}
    </Modal>
  );
}
