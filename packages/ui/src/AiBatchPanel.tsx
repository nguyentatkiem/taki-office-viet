import { useEffect, useMemo, useRef, useState } from "react";
import type { AiRequest, AiService, AiStatus, AiTask } from "./ai";
import { AI_TASK_LABEL, computeAiDiff } from "./AiPanel";
import { batchChanged, newBatchEntries, nextAiBatchId, planAiBatch, runAiBatch, type AiBatchEntry, type AiBatchItem } from "./aiBatch";
import { Icon } from "./icons";
import "./ai-panel.css";

export interface AiBatchPanelProps {
  ai: AiService;
  kind: AiRequest["kind"];
  /** Mô tả phạm vi: "Toàn bộ tài liệu", "Vùng chọn", "B2:B40 → C"… */
  scopeLabel: string;
  /** Các mục sẽ gửi (đúng nội dung từng mục). */
  items: AiBatchItem[];
  /**
   * Áp dụng các mục đã chấp nhận như MỘT bước hoàn tác. Trả về số mục bỏ qua vì tài liệu đã đổi ở mục đó.
   */
  onApply: (accepted: { id: string; text: string }[]) => { skipped: number };
  onClose: () => void;
  mode?: "text" | "lines";
  tasks?: AiTask[];
  /** Mặc định cho lệnh tùy chỉnh (Excel: "Phân loại…"). */
  instructionPlaceholder?: string;
  /** Lý do chưa áp dụng được (ví dụ cột đích chưa hợp lệ) — vẫn giữ kết quả đã chạy. */
  applyBlocked?: string;
}

const DEFAULT_TASKS: Record<AiRequest["kind"], AiTask[]> = {
  prose: ["fix", "formal", "rewrite", "summarize", "translate-en", "translate-vi", "custom"],
  markdown: ["fix", "rewrite", "summarize", "translate-en", "custom"],
  html: ["fix", "rewrite", "translate-en", "custom"],
  formula: ["custom"],
  table: ["custom", "translate-en", "translate-vi", "fix"],
};

const STATE_LABEL: Record<AiBatchEntry["state"], string> = {
  pending: "Chờ",
  running: "Đang chạy…",
  done: "Xong",
  error: "Lỗi",
  canceled: "Đã dừng",
  skipped: "Bỏ qua",
};

/**
 * AG-07 · Bảng AI hàng loạt: xem trước phạm vi (số mục, dung lượng, máy chủ) → đồng ý gửi cho lượt này (nếu đám mây)
 * → chạy có tiến độ/Dừng/Chạy tiếp → duyệt từng mục (chấp nhận/bỏ) → áp dụng thành một bước hoàn tác.
 */
export function AiBatchPanel({ ai, kind, scopeLabel, items, onApply, onClose, mode = "text", tasks, instructionPlaceholder, applyBlocked }: AiBatchPanelProps) {
  const [status, setStatus] = useState<AiStatus | null>(null);
  const list = tasks ?? DEFAULT_TASKS[kind];
  const [task, setTask] = useState<AiTask>(list[0]);
  const [instruction, setInstruction] = useState("");
  const [consent, setConsent] = useState(false);
  const [entries, setEntries] = useState<AiBatchEntry[] | null>(null);
  const [running, setRunning] = useState(false);
  const [accepted, setAccepted] = useState<Set<string>>(new Set());
  const [showItems, setShowItems] = useState(false);
  const [notice, setNotice] = useState("");
  const ctl = useRef<AbortController | null>(null);
  const batchId = useRef(nextAiBatchId());
  // Mục người dùng đã bỏ chọn: Chạy tiếp không tự chọn lại.
  const rejected = useRef<Set<string>>(new Set());
  // Lệnh của lượt (đóng băng khi Bắt đầu): Chạy tiếp dùng đúng lệnh này, không dùng lệnh đang chọn trên giao diện.
  const frozen = useRef<{ task: AiTask; instruction?: string } | null>(null);
  const [, force] = useState(0);

  const plan = useMemo(() => planAiBatch(items), [items]);

  useEffect(() => {
    let alive = true;
    void ai.status().then(
      (s) => alive && setStatus(s),
      () => alive && setStatus({ enabled: false, local: true, reason: "Không đọc được trạng thái Trợ lý AI." }),
    );
    return () => {
      alive = false;
      ctl.current?.abort();
    };
  }, [ai]);

  // Phạm vi đổi → bỏ kết quả cũ (không áp đề xuất của phạm vi khác).
  useEffect(() => {
    ctl.current?.abort();
    setEntries(null);
    setAccepted(new Set());
    setNotice("");
    // Đồng ý gửi đám mây gắn với ĐÚNG các mục đã xem trước — phạm vi đổi thì phải đồng ý lại.
    setConsent(false);
    rejected.current = new Set();
    frozen.current = null;
    batchId.current = nextAiBatchId();
  }, [items]);

  const cloud = !!status && !status.local;
  const needsInstr = task === "custom";
  const canStart =
    !!status?.enabled && !status.batchDisabled && !running && !plan.blocked && (!needsInstr || !!instruction.trim()) && (!cloud || consent);

  const canResume = !!entries && !!frozen.current && !!status?.enabled && !status.batchDisabled && !running && (!cloud || consent);

  const start = async (resume: boolean) => {
    if (resume ? !canResume : !canStart) return;
    const ents = resume && entries ? entries : newBatchEntries(plan.items);
    if (!resume) {
      frozen.current = { task, instruction: instruction.trim() || undefined };
      rejected.current = new Set();
      setAccepted(new Set());
    }
    const params = frozen.current!;
    // Mỗi lần chạy (kể cả Chạy tiếp) là một lượt mới ở Main, với đồng ý riêng cho lượt đó.
    batchId.current = nextAiBatchId();
    setConsent(false);
    const c = new AbortController();
    ctl.current = c;
    setEntries(ents);
    setRunning(true);
    setNotice("");
    try {
      const todo = ents.filter((e) => e.state === "pending" || e.state === "error" || e.state === "canceled");
      let token: string | undefined;
      if (ai.beginBatch) {
        try {
          ({ token } = await ai.beginBatch({ id: batchId.current, total: ents.length, chars: todo.reduce((n, e) => n + e.item.text.length, 0), host: status?.host ?? "" }));
        } catch (e) {
          setNotice(String((e as Error)?.message ?? e));
          return;
        }
      }
      await runAiBatch(ents, {
        ai,
        request: { task: params.task, instruction: params.instruction, kind },
        batchId: batchId.current,
        token,
        total: ents.length,
        signal: c.signal,
        concurrency: 2,
        onUpdate: () => force((n) => n + 1),
      });
    } finally {
      if (ctl.current === c) ctl.current = null;
      setRunning(false);
      setAccepted((prev) => {
        const next = new Set(prev);
        for (const e of ents) if (batchChanged(e) && !rejected.current.has(e.item.id)) next.add(e.item.id);
        return next;
      });
      force((n) => n + 1);
    }
  };

  const stop = () => ctl.current?.abort();

  const done = entries?.filter((e) => e.state === "done").length ?? 0;
  const failed = entries?.filter((e) => e.state === "error").length ?? 0;
  const left = entries?.filter((e) => e.state === "pending" || e.state === "canceled" || e.state === "error").length ?? 0;
  const changed = entries?.filter(batchChanged) ?? [];
  const chosen = changed.filter((e) => accepted.has(e.item.id));

  const apply = () => {
    if (!chosen.length || applyBlocked) return;
    const r = onApply(chosen.map((e) => ({ id: e.item.id, text: e.result!.text })));
    const applied = chosen.length - r.skipped;
    if (r.skipped) setNotice(`Đã áp dụng ${applied} mục. ${r.skipped} mục bị bỏ qua vì nội dung đã đổi trong lúc chờ AI — hãy chạy lại các mục đó.`);
    else onClose();
  };

  const toggle = (id: string) =>
    setAccepted((s) => {
      const n = new Set(s);
      if (n.has(id)) {
        n.delete(id);
        rejected.current.add(id);
      } else {
        n.add(id);
        rejected.current.delete(id);
      }
      return n;
    });

  const fmt = (n: number) => n.toLocaleString("vi-VN");

  return (
    <aside className="ai-panel ai-batch" aria-label="AI hàng loạt" onKeyDown={(e) => e.key === "Escape" && !e.nativeEvent.isComposing && e.keyCode !== 229 && (running ? stop() : onClose())}>
      <header className="ai-head">
        <Icon name="spark" size={20} />
        <h2>AI hàng loạt</h2>
        <button type="button" className="tk-tool" aria-label="Đóng AI hàng loạt" onClick={onClose}>
          <Icon name="close" size={16} />
        </button>
      </header>

      {status && (!status.enabled || status.batchDisabled) ? (
        <div className="ai-off" role="status">
          <Icon name="info" size={16} />
          <div>
            <strong>Chưa chạy được AI hàng loạt.</strong>
            <p>{status.batchDisabled ?? status.reason ?? "Bật trong Cài đặt → Trợ lý AI."}</p>
          </div>
        </div>
      ) : (
        <>
          <div className="ai-row">
            <span className="ai-label">Nhà cung cấp</span>
            <span className="ai-provider">
              {status ? `${status.provider ?? "—"}${status.model ? ` · ${status.model}` : ""}` : "Đang kiểm tra…"}
              {status && <span className={`ai-badge ${cloud ? "is-cloud" : "is-local"}`}>{cloud ? "Đám mây" : "Trên máy"}</span>}
            </span>
          </div>
          <div className="ai-row">
            <span className="ai-label">Phạm vi</span>
            <span>{scopeLabel}</span>
          </div>
          <div className="ai-send-box" data-testid="ai-batch-preview">
            <button type="button" className="ai-link" aria-expanded={showItems} onClick={() => setShowItems((v) => !v)}>
              Sẽ gửi {fmt(plan.items.length)} mục · {fmt(plan.totalChars)} ký tự{status?.host ? ` tới ${status.host}` : ""} {showItems ? "▴" : "▾"}
            </button>
            {plan.skipped.length > 0 && (
              <p className="ai-muted">
                Bỏ qua {plan.skipped.length} mục trống hoặc quá dài (trên 20.000 ký tự) — không gửi.
              </p>
            )}
            {showItems && (
              <ol className="ai-batch-items" aria-label="Các mục sẽ gửi">
                {plan.items.slice(0, 200).map((it) => (
                  <li key={it.id}>
                    <strong>{it.label}</strong> {it.text.length > 160 ? `${it.text.slice(0, 160)}…` : it.text}
                  </li>
                ))}
                {plan.items.length > 200 && <li className="ai-muted">… và {plan.items.length - 200} mục nữa</li>}
              </ol>
            )}
          </div>
          {plan.blocked && plan.blocked !== "empty" && (
            <div className="ai-error" role="alert">
              {plan.blocked === "tooMany" ? `Quá nhiều mục (${fmt(plan.items.length)}). Mỗi lượt tối đa 300 mục — hãy chọn phạm vi nhỏ hơn.` : `Tổng nội dung quá lớn (${fmt(plan.totalChars)} ký tự). Mỗi lượt tối đa 300.000 ký tự — hãy chọn phạm vi nhỏ hơn.`}
            </div>
          )}
          {plan.blocked === "empty" && <p className="ai-muted">Phạm vi không có nội dung để gửi.</p>}
          <div className="ai-tasks" role="radiogroup" aria-label="Lệnh">
            {list.map((t) => (
              <button key={t} type="button" role="radio" aria-checked={task === t} className={`ai-chip ${task === t ? "is-on" : ""}`} onClick={() => setTask(t)} disabled={running}>
                {AI_TASK_LABEL[t]}
              </button>
            ))}
          </div>
          {needsInstr && (
            <textarea
              className="tk-input ai-instr"
              rows={3}
              value={instruction}
              onChange={(e) => setInstruction(e.target.value)}
              placeholder={instructionPlaceholder ?? "Nhập yêu cầu áp cho TỪNG mục (ví dụ: viết lại thành câu ngắn)"}
              aria-label="Yêu cầu cho từng mục"
              disabled={running}
            />
          )}
          {cloud && (
            <label className="ai-consent">
              <input type="checkbox" checked={consent} onChange={(e) => setConsent(e.target.checked)} disabled={running} />
              <span>
                Tôi đồng ý gửi {entries && left > 0 && !running ? `${fmt(left)} mục còn lại (hoặc cả lượt nếu chạy lại)` : `${fmt(plan.items.length)} mục (${fmt(plan.totalChars)} ký tự)`} ở trên tới <strong>{status?.host ?? "máy chủ đám mây"}</strong> cho lượt này.
              </span>
            </label>
          )}
          <div className="ai-actions">
            {running ? (
              <button type="button" className="tk-btn" onClick={stop}>
                <Icon name="close" size={14} /> Dừng
              </button>
            ) : (
              <>
                <button type="button" className="tk-btn tk-btn-primary" onClick={() => void start(false)} disabled={!canStart}>
                  <Icon name="spark" size={14} /> {entries ? "Chạy lại từ đầu" : "Bắt đầu"}
                </button>
                {entries && left > 0 && (
                  <button type="button" className="tk-btn" onClick={() => void start(true)} disabled={!canResume} title={frozen.current ? `Lệnh của lượt: ${AI_TASK_LABEL[frozen.current.task]}` : undefined}>
                    Chạy tiếp {left} mục
                  </button>
                )}
              </>
            )}
          </div>
          {entries && (
            <div className="ai-batch-progress" aria-live="polite">
              <progress max={entries.length} value={done + failed} aria-label="Tiến độ" />
              <span className="ai-muted">
                {fmt(done)}/{fmt(entries.length)} xong{failed ? ` · ${failed} lỗi` : ""}
                {running ? " · đang chạy (tối đa 2 yêu cầu cùng lúc, tự chờ khi nhà cung cấp giới hạn tốc độ)" : ""}
              </span>
            </div>
          )}
        </>
      )}

      {notice && (
        <div className="ai-error" role="alert">
          {notice}
        </div>
      )}

      {entries && !running && (
        <section className="ai-result" aria-label="Kết quả từng mục">
          <h3>
            Đề xuất: {changed.length} mục có thay đổi · đã chọn {chosen.length}
          </h3>
          <div className="ai-actions">
            <button
              type="button"
              className="tk-btn"
              onClick={() => {
                rejected.current = new Set();
                setAccepted(new Set(changed.map((e) => e.item.id)));
              }}
              disabled={!changed.length}
            >
              Chọn tất cả
            </button>
            <button
              type="button"
              className="tk-btn"
              onClick={() => {
                for (const e of changed) rejected.current.add(e.item.id);
                setAccepted(new Set());
              }}
              disabled={!chosen.length}
            >
              Bỏ chọn
            </button>
          </div>
          <ul className="ai-batch-results">
            {entries.map((e) => {
              const isChanged = batchChanged(e);
              return (
                <li key={e.item.id} className={`ai-batch-item is-${e.state}`} data-testid="ai-batch-item">
                  <div className="ai-batch-item-head">
                    {isChanged ? (
                      <label>
                        <input type="checkbox" checked={accepted.has(e.item.id)} onChange={() => toggle(e.item.id)} aria-label={`Chấp nhận ${e.item.label}`} /> <strong>{e.item.label}</strong>
                      </label>
                    ) : (
                      <strong>{e.item.label}</strong>
                    )}
                    <span className="ai-muted">{e.state === "done" && !isChanged ? "Không đổi" : STATE_LABEL[e.state]}</span>
                  </div>
                  {e.state === "error" && <p className="ai-muted">{e.error}</p>}
                  {isChanged && <BatchDiff original={e.item.text} next={e.result!.text} mode={mode} />}
                </li>
              );
            })}
          </ul>
          <div className="ai-actions ai-final">
            <button type="button" className="tk-btn" onClick={onClose}>
              Đóng
            </button>
            <button type="button" className="tk-btn tk-btn-primary" onClick={apply} disabled={!chosen.length || !!applyBlocked}>
              Áp dụng {chosen.length} mục
            </button>
          </div>
          {applyBlocked && <p className="ai-muted" role="status">{applyBlocked}</p>}
          <p className="ai-muted">Áp dụng là MỘT bước hoàn tác (Ctrl+Z khôi phục toàn bộ lượt).</p>
        </section>
      )}
    </aside>
  );
}

function BatchDiff({ original, next, mode }: { original: string; next: string; mode: "text" | "lines" }) {
  const view = useMemo(() => computeAiDiff(original, next, mode), [original, next, mode]);
  if (view.kind === "plain") return <pre className="ai-plain-text">{next}</pre>;
  return (
    <div className={`ai-diff ${view.lines ? "is-lines" : ""}`}>
      {view.parts.map((p, i) => (p.added ? <ins key={i}>{p.value}</ins> : p.removed ? <del key={i}>{p.value}</del> : <span key={i}>{p.value}</span>))}
    </div>
  );
}
