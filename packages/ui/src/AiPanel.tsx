import { useEffect, useMemo, useRef, useState } from "react";
import { diffLines, diffWordsWithSpace } from "diff";
import type { AiRequest, AiResult, AiService, AiStatus, AiTask } from "./ai";
import { Icon } from "./icons";
import { OrgLock } from "./org";
import "./ai-panel.css";

export interface AiPanelProps {
  ai: AiService;
  kind: AiRequest["kind"];
  /** Mô tả phạm vi: "Đoạn 3 · Mục tiêu", "Vùng B2:D10"… */
  scopeLabel: string;
  /** Ngữ cảnh tham khảo (tiêu đề mục…) — cũng được hiển thị là sẽ gửi. */
  context?: string;
  /** Nội dung gốc trong phạm vi (đúng những gì được gửi). */
  original: string;
  /** Trả true nếu tài liệu đã đổi ở phạm vi này kể từ lúc gửi → không được áp dụng. */
  isStale: () => boolean;
  /** Áp dụng đề xuất (editor thực hiện như MỘT bước hoàn tác). */
  onApply: (text: string) => void;
  onClose: () => void;
  /** "text": diff theo từ (văn bản); "lines": diff theo dòng (mã, Markdown, HTML). */
  mode?: "text" | "lines";
  /** Lệnh có sẵn; mặc định theo loại nội dung. */
  tasks?: AiTask[];
}

export const AI_TASK_LABEL: Record<AiTask, string> = {
  rewrite: "Viết lại",
  shorten: "Ngắn gọn hơn",
  expand: "Chi tiết hơn",
  formal: "Trang trọng hơn",
  fix: "Sửa lỗi chính tả",
  summarize: "Tóm tắt",
  "translate-en": "Dịch sang tiếng Anh",
  "translate-vi": "Dịch sang tiếng Việt",
  explain: "Giải thích",
  formula: "Đề xuất công thức",
  outline: "Gợi ý dàn ý",
  custom: "Lệnh tùy chỉnh…",
};

const DEFAULT_TASKS: Record<AiRequest["kind"], AiTask[]> = {
  prose: ["rewrite", "shorten", "formal", "fix", "summarize", "translate-en", "custom"],
  markdown: ["rewrite", "shorten", "fix", "summarize", "outline", "translate-en", "custom"],
  html: ["rewrite", "fix", "translate-en", "custom"],
  formula: ["formula", "explain", "custom"],
  table: ["summarize", "explain", "custom"],
};

let seq = 0;

/** Trên ngưỡng này (tổng ký tự trước + sau) diff theo dòng thay vì theo từ — diff theo từ là O(N·D), có thể treo UI. */
export const AI_DIFF_WORD_LIMIT = 8000;
/** Trên ngưỡng này không tính diff, chỉ hiển thị trước/sau. */
export const AI_DIFF_MAX = 40000;

type DiffView = { kind: "parts"; lines: boolean; parts: { value: string; added?: boolean; removed?: boolean }[] } | { kind: "plain" };

export function computeAiDiff(original: string, next: string, mode: "text" | "lines"): DiffView {
  const total = original.length + next.length;
  if (total > AI_DIFF_MAX) return { kind: "plain" };
  const lines = mode === "lines" || total > AI_DIFF_WORD_LIMIT;
  return { kind: "parts", lines, parts: lines ? diffLines(original, next) : diffWordsWithSpace(original, next) };
}

/** Bảng Trợ lý AI (UI-21): xem phạm vi trước khi gửi → đề xuất dạng diff → Áp dụng / Bỏ qua. */
export function AiPanel({ ai, kind, scopeLabel, context, original, isStale, onApply, onClose, mode = "text", tasks }: AiPanelProps) {
  const [status, setStatus] = useState<AiStatus | null>(null);
  const [task, setTask] = useState<AiTask>((tasks ?? DEFAULT_TASKS[kind])[0]);
  const [instruction, setInstruction] = useState("");
  const [showSent, setShowSent] = useState(false);
  const [phase, setPhase] = useState<"idle" | "running" | "result" | "stale" | "error">("idle");
  const [result, setResult] = useState<AiResult | null>(null);
  const [error, setError] = useState("");
  const ctl = useRef<AbortController | null>(null);
  const root = useRef<HTMLElement>(null);
  const runId = useRef(0);

  useEffect(() => {
    let alive = true;
    void ai.status().then((s) => alive && setStatus(s), () => alive && setStatus({ enabled: false, local: true, reason: "Không đọc được trạng thái Trợ lý AI." }));
    root.current?.querySelector<HTMLElement>("button, select, textarea")?.focus();
    return () => {
      alive = false;
      ctl.current?.abort();
    };
  }, [ai]);

  // Phạm vi đổi (người dùng chọn vùng khác) → bỏ đề xuất cũ
  useEffect(() => {
    ctl.current?.abort();
    setPhase("idle");
    setResult(null);
  }, [original, scopeLabel]);

  const list = tasks ?? DEFAULT_TASKS[kind];
  const canSend = !!status?.enabled && phase !== "running" && (!!original.trim() || task === "custom") && (task !== "custom" || !!instruction.trim());

  const send = async () => {
    if (!canSend) return;
    const c = new AbortController();
    ctl.current = c;
    const my = ++runId.current;
    setPhase("running");
    setError("");
    setResult(null);
    try {
      const r = await ai.run({ task, instruction: instruction.trim() || undefined, scopeLabel, content: original, context, kind }, c.signal);
      if (my !== runId.current || c.signal.aborted) return;
      setResult(r);
      setPhase("result");
    } catch (e) {
      if (my !== runId.current) return;
      if (c.signal.aborted) {
        setPhase("idle");
        return;
      }
      setError(String((e as Error)?.message ?? e));
      setPhase("error");
    } finally {
      if (ctl.current === c) ctl.current = null;
    }
  };

  const stop = () => {
    runId.current++;
    ctl.current?.abort();
    setPhase("idle");
  };

  const apply = () => {
    if (!result) return;
    if (isStale()) {
      setPhase("stale");
      return;
    }
    onApply(result.text);
    onClose();
  };

  const resultText = result?.text;
  const view = useMemo(() => (resultText === undefined ? null : computeAiDiff(original, resultText, mode === "lines" ? "lines" : "text")), [original, resultText, mode]);
  const cloud = status && !status.local;

  return (
    <aside className="ai-panel" ref={root} aria-label="Trợ lý AI" onKeyDown={(e) => e.key === "Escape" && (phase === "running" ? stop() : onClose())}>
      <header className="ai-head">
        <Icon name="spark" size={20} />
        <h2>Trợ lý AI</h2>
        <button type="button" className="tk-tool" aria-label="Đóng Trợ lý AI" onClick={onClose}>
          <Icon name="close" size={16} />
        </button>
      </header>

      {status && !status.enabled ? (
        <div className="ai-off" role="status">
          <Icon name="info" size={16} />
          <div>
            <strong>Trợ lý AI chưa sẵn sàng.</strong>
            <p>{status.reason ?? "Bật trong Cài đặt → Trợ lý AI."}</p>
            {/^Tổ chức của bạn/.test(status.reason ?? "") ? (
              <p className="ai-muted">
                <OrgLock /> Liên hệ bộ phận IT nếu cần dùng. Mọi tính năng soạn thảo khác vẫn chạy bình thường.
              </p>
            ) : (
              <p className="ai-muted">Bật trong Cài đặt → Trợ lý AI. Mọi tính năng soạn thảo khác vẫn chạy bình thường, không cần mạng.</p>
            )}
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
          <div className="ai-send-box">
            <button type="button" className="ai-link" aria-expanded={showSent} onClick={() => setShowSent((v) => !v)}>
              {cloud ? "Sẽ gửi tới máy chủ đám mây" : "Sẽ gửi tới mô hình trên máy"}: {original.length.toLocaleString("vi-VN")} ký tự{context ? " + ngữ cảnh" : ""} {showSent ? "▴" : "▾"}
            </button>
            {showSent && (
              <pre className="ai-sent" aria-label="Nội dung sẽ gửi">
                {context ? `[Ngữ cảnh] ${context}\n\n` : ""}
                {original}
              </pre>
            )}
          </div>
          <div className="ai-tasks" role="radiogroup" aria-label="Lệnh">
            {list.map((t) => (
              <button key={t} type="button" role="radio" aria-checked={task === t} className={`ai-chip ${task === t ? "is-on" : ""}`} onClick={() => setTask(t)} disabled={phase === "running"}>
                {AI_TASK_LABEL[t]}
              </button>
            ))}
          </div>
          {(task === "custom" || task === "formula") && (
            <textarea
              className="tk-input ai-instr"
              rows={3}
              value={instruction}
              onChange={(e) => setInstruction(e.target.value)}
              placeholder={task === "formula" ? "Mô tả công thức cần (ví dụ: tổng cột Thu khi Danh mục là Lương)" : "Nhập yêu cầu (ví dụ: viết lại thành 3 gạch đầu dòng)"}
              aria-label="Yêu cầu"
            />
          )}
          <div className="ai-actions">
            {phase === "running" ? (
              <button type="button" className="tk-btn" onClick={stop}>
                <Icon name="close" size={14} /> Dừng
              </button>
            ) : (
              <button type="button" className="tk-btn tk-btn-primary" onClick={() => void send()} disabled={!canSend}>
                <Icon name="spark" size={14} /> {result ? "Đề xuất lại" : "Gửi"}
              </button>
            )}
            {phase === "running" && <span className="ai-muted" aria-live="polite">Đang tạo đề xuất…</span>}
          </div>
        </>
      )}

      <div aria-live="polite">
        {phase === "error" && (
          <div className="ai-error" role="alert">
            Không nhận được đề xuất: {error}. Tài liệu không bị thay đổi.
          </div>
        )}
        {phase === "stale" && (
          <div className="ai-error" role="alert">
            Tài liệu đã thay đổi trong lúc chờ AI (REVIEW_CONFLICT). Đề xuất chưa được áp dụng.
            <button type="button" className="tk-btn" onClick={() => void send()}>
              Đề xuất lại
            </button>
          </div>
        )}
        {result && phase !== "stale" && (
          <section className="ai-result" aria-label="Đề xuất thay đổi">
            <h3>Đề xuất thay đổi</h3>
            {view?.kind === "plain" ? (
              <div className="ai-plain" data-testid="ai-diff-plain">
                <p className="ai-muted" role="note">
                  Đề xuất quá dài để hiển thị so sánh chi tiết
                </p>
                <h4>Trước</h4>
                <pre className="ai-plain-text">{original}</pre>
                <h4>Sau</h4>
                <pre className="ai-plain-text">{result.text}</pre>
              </div>
            ) : (
              <div className={`ai-diff ${view?.lines ? "is-lines" : ""}`} data-testid="ai-diff">
                {view?.parts.map((p, i) => (p.added ? <ins key={i}>{p.value}</ins> : p.removed ? <del key={i}>{p.value}</del> : <span key={i}>{p.value}</span>))}
              </div>
            )}
            <h3>Đoạn liên quan</h3>
            <p className="ai-muted">¶ {scopeLabel}</p>
            {result.rationale && (
              <>
                <h3>Lý do đề xuất</h3>
                <p>{result.rationale}</p>
              </>
            )}
            <p className="ai-muted">
              {result.provider} · {result.model}
            </p>
            <div className="ai-actions ai-final">
              <button type="button" className="tk-btn" onClick={() => (setResult(null), setPhase("idle"))}>
                Bỏ qua
              </button>
              <button type="button" className="tk-btn tk-btn-primary" onClick={apply}>
                Áp dụng thay đổi
              </button>
            </div>
          </section>
        )}
      </div>
    </aside>
  );
}

/** Mã định danh yêu cầu cho shell (dùng khi hủy). */
export function nextAiRequestId(): string {
  return `ai${Date.now().toString(36)}${(++seq).toString(36)}`;
}
