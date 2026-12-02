import { useState } from "react";
import type { CommentInfo } from "@taki/docx-engine";
import { initialsOf } from "@taki/docx-engine";
import { Button } from "@taki/ui";
import { DxIcon } from "./parts";
import type { ChangeItem } from "./review";

export function fmtWhen(iso: string): string {
  const t = Date.parse(iso);
  if (!Number.isFinite(t)) return "";
  const d = new Date(t);
  const now = new Date();
  const time = d.toLocaleTimeString("vi-VN", { hour: "2-digit", minute: "2-digit" });
  if (d.toDateString() === now.toDateString()) return `Hôm nay ${time}`;
  return `${d.toLocaleDateString("vi-VN", { day: "2-digit", month: "2-digit", year: "numeric" })} ${time}`;
}

const AVATAR_COLORS = ["#2b6cdf", "#1e8a4c", "#c2541b", "#7a4ad8", "#b3261e", "#0f766e"];
function colorOf(name: string) {
  let h = 0;
  for (const c of name) h = (h * 31 + c.charCodeAt(0)) | 0;
  return AVATAR_COLORS[Math.abs(h) % AVATAR_COLORS.length];
}

function Avatar({ name, initials }: { name: string; initials?: string }) {
  return (
    <span className="dx-avatar" style={{ background: colorOf(name) }} aria-hidden="true">
      {initials || initialsOf(name)}
    </span>
  );
}

export function ReviewPanel(props: {
  tab: "comments" | "changes";
  setTab: (t: "comments" | "changes") => void;
  comments: CommentInfo[];
  anchored: Set<string>;
  changes: ChangeItem[];
  activeComment: string | null;
  readOnly: boolean;
  onSelectComment: (id: string) => void;
  onReply: (parentId: string, text: string) => void;
  onResolve: (id: string, done: boolean) => void;
  onDelete: (id: string) => void;
  onSelectChange: (c: ChangeItem) => void;
  onResolveChange: (c: ChangeItem, action: "accept" | "reject") => void;
  onClose: () => void;
}) {
  const roots = props.comments.filter((c) => !c.parentId || !props.comments.some((p) => p.id === c.parentId));
  const [filter, setFilter] = useState<"all" | "open" | "done">("all");
  const shown = roots.filter((c) => (filter === "all" ? true : filter === "open" ? !c.done : !!c.done));
  return (
    <aside className="dx-review" aria-label="Xem lại">
      <div className="dx-review-tabs" role="tablist">
        <button type="button" role="tab" aria-selected={props.tab === "comments"} className={props.tab === "comments" ? "is-active" : ""} onClick={() => props.setTab("comments")}>
          Nhận xét ({roots.length})
        </button>
        <button type="button" role="tab" aria-selected={props.tab === "changes"} className={props.tab === "changes" ? "is-active" : ""} onClick={() => props.setTab("changes")}>
          Thay đổi ({props.changes.length})
        </button>
        <button type="button" className="dx-review-close" aria-label="Đóng bảng xem lại" onClick={props.onClose}>
          ×
        </button>
      </div>
      {props.tab === "comments" && (
        <div className="dx-review-body">
          <div className="dx-review-filter">
            <select className="tk-select" value={filter} onChange={(e) => setFilter(e.target.value as typeof filter)} aria-label="Lọc nhận xét">
              <option value="all">Tất cả nhận xét</option>
              <option value="open">Chưa giải quyết</option>
              <option value="done">Đã giải quyết</option>
            </select>
          </div>
          {!shown.length && <p className="tk-empty">Chưa có nhận xét. Chọn đoạn chữ rồi bấm Xem lại → Nhận xét mới.</p>}
          {shown.map((c) => (
            <CommentCard
              key={c.id}
              c={c}
              replies={props.comments.filter((r) => r.parentId === c.id)}
              detached={!props.anchored.has(c.id)}
              active={props.activeComment === c.id}
              readOnly={props.readOnly}
              onSelect={() => props.onSelectComment(c.id)}
              onReply={(t) => props.onReply(c.id, t)}
              onResolve={() => props.onResolve(c.id, !c.done)}
              onDelete={() => props.onDelete(c.id)}
            />
          ))}
        </div>
      )}
      {props.tab === "changes" && (
        <div className="dx-review-body">
          {!props.changes.length && <p className="tk-empty">Không có thay đổi được theo dõi.</p>}
          {props.changes.map((ch, i) => (
            <div key={`${ch.from}-${i}`} className={`dx-change is-${ch.kind}`}>
              <button type="button" className="dx-change-main" onClick={() => props.onSelectChange(ch)}>
                <span className="dx-change-icon" aria-hidden="true">
                  <DxIcon name={ch.kind === "insertion" ? "pen" : "trash"} size={16} />
                </span>
                <span className="dx-change-text">
                  <strong>{ch.kind === "insertion" ? "Đã chèn" : "Đã xóa"}</strong>
                  <span className="dx-change-snippet">{ch.text.length > 80 ? `${ch.text.slice(0, 80)}…` : ch.text}</span>
                  <span className="dx-change-meta">
                    {ch.author || "Không rõ"} · {fmtWhen(ch.date)}
                  </span>
                </span>
              </button>
              {!props.readOnly && (
                <span className="dx-change-actions">
                  <button type="button" className="dx-mini ok" title="Chấp nhận" aria-label="Chấp nhận thay đổi" onClick={() => props.onResolveChange(ch, "accept")}>
                    ✓
                  </button>
                  <button type="button" className="dx-mini no" title="Từ chối" aria-label="Từ chối thay đổi" onClick={() => props.onResolveChange(ch, "reject")}>
                    ✕
                  </button>
                </span>
              )}
            </div>
          ))}
        </div>
      )}
    </aside>
  );
}

function CommentCard({ c, replies, detached, active, readOnly, onSelect, onReply, onResolve, onDelete }: {
  c: CommentInfo;
  replies: CommentInfo[];
  detached: boolean;
  active: boolean;
  readOnly: boolean;
  onSelect: () => void;
  onReply: (t: string) => void;
  onResolve: () => void;
  onDelete: () => void;
}) {
  const [reply, setReply] = useState("");
  return (
    <div className={`dx-ccard ${active ? "is-active" : ""} ${c.done ? "is-done" : ""}`} onClick={onSelect} role="group" aria-label={`Nhận xét của ${c.author}`}>
      <div className="dx-ccard-head">
        <Avatar name={c.author} initials={c.initials} />
        <div>
          <strong>{c.author || "Không rõ"}</strong>
          <span>{fmtWhen(c.date)}</span>
        </div>
        {c.done && <span className="dx-done-chip">Đã giải quyết</span>}
      </div>
      <p className="dx-ccard-text">{c.text}</p>
      {detached && <p className="dx-ccard-warn">Đoạn chữ được nhận xét đã bị xóa — nhận xét sẽ không được lưu.</p>}
      {replies.map((r) => (
        <div key={r.id} className="dx-reply">
          <Avatar name={r.author} initials={r.initials} />
          <div>
            <strong>{r.author}</strong> <span>{fmtWhen(r.date)}</span>
            <p>{r.text}</p>
          </div>
        </div>
      ))}
      {!readOnly && (
        <>
          <div className="dx-ccard-actions">
            <button type="button" className="dx-link-btn" onClick={(e) => (e.stopPropagation(), onResolve())}>
              {c.done ? "Mở lại" : "✓ Giải quyết"}
            </button>
            <button type="button" className="dx-link-btn danger" onClick={(e) => (e.stopPropagation(), onDelete())}>
              Xóa
            </button>
          </div>
          <div className="dx-reply-box" onClick={(e) => e.stopPropagation()}>
            <input
              className="tk-input"
              placeholder="Viết phản hồi…"
              aria-label="Viết phản hồi"
              value={reply}
              onChange={(e) => setReply(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === "Enter" && !e.nativeEvent.isComposing && reply.trim()) {
                  onReply(reply.trim());
                  setReply("");
                }
              }}
            />
            <Button disabled={!reply.trim()} onClick={() => (onReply(reply.trim()), setReply(""))}>
              Trả lời
            </Button>
          </div>
        </>
      )}
    </div>
  );
}
