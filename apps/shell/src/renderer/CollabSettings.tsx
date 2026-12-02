import { useEffect, useState } from "react";

/** COLLAB-01 · "Tên hiển thị" — người khác thấy tên này khi bạn đang sửa một tệp trên thư mục dùng chung. */
export function DisplayNameRow({ value, onCommit }: { value: string | undefined; onCommit: (v: string) => void }) {
  const [draft, setDraft] = useState(value ?? "");
  useEffect(() => setDraft(value ?? ""), [value]);
  const commit = () => {
    const v = draft.trim().slice(0, 100);
    if (v !== (value ?? "")) onCommit(v);
  };
  return (
    <div className="st-row">
      <div>
        <strong>Tên hiển thị khi cộng tác</strong>
        <p>Người khác mở cùng tệp trên thư mục dùng chung sẽ thấy “Tên đang sửa”. Để trống: dùng tên đăng nhập máy tính.</p>
      </div>
      <input
        className="tk-input"
        value={draft}
        maxLength={100}
        placeholder="Tên đăng nhập máy tính"
        aria-label="Tên hiển thị khi cộng tác"
        onChange={(e) => setDraft(e.target.value)}
        onBlur={commit}
        onKeyDown={(e) => {
          if (e.key === "Enter" && !e.nativeEvent.isComposing) commit();
        }}
      />
    </div>
  );
}
