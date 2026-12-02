import { useState } from "react";
import { t } from "@taki/i18n";
import { Button, Modal } from "@taki/ui";

export interface PasswordRequest {
  name: string;
  /** Lần nhập trước sai. */
  wrong: boolean;
  resolve: (password: string | null) => void;
}

/**
 * Hỏi mật khẩu mở tệp Word/Excel/PowerPoint 97–2003 (CORE-13). Mật khẩu chỉ được gửi cho tiến trình chuyển đổi một lần,
 * không lưu, không hiện lại. Tệp chỉ "bảo vệ chống sửa" không hỏi (được mở khóa tự động).
 */
export function LegacyPasswordDialog({ req }: { req: PasswordRequest }) {
  const [pw, setPw] = useState("");
  const submit = () => {
    if (pw) req.resolve(pw);
  };
  return (
    <Modal
      title={`Mật khẩu cho “${req.name}”`}
      onClose={() => req.resolve(null)}
      footer={
        <>
          <Button variant="primary" disabled={!pw} onClick={submit}>
            Mở
          </Button>
          <Button onClick={() => req.resolve(null)}>{t("actions.cancel")}</Button>
        </>
      }
    >
      <p>Tệp được bảo vệ bằng mật khẩu. Ứng dụng sẽ mở một bản sao không có mật khẩu; tệp gốc không bị thay đổi và mật khẩu không được lưu.</p>
      {req.wrong && (
        <p role="alert" style={{ color: "var(--danger)", fontWeight: 600 }}>
          Mật khẩu không đúng — hãy thử lại.
        </p>
      )}
      <input
        className="tk-input"
        type="password"
        autoFocus
        autoComplete="off"
        aria-label="Mật khẩu mở tệp"
        value={pw}
        onChange={(e) => setPw(e.target.value)}
        onKeyDown={(e) => {
          if (e.key === "Enter" && !e.nativeEvent.isComposing) submit();
        }}
      />
    </Modal>
  );
}
