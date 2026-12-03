import { useState } from "react";
import { Button, Field, Modal } from "@taki/ui";
import { fieldNameProblem } from "@taki/docx-engine";

/** Hộp hỏi tên cho Chèn → Trường → Trường trộn thư (MERGEFIELD) / Đánh số tự động (SEQ). */
export function FieldNameDialog({ type, onSave, onClose }: { type: "MERGEFIELD" | "SEQ"; onSave: (name: string) => void; onClose: () => void }) {
  const [name, setName] = useState(type === "SEQ" ? "Bang" : "");
  const err = name.trim() ? fieldNameProblem(name) : null;
  const ok = !!name.trim() && !err;
  const submit = () => ok && onSave(name.trim());
  return (
    <Modal
      title={type === "MERGEFIELD" ? "Chèn trường trộn thư" : "Chèn đánh số tự động (SEQ)"}
      onClose={onClose}
      footer={
        <>
          <Button onClick={onClose}>Hủy</Button>
          <Button variant="primary" disabled={!ok} onClick={submit}>
            Chèn
          </Button>
        </>
      }
    >
      <Field
        label={type === "MERGEFIELD" ? "Tên trường (cột dữ liệu)" : "Tên dãy đánh số"}
        hint={type === "MERGEFIELD" ? "Ví dụ: HoTen, DiaChi. Kết quả hiện «HoTen» cho đến khi trộn thư." : "Các trường cùng tên dãy đánh số 1, 2, 3… (ví dụ: Bang, Hinh). Word tính lại khi mở tệp."}
      >
        <input
          className="tk-input dx-field-name"
          autoFocus
          value={name}
          spellCheck={false}
          aria-label={type === "MERGEFIELD" ? "Tên trường trộn thư" : "Tên dãy đánh số"}
          onChange={(e) => setName(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === "Enter" && !e.nativeEvent.isComposing) submit();
          }}
        />
      </Field>
      {err && (
        <p className="dx-eq-err" role="alert">
          {err}
        </p>
      )}
    </Modal>
  );
}
