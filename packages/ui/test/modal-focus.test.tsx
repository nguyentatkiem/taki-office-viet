// @vitest-environment happy-dom
import { act, useState } from "react";
import { createRoot } from "react-dom/client";
import { describe, expect, it } from "vitest";
import { Modal } from "../src/components";

(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;

/**
 * Hồi quy: chèn trường trộn thư từ hộp thoại → onSave đưa tiêu điểm về vùng soạn; khi hộp đóng, Modal trả tiêu điểm về
 * phần tử trước khi mở (nút ruy-băng) → phím Enter gõ ngay sau đó đi nhầm chỗ và bị mất.
 */
describe("Modal trả tiêu điểm khi đóng", () => {
  const setup = (moveFocus: boolean) => {
    const host = document.createElement("div");
    document.body.appendChild(host);
    const btn = document.createElement("button");
    btn.textContent = "Ruy-băng";
    const area = document.createElement("div");
    area.tabIndex = 0;
    area.className = "vung-soan";
    document.body.append(btn, area);
    btn.focus();
    let close: () => void = () => undefined;
    function App() {
      const [open, setOpen] = useState(true);
      close = () => {
        if (moveFocus) area.focus();
        setOpen(false);
      };
      return open ? (
        <Modal title="Chèn trường" onClose={() => setOpen(false)}>
          <input aria-label="Tên" />
        </Modal>
      ) : null;
    }
    const root = createRoot(host);
    act(() => root.render(<App />));
    return { root, btn, area, host, close: () => act(() => close()) };
  };

  it("thao tác của hộp đã đưa tiêu điểm đi nơi khác → không giành lại", () => {
    const t = setup(true);
    expect(document.activeElement?.getAttribute("aria-label")).toBe("Tên");
    t.close();
    expect(document.activeElement).toBe(t.area);
    act(() => t.root.unmount());
    t.btn.remove();
    t.area.remove();
    t.host.remove();
  });

  it("đóng bình thường (tiêu điểm còn trong hộp) → trả về phần tử trước khi mở", () => {
    const t = setup(false);
    t.close();
    expect(document.activeElement).toBe(t.btn);
    act(() => t.root.unmount());
    t.btn.remove();
    t.area.remove();
    t.host.remove();
  });
});
