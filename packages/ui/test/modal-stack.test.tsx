// @vitest-environment happy-dom
import { act, useState } from "react";
import { createRoot } from "react-dom/client";
import { describe, expect, it } from "vitest";
import { Modal } from "../src/components";

(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;

describe("Modal lồng nhau", () => {
  it("Esc chỉ đóng hộp trên cùng; Esc lần nữa đóng hộp dưới", () => {
    const closed: string[] = [];
    function App() {
      const [outer, setOuter] = useState(true);
      const [inner, setInner] = useState(true);
      return outer ? (
        <Modal title="Ngoài" onClose={() => (closed.push("ngoài"), setOuter(false))}>
          <p>Hộp ngoài</p>
          {inner && (
            <Modal title="Trong" onClose={() => (closed.push("trong"), setInner(false))}>
              <p>Hộp trong</p>
            </Modal>
          )}
        </Modal>
      ) : null;
    }
    const host = document.createElement("div");
    document.body.appendChild(host);
    const root = createRoot(host);
    act(() => root.render(<App />));
    const esc = () => act(() => void window.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true })));
    esc();
    expect(closed).toEqual(["trong"]);
    expect(host.querySelectorAll("[role=dialog]").length).toBe(1);
    esc();
    expect(closed).toEqual(["trong", "ngoài"]);
    expect(host.querySelectorAll("[role=dialog]").length).toBe(0);
    act(() => root.unmount());
  });
});
