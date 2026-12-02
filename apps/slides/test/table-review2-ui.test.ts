// @vitest-environment happy-dom
// Hồi quy rà soát lượt 2: sửa ô bảng trong trình PowerPoint (lưu/nhân bản slide khi đang gõ). Dữ liệu hư cấu.
import { act, createElement, createRef } from "react";
import { createRoot } from "react-dom/client";
import { describe, expect, it } from "vitest";
import { loadPptx } from "@taki/pptx-engine";
import { SlidesEditor } from "../src/SlidesEditor";
import { styledTablePptx } from "../../../packages/pptx-engine/test/styled-fixture";

(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

interface Handle {
  serialize(): Promise<Uint8Array>;
}
async function mount() {
  const bytes = await styledTablePptx();
  const log = { changed: 0, notes: [] as string[] };
  const host = { changed: () => log.changed++, notify: (m: string) => log.notes.push(m), setStatus: () => {}, confirm: async () => true, command: () => {}, saveOutput: async () => true };
  const ref = createRef<Handle>();
  const el = document.createElement("div");
  document.body.appendChild(el);
  const root = createRoot(el);
  await act(async () =>
    root.render(createElement(SlidesEditor as never, { ref, doc: { docId: "x", format: "pptx", displayName: "a.pptx", bytes, readOnly: false, warnings: [] }, host, active: true })),
  );
  await act(async () => {
    await sleep(500);
  });
  return { el, ref, log, unmount: () => act(async () => root.unmount()) };
}
/** Chữ ô (1,1) của bảng trên từng slide. */
const texts = async (bytes: Uint8Array) =>
  (await loadPptx(bytes)).deck.slides.map((s) =>
    s.shapes
      .filter((x) => x.kind === "table")
      .map((x) => x.table!.rows[1].cells[1].paras.map((p) => p.runs.map((r) => r.text).join("")).join("/"))
      .join(","),
  );
async function startEdit(el: HTMLElement, text: string) {
  const td = el.querySelector('.ps-stage td[data-r="1"][data-c="1"]');
  if (!td) throw new Error("không thấy ô");
  await act(async () => {
    td.dispatchEvent(new MouseEvent("dblclick", { bubbles: true }));
    await sleep(30);
  });
  const ed = el.querySelector(".ps-cell-edit") as HTMLElement | null;
  if (!ed) throw new Error("không vào chế độ sửa ô");
  ed.innerHTML = `<p>${text}</p>`;
  return ed;
}

describe("sửa ô bảng trong lúc lưu/nhân bản slide", () => {
  it("lưu trong lúc đang gõ trong ô: tệp có chữ mới, vẫn ở chế độ sửa", async () => {
    const { el, ref, log, unmount } = await mount();
    await startEdit(el, "GÕ MỚI");
    const c0 = log.changed;
    const b = await ref.current!.serialize();
    expect((await texts(b))[0]).toBe("GÕ MỚI");
    expect(log.changed - c0).toBe(1);
    expect(el.querySelector(".ps-cell-edit")).not.toBeNull();
    // Lưu lần nữa không có thay đổi: không đánh dấu đã sửa.
    await ref.current!.serialize();
    expect(log.changed - c0).toBe(1);
    await unmount();
  });
  it("nhân bản slide trong lúc đang gõ trong ô: chữ ở lại slide gốc", async () => {
    const { el, ref, unmount } = await mount();
    const ed = await startEdit(el, "GÕ MỚI");
    const dup = [...el.querySelectorAll("button")].find((b) => (b.getAttribute("aria-label") ?? b.textContent ?? "").includes("Nhân bản slide"));
    expect(dup).toBeTruthy();
    await act(async () => {
      ed.dispatchEvent(new FocusEvent("blur", { relatedTarget: dup ?? null }));
      (dup as HTMLElement).click();
      await sleep(30);
    });
    const ed2 = el.querySelector(".ps-cell-edit");
    if (ed2)
      await act(async () => {
        ed2.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
        await sleep(30);
      });
    const t = await texts(await ref.current!.serialize());
    // Slide gốc và bản sao đều có chữ mới (đã ghi trước khi nhân bản); slide trống giữ nguyên.
    expect(t.slice(0, 2)).toEqual(["GÕ MỚI", "GÕ MỚI"]);
    await unmount();
  });
});
