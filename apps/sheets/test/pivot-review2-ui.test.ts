// @vitest-environment happy-dom
// Hồi quy lượt rà soát thứ hai (PivotTable trong trình Excel). Dữ liệu hư cấu.
import { act, createElement, createRef } from "react";
import { createRoot } from "react-dom/client";
import { describe, expect, it } from "vitest";
import { key, loadXlsx, newWorkbook, saveXlsx } from "@taki/xlsx-gateway";
import { SheetEditor } from "../src/SheetEditor";

(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

interface Handle {
  serialize(): Promise<Uint8Array>;
}
async function mountBytes(bytes: Uint8Array | null) {
  const log = { changed: 0, notes: [] as string[] };
  const host = {
    changed: () => log.changed++,
    notify: (m: string) => log.notes.push(m),
    setStatus: () => {},
    confirm: async () => true,
    command: () => {},
    saveOutput: async () => true,
  };
  const ref = createRef<Handle>();
  const el = document.createElement("div");
  document.body.appendChild(el);
  const root = createRoot(el);
  await act(async () =>
    root.render(
      createElement(SheetEditor as never, { ref, doc: { docId: "x", format: "xlsx", displayName: "a.xlsx", bytes, readOnly: false, warnings: [] }, host, active: true }),
    ),
  );
  await act(async () => {
    await sleep(300);
  });
  return { el, ref, log, unmount: () => act(async () => root.unmount()) };
}
async function mountSheets(rows: (string | number)[][]) {
  const w = newWorkbook();
  w.sheets[0].name = "D";
  rows.forEach((row, r) => row.forEach((v, c) => w.sheets[0].cells.set(key(r, c), { v, t: typeof v === "number" ? "n" : "s" })));
  return mountBytes(await saveXlsx(w));
}
const click = async (b: Element | null | undefined) => {
  if (!b) throw new Error("không thấy nút");
  await act(async () => {
    (b as HTMLElement).click();
    await sleep(20);
  });
};
const btn = (el: Element, label: string) => [...el.querySelectorAll("button")].find((b) => b.getAttribute("aria-label") === label || b.textContent?.trim() === label);
const tab = (el: Element, t: string) => click([...el.querySelectorAll("[role=tab]")].find((x) => x.textContent === t));
async function setInput(inp: Element | null, v: string) {
  if (!inp) throw new Error("không thấy ô nhập");
  const proto = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, "value")!;
  await act(async () => {
    proto.set!.call(inp, v);
    inp.dispatchEvent(new Event("input", { bubbles: true }));
    await sleep(10);
  });
}
async function checkField(el: Element, name: string) {
  const lab = [...el.querySelectorAll(".xs-pv-field label")].find((l) => l.textContent?.trim() === name);
  await click(lab?.querySelector("input"));
}
async function createPivot(el: Element, opts: { source?: string; fields: string[]; auto?: boolean }) {
  await tab(el, "Chèn");
  await click(btn(el, "PivotTable — tạo hoặc sửa bảng tổng hợp"));
  if (opts.source) await setInput(el.querySelector('input[aria-label="Vùng nguồn"]'), opts.source);
  for (const f of opts.fields) await checkField(el, f);
  if (opts.auto) await click([...el.querySelectorAll(".xs-pv-opts label")].find((l) => l.textContent?.includes("Tự làm mới"))?.querySelector("input"));
  await act(async () => {
    await sleep(300);
  });
  await click(btn(el, "Tạo"));
  await act(async () => {
    await sleep(50);
  });
}
const DATA = [["Vùng", "Tiền"], ["Bắc", 1], ["Nam", 2], ["Bắc", 4]];
const dump = (s: { cells: Map<string, { v: unknown }> }) => [...s.cells.entries()].map(([k, c]) => `${k}=${String(c.v)}`).sort().join(" ");

describe("PivotTable trong trình Excel (rà soát lượt 2)", () => {
  it("nguồn gõ không kèm tên sheet: Làm mới vẫn tính theo sheet nguồn", async () => {
    const { el, ref, log, unmount } = await mountSheets(DATA);
    await createPivot(el, { source: "A1:B4", fields: ["Vùng", "Tiền"] });
    const m1 = (await loadXlsx(await ref.current!.serialize())).model;
    expect(m1.sheets[1].pivots![0].source).toMatch(/^'?D'?!\$?A\$?1:\$?B\$?4$/);
    const before = dump(m1.sheets[1]);
    await tab(el, "Dữ liệu");
    await click(btn(el, "Làm mới mọi PivotTable"));
    expect(log.notes.at(-1)).not.toMatch(/Chưa làm mới/);
    const m2 = (await loadXlsx(await ref.current!.serialize())).model;
    expect(dump(m2.sheets[1])).toBe(before);
    await unmount();
  });
  it("trang PivotTable mới + chèn cột → vẫn lưu được", async () => {
    const { el, ref, unmount } = await mountSheets(DATA);
    await createPivot(el, { fields: ["Vùng", "Tiền"] });
    await tab(el, "Chèn");
    await click(btn(el, "Chèn cột bên trái"));
    await expect(ref.current!.serialize()).resolves.toBeInstanceOf(Uint8Array);
    await unmount();
  });
  it("tài liệu mới trống + chèn cột → vẫn lưu được", async () => {
    const { el, ref, unmount } = await mountBytes(null);
    await tab(el, "Chèn");
    await click(btn(el, "Chèn cột bên trái"));
    await expect(ref.current!.serialize()).resolves.toBeInstanceOf(Uint8Array);
    await unmount();
  });
  it("Sửa PivotTable rồi Cập nhật mà không đổi gì: không đánh dấu đã sửa", async () => {
    const { el, log, unmount } = await mountSheets(DATA);
    await createPivot(el, { fields: ["Vùng", "Tiền"] });
    const c0 = log.changed;
    await tab(el, "Chèn");
    await click(btn(el, "PivotTable — tạo hoặc sửa bảng tổng hợp"));
    await act(async () => {
      await sleep(300);
    });
    await click(btn(el, "Cập nhật"));
    await act(async () => {
      await sleep(50);
    });
    expect(log.changed - c0).toBe(0);
    expect(log.notes.at(-1)).toMatch(/không có thay đổi/);
    await unmount();
  });
  it("Tự làm mới được lưu trong tệp", async () => {
    const { el, ref, unmount } = await mountSheets(DATA);
    await createPivot(el, { fields: ["Vùng", "Tiền"], auto: true });
    const m = (await loadXlsx(await ref.current!.serialize())).model;
    expect(m.sheets[1].pivots?.[0].autoRefresh).toBe(true);
    await unmount();
  });
});
