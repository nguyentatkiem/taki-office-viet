// @vitest-environment happy-dom
// Hồi quy cho các lỗi đã được rà soát độc lập xác nhận ở AI hàng loạt (AG-07).
import { act } from "react";
import { createRoot } from "react-dom/client";
import { afterEach, describe, expect, it } from "vitest";
import { EditorSelection, EditorState } from "@codemirror/state";
import { AiBatchPanel } from "../src/AiBatchPanel";
import { newBatchEntries, runAiBatch, type AiBatchItem } from "../src/aiBatch";
import type { AiRequest, AiService, AiStatus } from "../src/ai";
import { captureBlocks } from "../../../apps/html/src/ai-range";
import { sheetBatchRows } from "../../../apps/sheets/src/AiBatchSheet";

(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;

const items = (n: number, pfx = "p", t = (i: number) => `đoạn số ${i} có lỗi chính tả`): AiBatchItem[] =>
  Array.from({ length: n }, (_, i) => ({ id: `${pfx}${i}`, label: `Đoạn ${i + 1}`, text: t(i) }));
let container: HTMLDivElement;
let root: ReturnType<typeof createRoot> | undefined;
async function render(el: React.ReactElement) {
  container = document.createElement("div");
  document.body.appendChild(container);
  root = createRoot(container);
  await act(async () => root!.render(el));
  await act(async () => new Promise((r) => setTimeout(r, 0)));
}
const btn = (label: string) => [...container.querySelectorAll("button")].find((b) => b.textContent?.includes(label)) as HTMLButtonElement | undefined;
const settle = () => act(async () => new Promise((r) => setTimeout(r, 30)));
const boxes = () => [...container.querySelectorAll<HTMLInputElement>(".ai-batch-results input[type=checkbox]")];
afterEach(() => {
  if (!root) return;
  act(() => root!.unmount());
  container.remove();
  root = undefined;
});

describe("AiBatchPanel — hồi quy", () => {
  it("đổi phạm vi → phải đồng ý gửi đám mây lại; mỗi lượt mở bằng beginBatch và gửi kèm mã lượt", async () => {
    const sent: AiRequest[] = [];
    const begun: { id: string; total: number; chars: number; host: string }[] = [];
    const st: AiStatus = { enabled: true, local: false, provider: "Anthropic", model: "m", host: "api.vidu.example" };
    const ai: AiService = {
      status: async () => st,
      run: async (r) => (sent.push(r), { text: r.content + "!", provider: "x", model: "m" }),
      beginBatch: async (b) => (begun.push(b), { token: "f".repeat(32) }),
    };
    const A = items(2, "a");
    const B = items(5, "b", (i) => `nội dung khác ${i}`);
    const el = (its: AiBatchItem[]) => <AiBatchPanel ai={ai} kind="prose" scopeLabel="x" items={its} onApply={() => ({ skipped: 0 })} onClose={() => {}} />;
    await render(el(A));
    await act(async () => (container.querySelector(".ai-consent input") as HTMLInputElement).click());
    await act(async () => root!.render(el(B)));
    expect((container.querySelector(".ai-consent input") as HTMLInputElement).checked).toBe(false);
    expect(btn("Bắt đầu")!.disabled).toBe(true);
    await act(async () => (container.querySelector(".ai-consent input") as HTMLInputElement).click());
    await act(async () => btn("Bắt đầu")!.click());
    await settle();
    expect(begun).toEqual([{ id: expect.any(String), total: 5, chars: B.reduce((n, x) => n + x.text.length, 0), host: "api.vidu.example" }]);
    expect(sent.length).toBe(5);
    expect(sent.every((s) => s.batch?.token === "f".repeat(32) && s.batch.id === begun[0].id)).toBe(true);
    // Đồng ý chỉ cho lượt vừa chạy.
    expect((container.querySelector(".ai-consent input") as HTMLInputElement).checked).toBe(false);
  });

  it("Main từ chối mở lượt → không gửi mục nào, báo lý do", async () => {
    const sent: AiRequest[] = [];
    const ai: AiService = {
      status: async () => ({ enabled: true, local: true, provider: "Ollama", model: "m" }),
      run: async (r) => (sent.push(r), { text: "x", provider: "x", model: "m" }),
      beginBatch: async () => {
        throw new Error("Tổ chức của bạn đã tắt chạy AI hàng loạt");
      },
    };
    await render(<AiBatchPanel ai={ai} kind="prose" scopeLabel="x" items={items(2)} onApply={() => ({ skipped: 0 })} onClose={() => {}} />);
    await act(async () => btn("Bắt đầu")!.click());
    await settle();
    expect(sent.length).toBe(0);
    expect(container.textContent).toContain("đã tắt chạy AI hàng loạt");
  });

  it("Chạy tiếp KHÔNG chọn lại mục người dùng đã bỏ chọn", async () => {
    let failOnce = true;
    const ai: AiService = {
      status: async () => ({ enabled: true, local: true, provider: "Ollama", model: "m" }),
      run: async (r) => {
        if (r.content.includes("số 2") && failOnce) {
          failOnce = false;
          throw Object.assign(new Error("x"), { retryable: false });
        }
        return { text: r.content.replace("lỗi chính tả", "lỗi đã sửa"), provider: "x", model: "m" };
      },
    };
    const applied: { id: string }[][] = [];
    await render(<AiBatchPanel ai={ai} kind="prose" scopeLabel="x" items={items(3)} onApply={(a) => (applied.push(a), { skipped: 0 })} onClose={() => {}} />);
    await act(async () => btn("Bắt đầu")!.click());
    await settle();
    await act(async () => boxes()[0].click()); // bỏ p0
    expect(boxes()[0].checked).toBe(false);
    await act(async () => btn("Chạy tiếp")!.click());
    await settle();
    expect(boxes()[0].checked).toBe(false);
    await act(async () => btn("Áp dụng")!.click());
    expect(applied[0].map((a) => a.id).sort()).toEqual(["p1", "p2"]);
  });

  it("Chạy tiếp dùng lệnh ĐÃ ĐÓNG BĂNG của lượt, không dùng lệnh đang chọn (kể cả Tùy chỉnh rỗng)", async () => {
    const sent: AiRequest[] = [];
    let gate: () => void = () => {};
    const ai: AiService = {
      status: async () => ({ enabled: true, local: true, provider: "Ollama", model: "m" }),
      run: async (r, signal) => {
        sent.push(r);
        if (sent.length === 1) {
          await new Promise<void>((res) => {
            gate = res;
            signal?.addEventListener("abort", () => res());
          });
          if (signal?.aborted) throw new Error("Đã dừng");
        }
        return { text: r.content + "!", provider: "x", model: "m" };
      },
    };
    await render(<AiBatchPanel ai={ai} kind="prose" scopeLabel="x" items={items(3)} onApply={() => ({ skipped: 0 })} onClose={() => {}} />);
    await act(async () => btn("Bắt đầu")!.click());
    await act(async () => btn("Dừng")!.click());
    await settle();
    gate();
    const chips = [...container.querySelectorAll<HTMLButtonElement>(".ai-tasks button")];
    await act(async () => chips[chips.length - 1].click()); // Tùy chỉnh, chưa nhập yêu cầu
    expect(btn("Chạy lại từ đầu")!.disabled).toBe(true);
    await act(async () => btn("Chạy tiếp")!.click());
    await settle();
    expect(sent.length).toBeGreaterThan(1);
    expect(new Set(sent.map((s) => s.task))).toEqual(new Set(["fix"]));
  });

  it("Escape trong lúc gõ dấu (IME) không đóng bảng", async () => {
    let closed = 0;
    const ai: AiService = { status: async () => ({ enabled: true, local: true }), run: async () => ({ text: "", provider: "x", model: "m" }) };
    await render(<AiBatchPanel ai={ai} kind="prose" scopeLabel="x" items={items(1)} onApply={() => ({ skipped: 0 })} onClose={() => closed++} />);
    const aside = container.querySelector("aside")!;
    await act(async () => void aside.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true, isComposing: true })));
    expect(closed).toBe(0);
    await act(async () => void aside.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true })));
    expect(closed).toBe(1);
  });

  it("chặn áp dụng (cột đích chưa hợp lệ) không xóa kết quả đã chạy", async () => {
    const ai: AiService = { status: async () => ({ enabled: true, local: true }), run: async (r) => ({ text: r.content + "!", provider: "x", model: "m" }) };
    const its = items(2);
    const el = (blocked?: string) => <AiBatchPanel ai={ai} kind="table" tasks={["fix"]} scopeLabel="x" items={its} applyBlocked={blocked} onApply={() => ({ skipped: 0 })} onClose={() => {}} />;
    await render(el());
    await act(async () => btn("Bắt đầu")!.click());
    await settle();
    await act(async () => root!.render(el("Nhập tên cột đích (ví dụ C).")));
    expect(container.querySelectorAll("[data-testid=ai-batch-item]").length).toBe(2);
    expect(btn("Áp dụng")!.disabled).toBe(true);
    await act(async () => root!.render(el()));
    expect(btn("Áp dụng")!.disabled).toBe(false);
  });
});

describe("runAiBatch — Retry-After", () => {
  it("chờ ít nhất thời gian máy chủ yêu cầu (đã chặn trần), không chỉ 1/2/4 giây cố định", async () => {
    const waits: number[] = [];
    let t = 0;
    let n = 0;
    const ai: AiService = {
      status: async () => ({ enabled: true, local: true }),
      run: async (r) => {
        if (n++ === 0) throw Object.assign(new Error("429"), { detail: "aiRateLimited", retryable: true, retryAfterMs: 9000 });
        return { text: r.content, provider: "x", model: "m" };
      },
    };
    const ents = newBatchEntries(items(1));
    await runAiBatch(ents, {
      ai,
      request: { task: "fix", kind: "prose" },
      batchId: "b",
      total: 1,
      concurrency: 1,
      random: () => 0.5,
      now: () => t,
      sleep: async (ms) => {
        waits.push(ms);
        t += ms;
      },
    });
    expect(ents[0].state).toBe("done");
    expect(waits[0]).toBeGreaterThanOrEqual(9000);
  });
});

describe("Phạm vi gửi (Markdown/HTML/Excel) — hồi quy", () => {
  it("vùng chọn kết thúc ở đầu dòng không kéo theo khối phía sau", () => {
    const doc = "đoạn một\n\nĐOẠN HAI BÍ MẬT\ndòng tiếp";
    const st = EditorState.create({ doc, selection: EditorSelection.single(0, doc.indexOf("ĐOẠN")) });
    const { blocks } = captureBlocks({ state: st } as never, { skipFences: true });
    expect(blocks.map((b) => b.text)).toEqual(["đoạn một"]);
  });

  it("rào mã 4 dấu ` không bị đóng sớm bởi ``` bên trong", () => {
    const doc = "````md\n```\nAPI_KEY=abc123 code\n````\n\nvăn bản";
    const { blocks } = captureBlocks({ state: EditorState.create({ doc }) } as never, { skipFences: true });
    expect(blocks.map((b) => b.text)).toEqual(["văn bản"]);
    const tilde = "~~~\n```\nbí mật\n~~~\nsau";
    expect(captureBlocks({ state: EditorState.create({ doc: tilde }) } as never, { skipFences: true }).blocks.map((b) => b.text)).toEqual(["sau"]);
  });

  it("HTML: không gửi script, style, chú thích", () => {
    const doc = "<p>Xin chào</p>\n<script>\nconst KEY='abc';\n</script>\n<!-- ghi chú\nnội bộ -->\n<style>.a{}</style>\n<p>Tạm biệt</p>";
    const { blocks } = captureBlocks({ state: EditorState.create({ doc }) } as never, { skipHtmlRaw: true });
    const sent = blocks.map((b) => b.text).join("\n");
    expect(sent).toContain("Xin chào");
    expect(sent).toContain("Tạm biệt");
    expect(sent).not.toMatch(/KEY|ghi chú|nội bộ|\.a\{/);
  });

  it("Excel: dòng bị lọc ẩn không được gửi; vùng cả cột dừng ở dòng dữ liệu cuối", () => {
    const cells = new Map<string, { v: unknown }>([
      ["0,0", { v: "hiện" }],
      ["1,0", { v: "ẨN-BỞI-LỌC lương 50tr" }],
      ["2,0", { v: "hiện 2" }],
    ]);
    const sheet = { cells, filterHidden: [1], rowCount: 3, colCount: 1 } as never;
    const rows = sheetBatchRows(sheet, { r1: 0, c1: 0, r2: 1_048_575, c2: 0 } as never, false);
    expect(rows.map((r) => r.text)).toEqual(["hiện", "hiện 2"]);
    const capped = sheetBatchRows({ cells: new Map(Array.from({ length: 1000 }, (_, i) => [`${i},0`, { v: `d${i}` }])) } as never, { r1: 0, c1: 0, r2: 1_048_575, c2: 0 } as never, false, { maxRows: 301 });
    expect(capped.length).toBe(301);
  });
});
