// @vitest-environment happy-dom
import { act } from "react";
import { createRoot } from "react-dom/client";
import { afterEach, describe, expect, it } from "vitest";
import { AiBatchPanel } from "../src/AiBatchPanel";
import { AI_BATCH_MAX_ITEMS, newBatchEntries, planAiBatch, runAiBatch, type AiBatchItem } from "../src/aiBatch";
import type { AiRequest, AiService, AiStatus } from "../src/ai";

(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;

const items = (n: number, text = (i: number) => `đoạn số ${i} có lỗi chính tả`): AiBatchItem[] => Array.from({ length: n }, (_, i) => ({ id: `p${i}`, label: `Đoạn ${i + 1}`, text: text(i) }));
const rateLimited = () => Object.assign(new Error("Nhà cung cấp đang giới hạn số yêu cầu, thử lại sau"), { detail: "aiRateLimited", retryable: true });
const noSleep = async () => undefined;

describe("planAiBatch", () => {
  it("bỏ mục trống/quá dài, chặn vượt số mục và tổng dung lượng trước khi gửi", () => {
    const p = planAiBatch([{ id: "a", label: "A", text: "  " }, { id: "b", label: "B", text: "x".repeat(20001) }, { id: "c", label: "C", text: "có nội dung" }]);
    expect(p.items.map((i) => i.id)).toEqual(["c"]);
    expect(p.skipped.map((s) => s.reason)).toEqual(["empty", "tooLong"]);
    expect(p.blocked).toBeNull();
    expect(planAiBatch(items(AI_BATCH_MAX_ITEMS + 1)).blocked).toBe("tooMany");
    expect(planAiBatch(items(20, () => "y".repeat(19000))).blocked).toBe("tooLarge");
    expect(planAiBatch([]).blocked).toBe("empty");
  });
});

describe("runAiBatch", () => {
  it("giới hạn đồng thời 2, gửi đúng nội dung từng mục, gắn mã lượt", async () => {
    let inflight = 0;
    let peak = 0;
    const sent: AiRequest[] = [];
    const ai: AiService = {
      status: async () => ({ enabled: true, local: true }),
      run: async (req) => {
        sent.push(req);
        inflight++;
        peak = Math.max(peak, inflight);
        await new Promise((r) => setTimeout(r, 2));
        inflight--;
        return { text: req.content.toUpperCase(), provider: "Mock", model: "m" };
      },
    };
    const ents = newBatchEntries(items(7));
    await runAiBatch(ents, { ai, request: { task: "fix", kind: "prose" }, batchId: "b1", total: 7, concurrency: 2 });
    expect(peak).toBe(2);
    expect(ents.every((e) => e.state === "done")).toBe(true);
    expect(sent.map((s) => s.content).sort()).toEqual(items(7).map((i) => i.text).sort());
    expect(sent.every((s) => s.batch?.id === "b1" && s.batch.total === 7)).toBe(true);
    expect(new Set(sent.map((s) => s.batch!.index)).size).toBe(7);
  });

  it("429 → chờ giãn cách rồi thử lại; lỗi không thử lại được → trạng thái lỗi", async () => {
    let calls = 0;
    const sleeps: number[] = [];
    let clock = 1000;
    const ai: AiService = {
      status: async () => ({ enabled: true, local: true }),
      run: async (req) => {
        calls++;
        if (req.content.includes("số 0") && calls <= 2) throw rateLimited();
        if (req.content.includes("số 1")) throw Object.assign(new Error("Khóa API không hợp lệ"), { detail: "aiAuth", retryable: false });
        return { text: "ok", provider: "Mock", model: "m" };
      },
    };
    const ents = newBatchEntries(items(3));
    await runAiBatch(ents, { ai, request: { task: "fix", kind: "prose" }, batchId: "b2", total: 3, concurrency: 1, baseDelayMs: 100, random: () => 0.5, now: () => clock, sleep: async (ms) => void (sleeps.push(ms), (clock += ms)) });
    expect(ents[0].state).toBe("done");
    expect(ents[0].attempts).toBe(3);
    expect(sleeps.filter((s) => s >= 100)).toEqual([100, 200]);
    expect(ents[1].state).toBe("error");
    expect(ents[1].error).toContain("Khóa API");
    expect(ents[2].state).toBe("done");
  });

  it("Dừng giữa chừng: mục chưa chạy giữ nguyên; chạy tiếp chỉ gửi phần còn lại, không gửi lại mục đã xong", async () => {
    const ctl = new AbortController();
    const sent: string[] = [];
    const ai: AiService = {
      status: async () => ({ enabled: true, local: true }),
      run: async (req, signal) => {
        sent.push(req.content);
        if (sent.length === 2) ctl.abort();
        if (signal?.aborted) throw new Error("Đã dừng");
        return { text: `${req.content}!`, provider: "Mock", model: "m" };
      },
    };
    const ents = newBatchEntries(items(5));
    await runAiBatch(ents, { ai, request: { task: "fix", kind: "prose" }, batchId: "b3", total: 5, signal: ctl.signal, concurrency: 1, sleep: noSleep });
    const doneFirst = ents.filter((e) => e.state === "done").map((e) => e.item.id);
    expect(doneFirst).toEqual(["p0"]);
    expect(ents.filter((e) => e.state === "pending" || e.state === "canceled").length).toBe(4);
    sent.length = 0;
    await runAiBatch(ents, { ai, request: { task: "fix", kind: "prose" }, batchId: "b3", total: 5, concurrency: 1, sleep: noSleep });
    expect(ents.every((e) => e.state === "done")).toBe(true);
    expect(sent).not.toContain(items(5)[0].text);
    expect(sent.length).toBe(4);
  });
});

let container: HTMLDivElement;
let root: ReturnType<typeof createRoot>;
async function render(el: React.ReactElement) {
  container = document.createElement("div");
  document.body.appendChild(container);
  root = createRoot(container);
  await act(async () => root.render(el));
  await act(async () => new Promise((r) => setTimeout(r, 0)));
}
const btn = (label: string) => [...container.querySelectorAll("button")].find((b) => b.textContent?.includes(label)) as HTMLButtonElement | undefined;
const settle = () => act(async () => new Promise((r) => setTimeout(r, 30)));
afterEach(() => {
  if (!root) return;
  act(() => root.unmount());
  container.remove();
  root = undefined as unknown as ReturnType<typeof createRoot>;
});

function svc(status: AiStatus, map: (s: string) => string = (s) => s.replace("lỗi chính tả", "lỗi đã sửa")) {
  const sent: AiRequest[] = [];
  const ai: AiService = { status: async () => status, run: async (req) => (sent.push(req), { text: map(req.content), provider: "Mock", model: "m" }) };
  return { ai, sent };
}

describe("AiBatchPanel", () => {
  it("xem trước số mục, ký tự và máy chủ; đám mây phải tích đồng ý cho lượt này mới chạy", async () => {
    const { ai, sent } = svc({ enabled: true, local: false, provider: "Anthropic", model: "m", host: "api.vidu.example" });
    await render(<AiBatchPanel ai={ai} kind="prose" scopeLabel="Toàn bộ tài liệu" items={items(3)} onApply={() => ({ skipped: 0 })} onClose={() => {}} />);
    const prev = container.querySelector("[data-testid=ai-batch-preview]")!.textContent!;
    expect(prev).toContain("3 mục");
    expect(prev).toContain("api.vidu.example");
    expect(btn("Bắt đầu")!.disabled).toBe(true);
    await act(async () => (container.querySelector(".ai-consent input") as HTMLInputElement).click());
    expect(btn("Bắt đầu")!.disabled).toBe(false);
    await act(async () => btn("Bắt đầu")!.click());
    await settle();
    expect(sent.length).toBe(3);
  });

  it("duyệt từng mục: bỏ chọn một mục → chỉ áp dụng mục được chọn, gọi onApply MỘT lần", async () => {
    const { ai } = svc({ enabled: true, local: true, provider: "Ollama", model: "m" }, (s) => (s.includes("số 1") ? s : s.replace("lỗi chính tả", "lỗi đã sửa")));
    const applied: { id: string; text: string }[][] = [];
    await render(<AiBatchPanel ai={ai} kind="prose" scopeLabel="Vùng chọn" items={items(3)} onApply={(a) => (applied.push(a), { skipped: 0 })} onClose={() => {}} />);
    await act(async () => btn("Bắt đầu")!.click());
    await settle();
    const rows = [...container.querySelectorAll("[data-testid=ai-batch-item]")];
    expect(rows.length).toBe(3);
    expect(rows[1].textContent).toContain("Không đổi");
    const boxes = [...container.querySelectorAll<HTMLInputElement>(".ai-batch-results input[type=checkbox]")];
    expect(boxes.length).toBe(2);
    await act(async () => boxes[1].click());
    await act(async () => btn("Áp dụng 1 mục")!.click());
    expect(applied).toEqual([[{ id: "p0", text: "đoạn số 0 có lỗi đã sửa" }]]);
  });

  it("tổ chức tắt AG-07 → không có nút chạy, nêu lý do", async () => {
    const { ai } = svc({ enabled: true, local: true, batchDisabled: "Tổ chức của bạn đã tắt chạy AI hàng loạt." });
    await render(<AiBatchPanel ai={ai} kind="prose" scopeLabel="x" items={items(2)} onApply={() => ({ skipped: 0 })} onClose={() => {}} />);
    expect(container.textContent).toContain("Tổ chức của bạn đã tắt chạy AI hàng loạt.");
    expect(btn("Bắt đầu")).toBeUndefined();
  });
});
