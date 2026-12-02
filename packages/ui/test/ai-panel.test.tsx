// @vitest-environment happy-dom
import { act } from "react";
import { createRoot } from "react-dom/client";
import { afterEach, describe, expect, it } from "vitest";
import { AI_DIFF_MAX, AI_DIFF_WORD_LIMIT, AiPanel, computeAiDiff } from "../src/AiPanel";
import type { AiRequest, AiResult, AiService } from "../src/ai";

(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;

function fakeAi(opts: { enabled?: boolean; result?: AiResult; hang?: boolean } = {}) {
  const sent: AiRequest[] = [];
  const svc: AiService = {
    status: async () => (opts.enabled === false ? { enabled: false, local: true, reason: "Trợ lý AI đang tắt." } : { enabled: true, provider: "Ollama", model: "qwen2.5", local: true }),
    run: (req, signal) => {
      sent.push(req);
      if (opts.hang)
        return new Promise((_r, rej) => signal?.addEventListener("abort", () => rej(new Error("aborted"))));
      return Promise.resolve(opts.result ?? { text: "hiện đại, ổn định và phù hợp", rationale: "Rõ hơn", provider: "Ollama", model: "qwen2.5" });
    },
  };
  return { svc, sent };
}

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
const click = async (b?: HTMLElement) => act(async () => b?.click());
afterEach(() => {
  act(() => root.unmount());
  container.remove();
});

describe("AiPanel", () => {
  it("hiển thị phạm vi và số ký tự trước khi gửi; chưa gọi AI", async () => {
    const { svc, sent } = fakeAi();
    await render(<AiPanel ai={svc} kind="prose" scopeLabel="Đoạn 1 · Mục tiêu" original="hiệu quả, ổn định và dễ sử dụng" isStale={() => false} onApply={() => {}} onClose={() => {}} />);
    expect(container.textContent).toContain("Đoạn 1 · Mục tiêu");
    expect(container.textContent).toContain("31 ký tự");
    expect(container.textContent).toContain("Trên máy");
    expect(sent).toHaveLength(0);
  });

  it("gửi đúng phạm vi, hiển thị diff, áp dụng đúng một lần", async () => {
    const { svc, sent } = fakeAi();
    const applied: string[] = [];
    await render(<AiPanel ai={svc} kind="prose" scopeLabel="Đoạn 1" original="hiệu quả, ổn định và dễ sử dụng" isStale={() => false} onApply={(t) => applied.push(t)} onClose={() => {}} />);
    await click(btn("Gửi"));
    await act(async () => new Promise((r) => setTimeout(r, 0)));
    expect(sent[0]).toMatchObject({ task: "rewrite", content: "hiệu quả, ổn định và dễ sử dụng", scopeLabel: "Đoạn 1", kind: "prose" });
    const diff = container.querySelector("[data-testid=ai-diff]")!;
    const dels = [...diff.querySelectorAll("del")].map((d) => d.textContent).join(" ");
    const ins = [...diff.querySelectorAll("ins")].map((d) => d.textContent).join(" ");
    expect(dels).toContain("hiệu");
    expect(dels).toContain("quả");
    expect(ins).toContain("hiện");
    expect(diff.textContent).toContain("ổn định");
    expect(container.textContent).toContain("Rõ hơn");
    await click(btn("Áp dụng thay đổi"));
    expect(applied).toEqual(["hiện đại, ổn định và phù hợp"]);
  });

  it("tài liệu đổi trong lúc chờ → không áp dụng, báo xung đột", async () => {
    const { svc } = fakeAi();
    const applied: string[] = [];
    await render(<AiPanel ai={svc} kind="prose" scopeLabel="Đoạn 1" original="a b c" isStale={() => true} onApply={(t) => applied.push(t)} onClose={() => {}} />);
    await click(btn("Gửi"));
    await act(async () => new Promise((r) => setTimeout(r, 0)));
    await click(btn("Áp dụng thay đổi"));
    expect(applied).toHaveLength(0);
    expect(container.textContent).toContain("REVIEW_CONFLICT");
  });

  it("Dừng hủy yêu cầu và không sửa tài liệu", async () => {
    const { svc } = fakeAi({ hang: true });
    const applied: string[] = [];
    await render(<AiPanel ai={svc} kind="prose" scopeLabel="Đoạn 1" original="a b c" isStale={() => false} onApply={(t) => applied.push(t)} onClose={() => {}} />);
    await click(btn("Gửi"));
    expect(btn("Dừng")).toBeTruthy();
    await click(btn("Dừng"));
    await act(async () => new Promise((r) => setTimeout(r, 0)));
    expect(applied).toHaveLength(0);
    expect(btn("Gửi")).toBeTruthy();
    expect(container.querySelector("[data-testid=ai-diff]")).toBeNull();
  });

  it("AI tắt → hiện lý do, không có nút Gửi", async () => {
    const { svc } = fakeAi({ enabled: false });
    await render(<AiPanel ai={svc} kind="prose" scopeLabel="Đoạn 1" original="a" isStale={() => false} onApply={() => {}} onClose={() => {}} />);
    expect(container.textContent).toContain("Trợ lý AI đang tắt.");
    expect(btn("Gửi")).toBeUndefined();
  });

  it("chế độ dòng dùng diff theo dòng", async () => {
    const { svc } = fakeAi({ result: { text: "# A\nmới\n", provider: "Ollama", model: "m" } });
    await render(<AiPanel ai={svc} kind="markdown" mode="lines" scopeLabel="Dòng 1–2" original={"# A\ncũ\n"} isStale={() => false} onApply={() => {}} onClose={() => {}} />);
    await click(btn("Gửi"));
    await act(async () => new Promise((r) => setTimeout(r, 0)));
    const diff = container.querySelector("[data-testid=ai-diff]")!;
    expect(diff.classList.contains("is-lines")).toBe(true);
    expect(diff.querySelector("del")?.textContent).toBe("cũ\n");
  });
});

describe("AiPanel — giới hạn diff", () => {
  it("> 8000 ký tự → diff theo dòng; > 40000 → chỉ trước/sau", () => {
    const small = computeAiDiff("a b", "a c", "text");
    expect(small).toMatchObject({ kind: "parts", lines: false });
    const mid = "dòng\n".repeat(Math.ceil(AI_DIFF_WORD_LIMIT / 5));
    expect(computeAiDiff(mid, mid + "thêm\n", "text")).toMatchObject({ kind: "parts", lines: true });
    const big = "x".repeat(AI_DIFF_MAX);
    expect(computeAiDiff(big, "y", "text")).toEqual({ kind: "plain" });
  });
  it("đề xuất quá dài: hiển thị thông báo và trước/sau, vẫn áp dụng được", async () => {
    const original = "đoạn văn ".repeat(3000);
    const text = "đề xuất ".repeat(3000);
    const { svc } = fakeAi({ result: { text, provider: "Ollama", model: "q" } });
    const applied: string[] = [];
    await render(<AiPanel ai={svc} kind="prose" scopeLabel="Toàn bộ" original={original} isStale={() => false} onApply={(t) => applied.push(t)} onClose={() => {}} />);
    await click(btn("Gửi"));
    await act(async () => new Promise((r) => setTimeout(r, 0)));
    expect(container.textContent).toContain("Đề xuất quá dài để hiển thị so sánh chi tiết");
    expect(container.querySelector("[data-testid=ai-diff]")).toBeNull();
    expect(container.querySelectorAll(".ai-plain-text")).toHaveLength(2);
    await click(btn("Áp dụng thay đổi"));
    expect(applied).toEqual([text]);
  });
});

describe("AiPanel — tổ chức tắt AI (ORG-01)", () => {
  it("hiện lý do của tổ chức và nhãn Do tổ chức quản lý", async () => {
    const { AiPanel } = await import("../src/AiPanel");
    const { act, createElement } = await import("react");
    const { createRoot } = await import("react-dom/client");
    const ai = { status: async () => ({ enabled: false, local: true, reason: "Tổ chức của bạn đã tắt Trợ lý AI." }), run: async () => ({ text: "" }), cancel: () => undefined } as never;
    const div = document.createElement("div");
    const root = createRoot(div);
    await act(async () => root.render(createElement(AiPanel, { ai, original: "x", scopeLabel: "Đoạn 1", kind: "prose", onApply: () => undefined, onClose: () => undefined } as never)));
    await act(async () => undefined);
    expect(div.textContent).toContain("Tổ chức của bạn đã tắt Trợ lý AI.");
    expect(div.textContent).toContain("Do tổ chức quản lý");
    await act(async () => root.unmount());
  });
});
