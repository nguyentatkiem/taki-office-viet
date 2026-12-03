// @vitest-environment happy-dom
/**
 * W3a — sửa lỗi sau rà soát (trình soạn): bộ nhớ đệm SVG loại theo LRU nhưng không loại ảnh đang dùng / lô đang chạy,
 * khung nhìn yêu cầu lại khi thiếu; lỗi người nghe không làm treo `whenVectorsIdle`; ảnh bị hoãn do hết hạn chót lô
 * chạy lô sau; đóng tài liệu bỏ kết quả không còn dùng; bản sao công thức mới có khóa riêng và in đúng công thức của
 * chính nó; khay nhớ mang SVG + siêu tệp gốc. Dữ liệu hư cấu.
 */
import { Editor } from "@tiptap/core";
import StarterKit from "@tiptap/starter-kit";
import { Fragment } from "@tiptap/pm/model";
import { afterEach, describe, expect, it } from "vitest";
import type { VectorRequest, VectorWorkerLike } from "@taki/docx-engine";
import { equationsForPrint, NoteRef, stripSourceIds } from "../src/extensions";
import {
  dropUnusedVectors,
  requestVectors,
  resetVectorCache,
  resolveVectorHtml,
  retainVectors,
  setVectorWorkerFactory,
  subscribeVectors,
  vectorCacheChars,
  vectorResult,
  VECTOR_PENDING_URI,
  whenVectorsIdle,
  WordImage,
} from "../src/vectors";

const src = (i: number) => `data:image/x-emf;base64,${Buffer.from(`fake-emf-${i}`).toString("base64")}`;
const SVG = "data:image/svg+xml;base64,QUJD";
let editor: Editor | null = null;
afterEach(() => {
  editor?.destroy();
  editor = null;
  setVectorWorkerFactory(null);
  resetVectorCache();
});

/** Worker giả trả `reply(m)` sau `delay` ms. */
function factory(reply: (m: VectorRequest) => string | null, delay = 1, log: string[] = []) {
  return () => {
    const w: VectorWorkerLike = {
      onmessage: null,
      onerror: null,
      postMessage(m) {
        log.push(`post:${m.id}`);
        setTimeout(() => w.onmessage?.({ data: { id: m.id, uri: reply(m) } }), delay);
      },
      terminate() {
        log.push("terminate");
      },
    };
    return w;
  };
}
const states = () => [...editor!.view.dom.querySelectorAll("img[data-tk-vector]")].map((i) => i.getAttribute("data-tk-vector"));

describe("W3a · bộ nhớ đệm ảnh vector (vectors.ts)", () => {
  it("#1 vượt trần giữa lô: không xóa sạch; ảnh đang hiển thị không bị loại; bản in không còn ô 'đang vẽ'", async () => {
    resetVectorCache(200); // trần rất nhỏ: mỗi kết quả đã vượt trần
    const big = `data:image/svg+xml;base64,${"A".repeat(400)}`;
    setVectorWorkerFactory(factory(() => big), { totalMs: 5000 });
    editor = new Editor({ extensions: [StarterKit, WordImage], content: `<p><img src="${src(1)}"><img src="${src(2)}"></p>` });
    await whenVectorsIdle();
    expect(states()).toEqual(["1", "1"]);
    expect(resolveVectorHtml(editor.getHTML())).not.toContain(VECTOR_PENDING_URI);
    // Khóa (data URI dài) được tính vào dung lượng.
    expect(vectorCacheChars()).toBe(2 * big.length + src(1).length + src(2).length);
    // Kết quả không ai dùng thì bị loại theo LRU khi vượt trần.
    requestVectors([{ key: "lone", kind: "emf", b64: "" }]);
    await whenVectorsIdle();
    expect(vectorResult("lone")).toBeUndefined();
    expect(vectorResult(src(1))).toBe(big);
  });

  it("#1b khung nhìn mất kết quả (bị loại) → tự yêu cầu lại, không kẹt 'đang vẽ'", async () => {
    const log: string[] = [];
    setVectorWorkerFactory(factory(() => SVG, 1, log), { totalMs: 5000 });
    editor = new Editor({ extensions: [StarterKit, WordImage], content: `<p><img src="${src(3)}"></p>` });
    await whenVectorsIdle();
    expect(states()).toEqual(["1"]);
    // Giả lập: kết quả bị bỏ (đóng tài liệu khác) dù khung nhìn còn — bỏ giữ chỗ rồi dọn.
    resetVectorCache();
    editor.view.dispatch(editor.state.tr.insertText("x", 1)); // không làm khung nhìn ảnh dựng lại
    requestVectors([]);
    const off = subscribeVectors(() => undefined);
    off();
    // Lần thông báo kế tiếp (một ảnh khác xong) khiến khung nhìn thấy thiếu và yêu cầu lại.
    requestVectors([{ key: "other", kind: "emf", b64: "" }]);
    await whenVectorsIdle();
    expect(states()).toEqual(["1"]);
    expect(log.filter((x) => x.startsWith("post")).length).toBe(3);
  });

  it("#2 người nghe ném lỗi / lô lỗi → whenVectorsIdle vẫn xong; chờ xuất có giới hạn thời gian", async () => {
    setVectorWorkerFactory(factory(() => SVG), { totalMs: 1000 });
    const off = subscribeVectors(() => {
      throw new Error("người nghe hỏng");
    });
    const errors: unknown[] = [];
    const orig = console.error;
    console.error = (e: unknown) => void errors.push(e);
    try {
      requestVectors([
        { key: "k-throw", kind: "emf", b64: "" },
        { key: "k-throw2", kind: "emf", b64: "" },
      ]);
      const r = await Promise.race([whenVectorsIdle().then(() => "idle"), new Promise((res) => setTimeout(() => res("HANG"), 1500))]);
      expect(r).toBe("idle");
      expect(vectorResult("k-throw")).toBe(SVG);
      // Nhà máy worker ném lỗi giữa chừng (lô bị từ chối) → vẫn giải phóng.
      setVectorWorkerFactory(() => {
        throw new Error("không tạo được worker");
      });
      requestVectors([{ key: "k-fail", kind: "emf", b64: "" }]);
      expect(await Promise.race([whenVectorsIdle().then(() => "idle"), new Promise((res) => setTimeout(() => res("HANG"), 1500))])).toBe("idle");
      expect(vectorResult("k-fail")).toBeNull();
    } finally {
      console.error = orig;
      off();
    }
    // Lô treo vô hạn (worker không trả lời, không hạn chót ngắn): chờ xuất bị chặn trên.
    setVectorWorkerFactory(factory(() => SVG, 60_000), { totalMs: 600, perImageMs: 600, graceMs: 10 });
    requestVectors([{ key: "k-slow", kind: "emf", b64: "" }]);
    const t0 = Date.now();
    await whenVectorsIdle(80);
    expect(Date.now() - t0).toBeLessThan(400);
    expect(vectorResult("k-slow")).toBeUndefined(); // vẫn đang chạy
    await whenVectorsIdle(); // dọn cho test sau
  });

  it("#7 ảnh chưa thử vì hết hạn chót lô → chạy ở lô sau, không bị lưu là 'hỏng'", async () => {
    const log: string[] = [];
    setVectorWorkerFactory(factory(() => SVG, 30, log), { totalMs: 150 });
    const n = 20;
    editor = new Editor({ extensions: [StarterKit, WordImage], content: `<p>${Array.from({ length: n }, (_, i) => `<img src="${src(100 + i)}">`).join("")}</p>` });
    await whenVectorsIdle();
    expect(states().filter((s) => s === "1").length).toBe(n);
    expect(log.filter((x) => x.startsWith("post")).length).toBe(n);
  });

  it("đóng tài liệu: kết quả không còn dùng (kể cả khóa data URI dài, ảnh hỏng) bị bỏ; ảnh còn giữ thì ở lại", async () => {
    setVectorWorkerFactory(factory((m) => (m.b64 === "bad" ? null : SVG)), { totalMs: 5000 });
    const huge = `data:image/x-emf;base64,${"Q".repeat(200_000)}`;
    const keep = retainVectors(["hf-key"]);
    requestVectors([
      { key: huge, kind: "emf", b64: "bad" },
      { key: "hf-key", kind: "emf", b64: "" },
    ]);
    await whenVectorsIdle();
    expect(vectorResult(huge)).toBeNull();
    dropUnusedVectors();
    expect(vectorResult(huge)).toBeUndefined();
    expect(vectorResult("hf-key")).toBe(SVG);
    keep();
    dropUnusedVectors();
    expect(vectorResult("hf-key")).toBeUndefined();
    expect(vectorCacheChars()).toBe(0);
  });

  it("thông báo gom theo khung hình: một lô nhiều ảnh → ít lần vẽ lại", async () => {
    setVectorWorkerFactory(factory(() => SVG, 0), { totalMs: 5000 });
    // Khung hình dài (60 ms) để quan sát việc gom một cách tất định.
    const raf = globalThis.requestAnimationFrame;
    const caf = globalThis.cancelAnimationFrame;
    globalThis.requestAnimationFrame = ((f: FrameRequestCallback) => setTimeout(() => f(0), 60) as unknown as number) as typeof raf;
    globalThis.cancelAnimationFrame = ((h: number) => clearTimeout(h)) as typeof caf;
    let calls = 0;
    const off = subscribeVectors(() => void calls++);
    try {
      requestVectors(Array.from({ length: 10 }, (_, i) => ({ key: `n${i}`, kind: "emf" as const, b64: "" })));
      await whenVectorsIdle();
    } finally {
      off();
      globalThis.requestAnimationFrame = raf;
      globalThis.cancelAnimationFrame = caf;
    }
    expect(calls).toBeGreaterThanOrEqual(1);
    expect(calls).toBeLessThan(10);
  });

  it("khay nhớ: HTML sao chép dùng SVG (ứng dụng khác vẽ được) + data-tk-emf; dán lại vào TAKI vẫn là EMF", async () => {
    setVectorWorkerFactory(factory(() => SVG), { totalMs: 5000 });
    editor = new Editor({ extensions: [StarterKit, WordImage], content: `<p>A<img src="${src(7)}">B</p>` });
    await whenVectorsIdle();
    const ser = editor.view.someProp("clipboardSerializer")!;
    const dom = ser.serializeFragment(editor.state.doc.content, { document }) as unknown as DocumentFragment;
    const img = dom.querySelector("img")!;
    expect(img.getAttribute("src")).toBe(SVG);
    expect(img.getAttribute("data-tk-emf")).toBe(src(7));
    const div = document.createElement("div");
    div.appendChild(dom);
    editor.commands.setContent(div.innerHTML);
    expect(editor.getHTML()).toContain(`src="${src(7)}"`);
    expect(editor.getHTML()).not.toContain("svg+xml");
  });
});

describe("W3a · bản sao công thức/trường chèn mới", () => {
  it("#6 dán bản sao ô new:eq / new:f → khóa mới; in dùng LaTeX của chính ô (không theo khóa trùng)", () => {
    editor = new Editor({ extensions: [StarterKit, NoteRef], content: "<p>x</p>" });
    const schema = editor.schema;
    const mk = (key: string, src: string) => schema.nodes.noteRef.create({ key, label: src, src });
    const frag = Fragment.from(schema.nodes.paragraph.create(null, [mk("new:eq:A", "a^2"), mk("new:f:B", "PAGE"), mk("op:x:1", "")]));
    const out = stripSourceIds(frag);
    const keys: string[] = [];
    out.forEach((p) => p.forEach((n) => void keys.push(String(n.attrs.key))));
    expect(keys[0]).toMatch(/^new:eq:/);
    expect(keys[0]).not.toBe("new:eq:A");
    expect(keys[1]).toMatch(/^new:f:/);
    expect(keys[1]).not.toBe("new:f:B");
    expect(keys[2]).toBe("op:x:1");
    // Hai ô trùng khóa (bản sao cũ) với LaTeX khác nhau: mỗi ô in đúng công thức của nó.
    const html = `<p><span data-tk-opaque="new:eq:S" data-tk-src="a^2">a</span> <span data-tk-opaque="new:eq:S" data-tk-src="b &amp; c">b</span></p>`;
    const printed = equationsForPrint(html, new Map([["new:eq:S", "a^2"]]), (l) => `[${l}]`);
    expect(printed).toContain("[a^2]");
    expect(printed).toContain("[b & c]");
  });
});
