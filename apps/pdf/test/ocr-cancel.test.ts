import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

const state: { resolveCreate?: (w: unknown) => void; terminated: number; recognizeDelay?: Promise<void> } = { terminated: 0 };
const fakeWorker = {
  terminate: vi.fn(async () => {
    state.terminated++;
  }),
  recognize: vi.fn(async () => {
    await state.recognizeDelay;
    return { data: { text: "xin chào", confidence: 90, blocks: [] } };
  }),
};
vi.mock("tesseract.js", () => ({
  createWorker: vi.fn(() => new Promise((res) => (state.resolveCreate = res))),
}));

beforeEach(() => {
  state.terminated = 0;
  state.resolveCreate = undefined;
  state.recognizeDelay = undefined;
  vi.stubGlobal("location", { href: "http://localhost/" });
  vi.stubGlobal("fetch", vi.fn(async () => new Response(new Blob(["x"]))));
  if (!URL.createObjectURL) (URL as unknown as { createObjectURL: () => string }).createObjectURL = () => "blob:x";
  if (!URL.revokeObjectURL) (URL as unknown as { revokeObjectURL: () => void }).revokeObjectURL = () => undefined;
});
afterEach(() => vi.unstubAllGlobals());

const tick = () => new Promise((r) => setTimeout(r, 0));

describe("OcrSession hủy", () => {
  it("hủy trong lúc khởi tạo: worker vừa tạo bị dừng, start() ném CANCELED", async () => {
    const { OcrSession } = await import("../src/ocr");
    const s = new OcrSession("vie");
    const p = s.start();
    for (let i = 0; i < 20 && !state.resolveCreate; i++) await tick();
    expect(state.resolveCreate).toBeDefined();
    s.cancel();
    state.resolveCreate!(fakeWorker);
    await expect(p).rejects.toMatchObject({ code: "CANCELED" });
    expect(state.terminated).toBe(1);
  });

  it("hủy giữa hai trang (trong lúc dựng ảnh): recognize ném CANCELED, không phải OCR_UNAVAILABLE", async () => {
    const { OcrSession } = await import("../src/ocr");
    const s = new OcrSession("vie");
    const p = s.start();
    for (let i = 0; i < 20 && !state.resolveCreate; i++) await tick();
    state.resolveCreate!(fakeWorker);
    await p;
    s.cancel();
    expect(state.terminated).toBe(1);
    await expect(s.recognize(0, {} as HTMLCanvasElement)).rejects.toMatchObject({ code: "CANCELED" });
  });

  it("hủy trong lúc nhận dạng: kết quả về sau bị bỏ (CANCELED)", async () => {
    const { OcrSession } = await import("../src/ocr");
    const s = new OcrSession("vie");
    const p = s.start();
    for (let i = 0; i < 20 && !state.resolveCreate; i++) await tick();
    state.resolveCreate!(fakeWorker);
    await p;
    let release!: () => void;
    state.recognizeDelay = new Promise((r) => (release = r));
    const rp = s.recognize(0, {} as HTMLCanvasElement);
    s.cancel();
    release();
    await expect(rp).rejects.toMatchObject({ code: "CANCELED" });
  });

  it("dispose() sau khi xong luôn dừng worker", async () => {
    const { OcrSession } = await import("../src/ocr");
    const s = new OcrSession("vie");
    const p = s.start();
    for (let i = 0; i < 20 && !state.resolveCreate; i++) await tick();
    state.resolveCreate!(fakeWorker);
    await p;
    s.dispose();
    expect(state.terminated).toBe(1);
  });
});
