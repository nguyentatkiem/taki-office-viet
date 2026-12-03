import { describe, expect, it } from "vitest";
import { makeClipboardPasteHandler, readClipboardForPaste, readWebCustomData, TAKI_CLIP_MIME, type ClipboardLike } from "../src/main/clipboard-read";
import { CLIPBOARD_CAPS, ClipboardPasteSchema, ClipboardReadArgsSchema } from "../src/shared/schemas";
import { IPC } from "../src/shared/api";

/** Gói "web custom data" như Chromium ghi (base::Pickle: uint32 payload, uint32 số mục, chuỗi UTF-16 đệm 4 byte). */
function pickle(entries: [string, string][], opts: { count?: number; payloadDelta?: number; lenOverride?: number } = {}): Uint8Array {
  const parts: number[] = [];
  const u32 = (n: number) => parts.push(n & 255, (n >>> 8) & 255, (n >>> 16) & 255, (n >>> 24) & 255);
  const s16 = (s: string, len = s.length) => {
    u32(len);
    for (let i = 0; i < s.length; i++) parts.push(s.charCodeAt(i) & 255, s.charCodeAt(i) >>> 8);
    while (parts.length % 4) parts.push(0);
  };
  u32(opts.count ?? entries.length);
  entries.forEach(([k, v], i) => {
    s16(k);
    s16(v, i === entries.length - 1 && opts.lenOverride !== undefined ? opts.lenOverride : v.length);
  });
  const body = Uint8Array.from(parts);
  const out = new Uint8Array(body.length + 4);
  new DataView(out.buffer).setUint32(0, body.length + (opts.payloadDelta ?? 0), true);
  out.set(body, 4);
  return out;
}

const PNG = Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 1, 2, 3, 4]);
function fakeClipboard(o: { formats?: string[]; buffers?: Record<string, Uint8Array>; html?: string; text?: string; image?: Uint8Array | null; size?: { width: number; height: number } }): ClipboardLike & { reads: string[] } {
  const reads: string[] = [];
  return {
    reads,
    availableFormats: () => o.formats ?? [],
    readBuffer: (f) => {
      reads.push("buffer:" + f);
      return o.buffers?.[f] ?? new Uint8Array(0);
    },
    readHTML: () => {
      reads.push("html");
      return o.html ?? "";
    },
    readText: () => {
      reads.push("text");
      return o.text ?? "";
    },
    readImage: () => {
      reads.push("image");
      return {
        isEmpty: () => !o.image?.length,
        getSize: () => {
          reads.push("size");
          return o.size ?? { width: 32, height: 32 };
        },
        toPNG: () => {
          reads.push("encode");
          return o.image ?? new Uint8Array(0);
        },
      };
    },
  };
}
const JSON_CLIP = JSON.stringify({ v: 1, app: "taki-slides", origin: "w1", copyId: "c1", kind: "shapes", size: { cx: 1, cy: 1 }, shapes: [] });

describe("clipboard.readForPaste — đọc gói web custom data của Chromium", () => {
  it("lấy đúng mục theo MIME, chữ tiếng Việt (UTF-16) nguyên vẹn", () => {
    const p = pickle([["text/x-khac", "bỏ qua"], [TAKI_CLIP_MIME, '{"chữ":"Ổn định ạ"}']]);
    expect(readWebCustomData(p, TAKI_CLIP_MIME, 1000)).toBe('{"chữ":"Ổn định ạ"}');
    expect(readWebCustomData(p, "khong-co", 1000)).toBeNull();
  });
  it("gói hỏng/giả mạo: độ dài vượt phần còn lại, số mục quá lớn, payload sai, quá ngắn → null (không ném)", () => {
    expect(readWebCustomData(new Uint8Array(3), TAKI_CLIP_MIME, 10)).toBeNull();
    expect(readWebCustomData(pickle([[TAKI_CLIP_MIME, "abc"]], { payloadDelta: 1000 }), TAKI_CLIP_MIME, 10)).toBeNull();
    expect(readWebCustomData(pickle([[TAKI_CLIP_MIME, "abc"]], { count: 1_000_000 }), TAKI_CLIP_MIME, 10)).toBeNull();
    expect(readWebCustomData(pickle([[TAKI_CLIP_MIME, "abc"]], { lenOverride: 0x7fffffff }), TAKI_CLIP_MIME, 10)).toBeNull();
    expect(readWebCustomData(pickle([[TAKI_CLIP_MIME, "abc"]], { lenOverride: -5 }), TAKI_CLIP_MIME, 10)).toBeNull();
    expect(readWebCustomData(pickle([[TAKI_CLIP_MIME, "abc"]], { count: 2 }), TAKI_CLIP_MIME, 10)).toBe("abc");
  });
  it("giá trị dài hơn giới hạn → tooLarge (không giải mã)", () => {
    expect(readWebCustomData(pickle([[TAKI_CLIP_MIME, "x".repeat(50)]]), TAKI_CLIP_MIME, 49)).toBe("tooLarge");
  });
});

describe("clipboard.readForPaste — định dạng và giới hạn", () => {
  it("Linux: MIME riêng đọc thẳng rỗng → đọc gói chromium/x-web-custom-data; có dữ liệu Taki thì chỉ đọc thêm văn bản", () => {
    const cb = fakeClipboard({ formats: ["text/html", "text/plain", TAKI_CLIP_MIME], buffers: { "chromium/x-web-custom-data": pickle([[TAKI_CLIP_MIME, JSON_CLIP]]) }, html: "<b>x</b>", text: "x", image: PNG });
    const r = readClipboardForPaste(cb, "linux");
    expect(r).toEqual({ taki: JSON_CLIP, text: "x" });
    expect(cb.reads).toEqual(["buffer:" + TAKI_CLIP_MIME, "buffer:chromium/x-web-custom-data", "text"]);
  });
  it("nền tảng giữ MIME thô (UTF-8) → dùng luôn", () => {
    const cb = fakeClipboard({ formats: [TAKI_CLIP_MIME], buffers: { [TAKI_CLIP_MIME]: new TextEncoder().encode(JSON_CLIP) } });
    expect(readClipboardForPaste(cb, "win32").taki).toBe(JSON_CLIP);
  });
  it("Windows/macOS: tên gói custom data theo nền tảng", () => {
    for (const [plat, fmt] of [["win32", "Chromium Web Custom MIME Data Format"], ["darwin", "org.chromium.web-custom-data"]]) {
      const cb = fakeClipboard({ formats: [fmt], buffers: { [fmt]: pickle([[TAKI_CLIP_MIME, JSON_CLIP]]) } });
      expect(readClipboardForPaste(cb, plat).taki).toBe(JSON_CLIP);
    }
  });
  it("không có dữ liệu Taki: ảnh PNG (bản sao) + văn bản, bỏ qua HTML", () => {
    const cb = fakeClipboard({ formats: ["text/html"], image: PNG, html: "<img>", text: "t" });
    const r = readClipboardForPaste(cb, "linux");
    expect([...(r.image ?? [])]).toEqual([...PNG]);
    expect(r.html).toBeUndefined();
    expect(r.text).toBe("t");
    expect(cb.reads).not.toContain("html");
  });
  it("review #2: Dán khi đang sửa chữ — văn bản luôn đi kèm Taki/ảnh, trong ngân sách còn lại", () => {
    const taki = readClipboardForPaste(fakeClipboard({ formats: [TAKI_CLIP_MIME, "text/plain", "text/html"], buffers: { [TAKI_CLIP_MIME]: new TextEncoder().encode(JSON_CLIP) }, html: "<b>x</b>", text: "Chữ thường" }), "linux");
    expect(taki).toEqual({ taki: JSON_CLIP, text: "Chữ thường" });
    const img = readClipboardForPaste(fakeClipboard({ formats: ["text/plain"], image: PNG, text: "A1\tB1" }), "linux");
    expect(img.text).toBe("A1\tB1");
    expect(img.image?.byteLength).toBe(PNG.byteLength);
    // Ngân sách: Taki gần đầy 16 MB → văn bản vượt phần còn lại bị báo tooLarge, kết quả vẫn qua lược đồ.
    const big = "x".repeat(CLIPBOARD_CAPS.total - 10);
    const r = readClipboardForPaste(fakeClipboard({ formats: [TAKI_CLIP_MIME], buffers: { [TAKI_CLIP_MIME]: new TextEncoder().encode(big) }, text: "0123456789A" }), "linux");
    expect(r.taki?.length).toBe(big.length);
    expect(r.text).toBeUndefined();
    expect(r.tooLarge).toEqual(["text"]);
    expect(ClipboardPasteSchema.safeParse(r).success).toBe(true);
  });
  it("review #1: có image/png sẵn → dùng byte PNG đó, không mã hóa lại", () => {
    const cb = fakeClipboard({ formats: ["image/png"], buffers: { "image/png": PNG }, image: Uint8Array.from([9, 9]) });
    const r = readClipboardForPaste(cb, "linux");
    expect([...(r.image ?? [])]).toEqual([...PNG]);
    expect(cb.reads).not.toContain("encode");
    expect(cb.reads).not.toContain("image");
    // image/png quá 10 MB → tooLarge, cũng không mã hóa.
    const big = fakeClipboard({ formats: ["image/png"], buffers: { "image/png": new Uint8Array(CLIPBOARD_CAPS.image + 1) }, text: "t" });
    expect(readClipboardForPaste(big, "linux")).toEqual({ text: "t", tooLarge: ["image"] });
    expect(big.reads).not.toContain("encode");
  });
  it("review #1: ảnh thô khổng lồ bị từ chối theo getSize() TRƯỚC khi toPNG()", () => {
    for (const size of [{ width: 30000, height: 30000 }, { width: 16385, height: 1 }, { width: 5000, height: 4000 }]) {
      const cb = fakeClipboard({ formats: ["text/plain"], image: new Uint8Array(11 * 1024 * 1024), size, text: "t" });
      const r = readClipboardForPaste(cb, "linux");
      expect(r.image).toBeUndefined();
      expect(r.tooLarge).toEqual(["image"]);
      expect(cb.reads).toContain("size");
      expect(cb.reads).not.toContain("encode");
    }
    // Trong giới hạn (4096×4096×4 = 64 MB) → được mã hóa.
    const ok = fakeClipboard({ formats: [], image: PNG, size: { width: 4096, height: 4096 } });
    expect(readClipboardForPaste(ok, "linux").image?.byteLength).toBe(PNG.byteLength);
    expect(ok.reads).toContain("encode");
  });
  it("không ảnh: HTML + văn bản", () => {
    const r = readClipboardForPaste(fakeClipboard({ formats: ["text/html", "text/plain"], html: "<p>Xin chào</p>", text: "Xin chào" }), "linux");
    expect(r).toEqual({ html: "<p>Xin chào</p>", text: "Xin chào" });
  });
  it("HTML chỉ đọc khi bảng tạm có text/html", () => {
    const cb = fakeClipboard({ formats: ["text/plain"], html: "<p>cũ</p>", text: "mới" });
    expect(readClipboardForPaste(cb, "linux")).toEqual({ text: "mới" });
    expect(cb.reads).not.toContain("html");
  });
  it("ảnh > 10 MB bị bỏ (tooLarge) và rơi xuống HTML/văn bản", () => {
    const big = new Uint8Array(CLIPBOARD_CAPS.image + 1);
    const r = readClipboardForPaste(fakeClipboard({ formats: ["text/plain"], image: big, text: "chữ" }), "linux");
    expect(r.image).toBeUndefined();
    expect(r.tooLarge).toEqual(["image"]);
    expect(r.text).toBe("chữ");
  });
  it("HTML > 12 MB bị bỏ; văn bản vẫn trong ngân sách 16 MB", () => {
    const r = readClipboardForPaste(fakeClipboard({ formats: ["text/html"], html: "<".repeat(CLIPBOARD_CAPS.html + 1), text: "t" }), "linux");
    expect(r.html).toBeUndefined();
    expect(r.tooLarge).toEqual(["html"]);
    expect(r.text).toBe("t");
  });
  it("tổng HTML + văn bản không vượt 16 MB", () => {
    const html = "h".repeat(CLIPBOARD_CAPS.html);
    const text = "t".repeat(CLIPBOARD_CAPS.total - CLIPBOARD_CAPS.html + 1);
    const r = readClipboardForPaste(fakeClipboard({ formats: ["text/html"], html, text }), "linux");
    expect(r.html?.length).toBe(CLIPBOARD_CAPS.html);
    expect(r.text).toBeUndefined();
    expect(r.tooLarge).toEqual(["text"]);
    expect(ClipboardPasteSchema.safeParse(r).success).toBe(true);
  });
  it("dữ liệu Taki > 16 MB ký tự → tooLarge, không trả JSON; gói quá lớn bị từ chối trước khi giải mã", () => {
    const huge = new Uint8Array(CLIPBOARD_CAPS.taki * 2 + 64 * 1024 + 1);
    const r = readClipboardForPaste(fakeClipboard({ formats: [TAKI_CLIP_MIME], buffers: { "chromium/x-web-custom-data": huge }, text: "dự phòng" }), "linux");
    expect(r.taki).toBeUndefined();
    expect(r.tooLarge).toContain("taki");
    expect(r.text).toBe("dự phòng");
  });
  it("lược đồ kết quả: chặt (trường lạ bị từ chối), giới hạn từng phần và tổng", () => {
    expect(ClipboardPasteSchema.safeParse({ text: "a" }).success).toBe(true);
    expect(ClipboardPasteSchema.safeParse({ text: "a", files: ["/etc/passwd"] }).success).toBe(false);
    expect(ClipboardPasteSchema.safeParse({ image: new Uint8Array(CLIPBOARD_CAPS.image + 1) }).success).toBe(false);
    expect(ClipboardPasteSchema.safeParse({ html: "x".repeat(CLIPBOARD_CAPS.html + 1) }).success).toBe(false);
    expect(ClipboardPasteSchema.safeParse({ html: "x".repeat(CLIPBOARD_CAPS.html), text: "y".repeat(CLIPBOARD_CAPS.total - CLIPBOARD_CAPS.html + 1) }).success).toBe(false);
    expect(ClipboardPasteSchema.safeParse({ tooLarge: ["files"] }).success).toBe(false);
  });
  it("lược đồ tham số: kênh không nhận đối số", () => {
    expect(ClipboardReadArgsSchema.safeParse([]).success).toBe(true);
    expect(ClipboardReadArgsSchema.safeParse(["text/uri-list"]).success).toBe(false);
  });
});

describe("clipboard.readForPaste — kiểm người gọi", () => {
  const mainFrame = { id: "main" };
  const wc = { mainFrame };
  const win = { webContents: wc };
  const other = { webContents: { mainFrame: {} } };
  const cb = () => fakeClipboard({ formats: ["text/plain"], text: "bí mật" });
  const mk = (focused: unknown, c = cb()) => ({ c, h: makeClipboardPasteHandler({ appWindow: () => win, focusedWindow: () => focused as typeof win, clipboard: c, platform: "linux" }) });

  it("khung chính của cửa sổ ứng dụng đang có tiêu điểm → được đọc", () => {
    expect(mk(win).h({ sender: wc, senderFrame: mainFrame })).toEqual({ text: "bí mật" });
  });
  it("cửa sổ không có tiêu điểm (nền) → từ chối, không chạm bảng tạm", () => {
    for (const focused of [null, other]) {
      const { c, h } = mk(focused);
      expect(() => h({ sender: wc, senderFrame: mainFrame })).toThrow(/PERMISSION_DENIED/);
      expect(c.reads).toEqual([]);
    }
  });
  it("khung con / webContents khác / khung đã hủy → từ chối", () => {
    const { c, h } = mk(win);
    expect(() => h({ sender: wc, senderFrame: { id: "iframe" } })).toThrow(/sender/);
    expect(() => h({ sender: other.webContents, senderFrame: other.webContents.mainFrame })).toThrow(/sender/);
    expect(() => h({ sender: wc, senderFrame: null })).toThrow(/sender/);
    expect(c.reads).toEqual([]);
  });
  it("chưa có cửa sổ ứng dụng → từ chối", () => {
    const h = makeClipboardPasteHandler({ appWindow: () => null, focusedWindow: () => null, clipboard: cb(), platform: "linux" });
    expect(() => h({ sender: wc, senderFrame: mainFrame })).toThrow(/PERMISSION_DENIED/);
  });
  it("có đối số lạ → từ chối", () => {
    const { c, h } = mk(win);
    expect(() => h({ sender: wc, senderFrame: mainFrame }, "text/uri-list")).toThrow(/args/);
    expect(c.reads).toEqual([]);
  });
  it("gắn với thao tác thật gần đây: quá 2 giây sau lần nhấn phím/chuột cuối (hoặc chưa từng) → từ chối, không chạm bảng tạm", () => {
    let now = 100_000;
    let last = 0;
    const c = cb();
    const h = makeClipboardPasteHandler({ appWindow: () => win, focusedWindow: () => win, clipboard: c, platform: "linux", lastInputAt: () => last, now: () => now });
    expect(() => h({ sender: wc, senderFrame: mainFrame })).toThrow(/gesture/);
    last = now - 2500;
    expect(() => h({ sender: wc, senderFrame: mainFrame })).toThrow(/gesture/);
    expect(c.reads).toEqual([]);
    last = now - 300;
    expect(h({ sender: wc, senderFrame: mainFrame })).toEqual({ text: "bí mật" });
    // Đồng hồ lùi (thời điểm nhập ở tương lai) cũng bị từ chối.
    now = last - 10;
    expect(() => h({ sender: wc, senderFrame: mainFrame })).toThrow(/gesture/);
  });
  it("Main theo dõi thao tác qua before-input-event + input-event và truyền lastInputAt", async () => {
    const src = (await import("node:fs")).readFileSync(new URL("../src/main/index.ts", import.meta.url), "utf8");
    expect(src).toMatch(/on\("before-input-event"/);
    expect(src).toMatch(/on\("input-event"/);
    expect(src).toMatch(/makeClipboardPasteHandler\(\{.*lastInputAt: \(\) => lastUserInputAt/);
  });
  it("kênh được khai báo trong IPC chung", () => {
    expect(IPC.clipboardReadForPaste).toBe("taki:clipboard-read-paste");
  });
});
