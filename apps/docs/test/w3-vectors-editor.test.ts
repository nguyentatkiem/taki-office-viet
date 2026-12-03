// @vitest-environment happy-dom
/**
 * W3: ảnh EMF/WMF trong trình soạn — chuyển trong worker (giả lập bằng bộ xử lý thật của worker), ô "đang vẽ",
 * thay SVG khi xong KHÔNG phải giao dịch (không đánh dấu đã sửa, không vào lịch sử hoàn tác), quá hạn → ô thay thế
 * và worker bị terminate(). Trường/công thức chèn mới trong nút noteRef. Dữ liệu hư cấu.
 */
import { Editor } from "@tiptap/core";
import StarterKit from "@tiptap/starter-kit";
import { afterEach, describe, expect, it } from "vitest";
import { exportDocx, handleVectorRequest, importDocx, type VectorRequest, type VectorWorkerLike } from "@taki/docx-engine";
import JSZip from "jszip";
import { NoteRef } from "../src/extensions";
import { requestVectors, resetVectorCache, resolveVectorHtml, setVectorWorkerFactory, VECTOR_FAILED_URI, VECTOR_PENDING_URI, whenVectorsIdle, WordImage } from "../src/vectors";

/** EMF tối thiểu (một hình chữ nhật); `salt` đổi nội dung → khóa khác. */
function tinyEmf(salt = 0): Uint8Array {
  const out = new Uint8Array(88 + 24 + 20);
  const dv = new DataView(out.buffer);
  dv.setUint32(0, 1, true);
  dv.setUint32(4, 88, true);
  [0, 0, 199, 99, 0, 0, 5000, 2500].forEach((v, i) => dv.setInt32(8 + i * 4, v, true));
  dv.setUint32(40, 0x464d4520, true);
  dv.setUint32(44, 0x10000, true);
  dv.setUint32(48, out.length, true);
  dv.setUint32(88, 43, true);
  dv.setUint32(92, 24, true);
  [10, 10, 60 + salt, 40].forEach((v, i) => dv.setInt32(96 + i * 4, v, true));
  dv.setUint32(112, 14, true);
  dv.setUint32(116, 20, true);
  return out;
}
const emfSrc = (salt = 0) => `data:image/x-emf;base64,${Buffer.from(tinyEmf(salt)).toString("base64")}`;

type Ctl = { release: () => void; log: string[] };
/** Worker giả: giữ yêu cầu cho đến khi `release()` (mô phỏng chuyển lâu), rồi trả lời bằng bộ xử lý thật. */
function gatedFactory(opts: { hang?: boolean } = {}): Ctl {
  const ctl: Ctl = { log: [], release: () => undefined };
  const held: (() => void)[] = [];
  ctl.release = () => held.splice(0).forEach((f) => f());
  setVectorWorkerFactory(
    () => {
      const w: VectorWorkerLike = {
        onmessage: null,
        onerror: null,
        postMessage(m: VectorRequest) {
          ctl.log.push("post");
          if (opts.hang) return;
          held.push(() => w.onmessage?.({ data: handleVectorRequest({ ...m, deadline: Date.now() + 1000 }) }));
        },
        terminate() {
          ctl.log.push("terminate");
        },
      };
      return w;
    },
    opts.hang ? { perImageMs: 60, graceMs: 20, totalMs: 300 } : { totalMs: 5000 },
  );
  return ctl;
}

const tick = (ms = 5) => new Promise((r) => setTimeout(r, ms));
let editor: Editor | null = null;
afterEach(() => {
  editor?.destroy();
  editor = null;
  setVectorWorkerFactory(null);
  resetVectorCache();
});

function make(content: string) {
  const updates: boolean[] = [];
  editor = new Editor({ extensions: [StarterKit, WordImage, NoteRef], content, onUpdate: ({ transaction }) => updates.push(transaction.docChanged) });
  return { ed: editor, updates };
}

describe("W3 · ảnh EMF/WMF trong trình soạn (worker)", () => {
  it("mở: ô 'đang vẽ' ngay; worker xong → SVG; không giao dịch nào (không bẩn, không hoàn tác được); HTML lưu vẫn là EMF", async () => {
    const ctl = gatedFactory();
    const { ed, updates } = make(`<p>Sơ đồ: <img src="${emfSrc()}" alt="Sơ đồ"></p>`);
    const img = () => ed.view.dom.querySelector("img[data-tk-vector]")!;
    expect(img().getAttribute("src")).toBe(VECTOR_PENDING_URI);
    expect(img().getAttribute("data-tk-vector")).toBe("pending");
    // Trong lúc worker còn chạy, gõ phím vẫn được xử lý (luồng chính rảnh).
    ed.view.dispatch(ed.state.tr.insertText("Mới ", 1));
    expect(ed.getText()).toContain("Mới Sơ đồ");
    const changedBefore = updates.length;
    const undoBefore = ed.can().undo();
    await tick(10);
    expect(ctl.log).toEqual(["post"]);
    ctl.release();
    await whenVectorsIdle();
    expect(img().getAttribute("src")).toMatch(/^data:image\/svg\+xml;base64,/);
    expect(img().getAttribute("data-tk-vector")).toBe("1");
    expect(updates.length).toBe(changedBefore); // thay ảnh không phát sinh cập nhật tài liệu → không host.changed()
    expect(ed.can().undo()).toBe(undoBefore);
    ed.commands.undo();
    expect(ed.getText()).not.toContain("Mới"); // lần hoàn tác duy nhất là chữ đã gõ
    expect(ed.getHTML()).toContain("data:image/x-emf;base64,");
    expect(ed.getHTML()).not.toContain("image/svg+xml");
    expect(ctl.log).toEqual(["post", "terminate"]);
    // Bản in/xuất: thay bằng SVG.
    expect(resolveVectorHtml(ed.getHTML())).toMatch(/src="data:image\/svg\+xml;base64,/);
  });

  it("worker treo (vòng lặp bản ghi chạy mãi) → terminate() sau hạn, ảnh thành ô thay thế; ảnh trùng dùng bộ nhớ đệm", async () => {
    const ctl = gatedFactory({ hang: true });
    const { ed, updates } = make(`<p><img src="${emfSrc(1)}"> và <img src="${emfSrc(1)}"></p>`);
    await whenVectorsIdle();
    const imgs = [...ed.view.dom.querySelectorAll("img[data-tk-vector]")];
    expect(imgs.map((i) => i.getAttribute("src"))).toEqual([VECTOR_FAILED_URI, VECTOR_FAILED_URI]);
    expect(imgs.map((i) => i.getAttribute("data-tk-vector"))).toEqual(["0", "0"]);
    expect(ctl.log).toEqual(["post", "terminate"]);
    expect(updates).toEqual([]);
    expect(ed.getHTML()).toContain("data:image/x-emf;base64,");
  });

  it("ảnh dán vào sau (không có trong lô lúc mở) cũng được chuyển; đầu/chân trang dùng khóa", async () => {
    const ctl = gatedFactory();
    const { ed } = make("<p>Trống</p>");
    ed.commands.insertContent(`<img src="${emfSrc(2)}">`);
    await tick(10);
    ctl.release();
    await whenVectorsIdle();
    expect(ed.view.dom.querySelector("img[data-tk-vector]")!.getAttribute("src")).toMatch(/^data:image\/svg\+xml/);
    // Đầu/chân trang: HTML với data-tk-vkey từ importDocx({deferVectors}).
    const doc = await exportDocx(`<p>x</p>`);
    const r = await importDocx(doc, { fidelity: true, deferVectors: true });
    expect(r.vectorJobs).toEqual([]);
    requestVectors([]);
  });
});

describe("W3 · trường/công thức chèn mới trong trình soạn", () => {
  it("nút noteRef 'new:' giữ mã (data-tk-src), hiện như ô trường; lưu thành trường phức / OMML", async () => {
    const { ed } = make("<p>Ngày: </p>");
    ed.chain().setTextSelection(7).insertContent({ type: "noteRef", attrs: { key: "new:f:t1", label: "03/12/2026", src: 'DATE \\@ "dd/MM/yyyy"' } }).run();
    ed.chain().insertContent({ type: "noteRef", attrs: { key: "new:eq:t2", label: "x^2", src: "x^2" } }).run();
    const span = ed.view.dom.querySelector('[data-tk-opaque="new:f:t1"]') as HTMLElement;
    expect(span.className).toContain("dx-field");
    const html = ed.getHTML();
    expect(html).toContain('data-tk-src="DATE \\@ &quot;dd/MM/yyyy&quot;"');
    // Sao chép/dán (phân tích lại HTML) giữ mã.
    const again = make(html).ed;
    expect(again.getHTML()).toContain('data-tk-opaque="new:eq:t2"');
    expect(again.getHTML()).toContain('data-tk-src="x^2"');
    const out = await exportDocx(again.getHTML());
    const xml = (await (await JSZip.loadAsync(out)).file("word/document.xml")!.async("string")) as string;
    expect(xml).toContain('w:fldCharType="begin" w:dirty="true"');
    expect(xml).toContain("03/12/2026");
    expect(xml).toContain("<m:oMath xmlns:m=");
    expect(ed.getText()).toContain("03/12/2026");
  });
});
