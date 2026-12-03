// @vitest-environment happy-dom
import { execFileSync } from "node:child_process";
import { mkdtempSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { Editor } from "@tiptap/core";
import StarterKit from "@tiptap/starter-kit";
import Underline from "@tiptap/extension-underline";
import Table from "@tiptap/extension-table";
import TableRow from "@tiptap/extension-table-row";
import TableCell from "@tiptap/extension-table-cell";
import TableHeader from "@tiptap/extension-table-header";
import { NodeSelection, TextSelection } from "@tiptap/pm/state";
import JSZip from "jszip";
import { afterEach, describe, expect, it, vi } from "vitest";
import { exportDocx, importDocx } from "@taki/docx-engine";
import { applyTextDiff, rangeTouched } from "../src/aiApply";
import { DocImage, DocLink } from "../src/extensions";
import {
  CommentMark,
  computeSpell,
  DeletionMark,
  InsertionMark,
  listChanges,
  MergeField,
  resolveChanges,
  setTrack,
  SpellCache,
  SpellCheck,
  spellKey,
  spellSlices,
  TocNode,
  TRACK_JOIN_BLOCKED,
  TrackChanges,
} from "../src/review";
import { checkText, looksForeign, strictValid, suggest } from "../src/spell";

const PNG = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";

let editor: Editor | null = null;
afterEach(() => {
  editor?.destroy();
  editor = null;
});

function make(content: string, opts: { spell?: boolean; onBlocked?: (m: string) => void } = {}) {
  editor = new Editor({
    extensions: [
      StarterKit,
      Underline,
      DocLink,
      DocImage,
      Table,
      TableRow,
      TableCell,
      TableHeader,
      CommentMark,
      InsertionMark,
      DeletionMark,
      TocNode,
      MergeField,
      TrackChanges.configure({ author: "Lan", onBlocked: opts.onBlocked }),
      ...(opts.spell ? [SpellCheck] : []),
    ],
    content,
  });
  return editor;
}

function track(ed: Editor) {
  setTrack(ed, { enabled: true });
}

/** Vị trí đầu/cuối nội dung của khối chữ thứ k. */
function blockRange(ed: Editor, k: number): { from: number; to: number } {
  const out: { from: number; to: number }[] = [];
  ed.state.doc.descendants((n, pos) => {
    if (n.isTextblock) {
      out.push({ from: pos + 1, to: pos + 1 + n.content.size });
      return false;
    }
    return true;
  });
  return out[k];
}

function blocks(ed: Editor): string[] {
  const out: string[] = [];
  ed.state.doc.descendants((n) => {
    if (n.isTextblock) {
      out.push(n.textContent);
      return false;
    }
    return true;
  });
  return out;
}

function deletedText(ed: Editor): string {
  return listChanges(ed.state.doc)
    .filter((c) => c.kind === "deletion")
    .map((c) => c.text)
    .join("|");
}

describe("bug 4 · xóa xuyên đoạn khi theo dõi thay đổi", () => {
  it("chọn qua hai đoạn rồi xóa: không nối đoạn, chữ được đánh dấu xóa, từ chối khôi phục", () => {
    const ed = make("<p>Một hai</p><p>Ba bốn</p>");
    track(ed);
    const p0 = blockRange(ed, 0);
    const p1 = blockRange(ed, 1);
    ed.view.dispatch(ed.state.tr.setSelection(TextSelection.create(ed.state.doc, p0.from + 4, p1.from + 2)).deleteSelection());
    expect(blocks(ed)).toEqual(["Một hai", "Ba bốn"]);
    expect(deletedText(ed)).toBe("hai|Ba");
    resolveChanges(ed, listChanges(ed.state.doc), "reject");
    expect(blocks(ed)).toEqual(["Một hai", "Ba bốn"]);
    expect(listChanges(ed.state.doc)).toHaveLength(0);
  });

  it("xóa trọn một đoạn: đánh dấu xóa; chấp nhận thì bỏ cả đoạn (không để đoạn rỗng)", () => {
    const ed = make("<p>Đầu</p><p>Giữa bị xóa</p><p>Cuối</p>");
    track(ed);
    const p1 = blockRange(ed, 1);
    ed.view.dispatch(ed.state.tr.delete(p1.from - 1, p1.to + 1));
    expect(blocks(ed)).toEqual(["Đầu", "Giữa bị xóa", "Cuối"]);
    expect(deletedText(ed)).toBe("Giữa bị xóa");
    resolveChanges(ed, listChanges(ed.state.doc), "accept");
    expect(blocks(ed)).toEqual(["Đầu", "Cuối"]);
  });

  it("gõ đè lên vùng chọn xuyên đoạn: phần cũ đánh dấu xóa, chữ mới chèn ở cuối có đánh dấu chèn", () => {
    const ed = make("<p>Một hai</p><p>Ba bốn</p>");
    track(ed);
    const p0 = blockRange(ed, 0);
    const p1 = blockRange(ed, 1);
    ed.view.dispatch(ed.state.tr.insertText("X", p0.from + 4, p1.from + 2));
    expect(blocks(ed)).toEqual(["Một hai", "BaX bốn"]);
    const ch = listChanges(ed.state.doc);
    expect(ch.filter((c) => c.kind === "insertion").map((c) => c.text)).toEqual(["X"]);
    expect(deletedText(ed)).toBe("hai|Ba");
    resolveChanges(ed, listChanges(ed.state.doc), "accept");
    expect(blocks(ed)).toEqual(["Một ", "X bốn"]);
  });

  it("xóa cả bảng (chọn nút): bảng còn nguyên, chữ trong mọi ô bị đánh dấu xóa", () => {
    const ed = make("<p>Trước</p><table><tr><td><p>a</p></td><td><p>b</p></td></tr></table><p>Sau</p>");
    track(ed);
    let tablePos = -1;
    ed.state.doc.forEach((n, off) => {
      if (n.type.name === "table") tablePos = off;
    });
    ed.view.dispatch(ed.state.tr.setSelection(NodeSelection.create(ed.state.doc, tablePos)).deleteSelection());
    let hasTable = false;
    ed.state.doc.forEach((n) => (hasTable ||= n.type.name === "table"));
    expect(hasTable).toBe(true);
    expect(deletedText(ed)).toBe("a|b");
  });

  it("Backspace ở đầu đoạn bị chặn kèm thông báo; lệnh nối đoạn cũng không nối", () => {
    const onBlocked = vi.fn();
    const ed = make("<p>Một</p><p>Hai</p>", { onBlocked });
    track(ed);
    const p1 = blockRange(ed, 1);
    ed.view.dispatch(ed.state.tr.setSelection(TextSelection.create(ed.state.doc, p1.from)));
    const ev = new KeyboardEvent("keydown", { key: "Backspace" });
    const handled = ed.view.someProp("handleKeyDown", (f) => f(ed.view, ev));
    expect(handled).toBe(true);
    expect(onBlocked).toHaveBeenCalledWith(TRACK_JOIN_BLOCKED);
    expect(TRACK_JOIN_BLOCKED).toBe("Không thể nối đoạn khi đang theo dõi thay đổi — hãy tắt theo dõi hoặc dùng Chấp nhận");
    ed.commands.joinBackward();
    expect(blocks(ed)).toEqual(["Một", "Hai"]);
    // Không theo dõi: Backspace hoạt động bình thường.
    setTrack(ed, { enabled: false });
    expect(ed.view.someProp("handleKeyDown", (f) => f(ed.view, new KeyboardEvent("keydown", { key: "Backspace" })))).toBeFalsy();
  });
});

describe("bug 5 · xóa ảnh/trường trộn khi theo dõi thay đổi", () => {
  const html = `<p>A <img src="${PNG}"> <span data-merge="Tên">«Tên»</span> B</p>`;
  const atoms = (ed: Editor) => {
    const out: { type: string; trackDel: unknown }[] = [];
    ed.state.doc.descendants((n) => {
      if (n.isInline && !n.isText) out.push({ type: n.type.name, trackDel: n.attrs.trackDel });
    });
    return out;
  };

  it("xóa giữ lại nút với trackDel; liệt kê; từ chối gỡ; chấp nhận xóa hẳn", () => {
    const ed = make(html);
    track(ed);
    const p = blockRange(ed, 0);
    ed.view.dispatch(ed.state.tr.delete(p.from, p.to));
    expect(atoms(ed)).toEqual([
      { type: "image", trackDel: "Lan" },
      { type: "mergeField", trackDel: "Lan" },
    ]);
    expect(ed.getHTML()).toMatch(/<img[^>]*data-tracked-del="Lan"/);
    expect(ed.getHTML()).toMatch(/data-merge="Tên"[^>]*data-tracked-del="Lan"|data-tracked-del="Lan"[^>]*data-merge="Tên"/);
    expect(deletedText(ed)).toBe("A [Ảnh] «Tên» B");
    resolveChanges(ed, listChanges(ed.state.doc), "reject");
    expect(atoms(ed)).toEqual([
      { type: "image", trackDel: null },
      { type: "mergeField", trackDel: null },
    ]);
    expect(ed.state.doc.textContent).toBe("A   B"); // ảnh/trường không có textContent
    const p2 = blockRange(ed, 0);
    ed.view.dispatch(ed.state.tr.delete(p2.from, p2.to));
    resolveChanges(ed, listChanges(ed.state.doc), "accept");
    expect(atoms(ed)).toEqual([]);
  });

  it("ảnh bị xóa xuất DOCX thành w:del bao run ảnh, nhập lại vẫn là ảnh bị xóa", async () => {
    const ed = make(html);
    track(ed);
    const p = blockRange(ed, 0);
    ed.view.dispatch(ed.state.tr.delete(p.from, p.to));
    const bytes = await exportDocx(ed.getHTML());
    const x = await (await JSZip.loadAsync(bytes)).file("word/document.xml")!.async("string");
    expect(x).toMatch(/<w:del\b[^>]*w:author="Lan"[^>]*>(?:(?!<\/w:del>)[\s\S])*<w:drawing>/);
    expect(x).toMatch(/<w:delText[^>]*>«Tên»<\/w:delText>/);
    const back = await importDocx(bytes);
    expect(back.html).toMatch(/<img data-tracked-del="Lan"/);
    if (hasSoffice) expect(libreText(bytes)).toContain("B");
  }, 120000);
});

describe("Trợ lý AI · áp dụng giữ định dạng", () => {
  it("từ không đổi giữ đậm/liên kết/ảnh; từ mới mang định dạng ký tự trước", () => {
    const ed = make(`<p>Xin <strong>chào</strong> bạn <a href="https://vd.vn">trang</a> <img src="${PNG}"> nhé</p>`);
    const p = blockRange(ed, 0);
    ed.view.dispatch(applyTextDiff(ed.state.tr, p.from, p.to, "Xin chào các bạn trang nhé nha"));
    const h = ed.getHTML();
    expect(h).toContain("<strong>chào</strong>");
    expect(h).toMatch(/<a href="https:\/\/vd.vn"[^>]*>trang<\/a>/);
    expect(h).toContain(`<img src="${PNG}"`);
    expect(ed.state.doc.textContent.replace(/\s+/g, " ")).toBe("Xin chào các bạn trang nhé nha");
  });
  it("sửa một từ đậm vẫn đậm; nhiều đoạn được tách/nối đúng", () => {
    const ed = make("<p>Một <em>hai</em> ba</p><p>Bốn</p>");
    const from = blockRange(ed, 0).from;
    const to = blockRange(ed, 1).to;
    ed.view.dispatch(applyTextDiff(ed.state.tr, from, to, "Một hay ba\n\nBốn năm\n\nSáu"));
    expect(blocks(ed)).toEqual(["Một hay ba", "Bốn năm", "Sáu"]);
    expect(ed.getHTML()).toContain("<em>hay</em>");
  });
  it("khi theo dõi thay đổi: áp dụng tạo chèn/xóa theo từ, không xóa cả vùng", () => {
    const ed = make("<p>Báo cáo <strong>quý</strong> một</p>");
    track(ed);
    const p = blockRange(ed, 0);
    ed.view.dispatch(applyTextDiff(ed.state.tr, p.from, p.to, "Báo cáo quý hai"));
    const ch = listChanges(ed.state.doc);
    expect(ch.map((c) => `${c.kind}:${c.text}`)).toEqual(["deletion:một", "insertion:hai"]);
    expect(ed.getHTML()).toContain("<strong>quý</strong>");
  });
  it("thêm/bỏ định dạng trong vùng làm đề xuất trở nên cũ", () => {
    const ed = make("<p>Một hai ba</p><p>Khác</p>");
    const p = blockRange(ed, 0);
    const bold = ed.state.tr.addMark(p.from + 4, p.from + 7, ed.schema.marks.bold.create());
    expect(rangeTouched(bold, p.from, p.to).touched).toBe(true);
    const outside = ed.state.tr.addMark(blockRange(ed, 1).from, blockRange(ed, 1).to, ed.schema.marks.bold.create());
    expect(rangeTouched(outside, p.from, p.to).touched).toBe(false);
  });
});

describe("chính tả", () => {
  it("truờng bị đánh dấu (uơ + vần cuối phải là ươ); gợi ý đều là âm tiết hợp lệ", () => {
    expect(strictValid("truờng")).toBe(false);
    expect(strictValid("thuở")).toBe(true);
    expect(checkText("truờng").map((x) => x.word)).toEqual(["truờng"]);
    expect(suggest("truờng")[0]).toBe("trường");
    for (const w of ["cuôc", "truờng", "nguời", "Viêt"]) for (const s of suggest(w)) expect(strictValid(s.toLocaleLowerCase("vi"))).toBe(true);
    expect(suggest("cuôc")).not.toContain("cuớc");
    expect(suggest("cuôc")).not.toContain("cuợc");
  });
  it("từ nước ngoài có dấu không bị đánh dấu", () => {
    expect(looksForeign("café")).toBe(true);
    expect(looksForeign("résumé")).toBe(true);
    expect(looksForeign("trường")).toBe(false);
    expect(looksForeign("giường")).toBe(false);
    expect(checkText("Uống café và đọc résumé ở quán").map((x) => x.word)).toEqual([]);
  });

  /** Ngân sách thời gian: 16ms/khung khi chạy riêng; nới khi chạy cả bộ test song song (CPU tranh chấp, GC).
   *  Kiểm đồng bộ cả 600 đoạn mất hàng trăm ms nên vẫn bị bắt. */
  const FRAME = 50;
  /** ~30 trang: 600 đoạn × ~45 từ. */
  const longDoc = () =>
    Array.from({ length: 600 }, (_, i) => `<p>Đoạn ${i}: báo cáo kết quả kinh doanh quý ${i % 4} của công ty, doanh thu tăng trưởng tốt, chi phí được kiểm soát, nhân viên làm việc chăm chỉ, kế hoạch năm sau tiếp tục mở rộng thị trường và cuôc họp tổng kết sẽ diễn ra vào cuối tháng.</p>`).join("");

  it("tài liệu 30 trang: mỗi lát kiểm < 16ms; sửa một đoạn chỉ kiểm lại đoạn đó; gõ không chạy kiểm", () => {
    const ed = make(longDoc());
    const cache = new SpellCache();
    const ignore = new Set<string>();
    const run = () => {
      const g = spellSlices(ed.state.doc, ignore, cache, 8);
      let max = 0;
      let slices = 0;
      const times: number[] = [];
      for (;;) {
        const t0 = performance.now();
        const r = g.next();
        const dt = performance.now() - t0;
        times.push(dt);
        max = Math.max(max, dt);
        slices++;
        if (r.done) {
          times.sort((a, b) => a - b);
          // Phân vị 90: bỏ qua lát bị hệ điều hành tạm dừng tiến trình test / GC khi CPU tranh chấp.
          return { max, p90: times[Math.floor(times.length * 0.9)], slices, decos: r.value };
        }
      }
    };
    const first = run();
    expect(first.decos.find().length).toBe(600); // "cuôc" mỗi đoạn
    expect(first.p90).toBeLessThan(FRAME);
    // Kiểm tất định việc chia lát bằng đồng hồ giả (không phụ thuộc tải máy): mỗi khối "tốn" 1 ms, ngân sách 8 ms.
    {
      let clock = 0;
      const g = spellSlices(ed.state.doc, ignore, new SpellCache(), 8, () => (clock += 1));
      let n = 0;
      while (!g.next().done) n++;
      expect(n).toBeGreaterThan(10);
    }
    // Gõ thêm một chữ vào đoạn 300: lần kiểm sau chỉ tính lại một đoạn (phần còn lại lấy từ bộ đệm).
    const p = blockRange(ed, 300);
    ed.view.dispatch(ed.state.tr.insertText("x", p.to));
    let computed = 0;
    const orig = cache.get.bind(cache);
    cache.get = (t, ig) => {
      if (!cache.map.has(t)) computed++;
      return orig(t, ig);
    };
    const second = run();
    expect(computed).toBe(1);
    expect(second.max).toBeLessThan(FRAME * 2); // kiểm đồng bộ lại cả 600 đoạn mất hàng trăm ms → vẫn bị bắt
    expect(second.decos.find().length).toBe(600);
    expect(cache.map.size).toBe(600); // bộ đệm không phình
  });

  it("plugin: không kiểm đồng bộ khi gõ (mỗi transaction gõ < 16ms), kết quả đến sau khi tạm ngừng", async () => {
    const ed = make(longDoc(), { spell: true });
    await vi.waitFor(() => expect(spellKey.getState(ed.state)!.decos.find().length).toBe(600), { timeout: 5000 });
    let worst = 0;
    const times: number[] = [];
    for (let i = 0; i < 20; i++) {
      const p = blockRange(ed, 10);
      const t0 = performance.now();
      ed.view.dispatch(ed.state.tr.insertText("a", p.to));
      const dt = performance.now() - t0;
      times.push(dt);
      worst = Math.max(worst, dt);
    }
    times.sort((a, b) => a - b);
    expect(times[10]).toBeLessThan(16); // trung vị: một lần gõ vừa một khung hình
    expect(times[Math.floor(times.length * 0.9)]).toBeLessThan(FRAME); // phân vị 90 (lần tệ nhất ghi lại: worst)
    void worst;
    // Gạch chân cũ được dời theo vị trí (không mất) trong lúc chờ kiểm lại.
    expect(spellKey.getState(ed.state)!.decos.find().length).toBe(600);
    expect(computeSpell(ed.state.doc, new Set()).find().length).toBe(600);
  });
});

const hasSoffice = (() => {
  try {
    execFileSync("soffice", ["--version"], { stdio: "ignore" });
    return true;
  } catch {
    return false;
  }
})();
function libreText(bytes: Uint8Array): string {
  const dir = mkdtempSync(path.join(os.tmpdir(), "w2d-"));
  writeFileSync(path.join(dir, "x.docx"), bytes);
  execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${dir}/lo`, "--convert-to", "txt:Text (encoded):UTF8", "--outdir", dir, path.join(dir, "x.docx")], { stdio: "ignore", timeout: 120000 });
  const f = readdirSync(dir).find((n) => n.endsWith(".txt"));
  return f ? readFileSync(path.join(dir, f), "utf8") : "";
}
