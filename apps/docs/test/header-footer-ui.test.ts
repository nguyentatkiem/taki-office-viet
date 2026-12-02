// @vitest-environment happy-dom
import { act, createElement } from "react";
import { createRoot } from "react-dom/client";
import { describe, expect, it } from "vitest";
import { emptyHeaderFooter, partToText, readHeaderFooter, type HeaderFooterModel } from "@taki/docx-engine";
import { HeaderFooterDialog } from "../src/HeaderFooter";
import { richDocx } from "../../../packages/docx-engine/test/rich-fixture";

(globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT: boolean }).IS_REACT_ACT_ENVIRONMENT = true;

async function render(el: ReturnType<typeof createElement>) {
  const div = document.createElement("div");
  document.body.appendChild(div);
  const root = createRoot(div);
  await act(async () => root.render(el));
  return { div, done: () => act(async () => root.unmount()) };
}

function setValue(el: HTMLTextAreaElement, v: string) {
  const proto = Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, "value")!;
  proto.set!.call(el, v);
  el.dispatchEvent(new Event("input", { bubbles: true }));
}

const click = (el: Element) => act(async () => void (el as HTMLElement).dispatchEvent(new MouseEvent("click", { bubbles: true })));

describe("hộp thoại đầu trang/chân trang", () => {
  it("tài liệu mới: chọn mẫu 'Trang 1/5' cho chân trang, căn giữa → mô hình có trường PAGE/NUMPAGES, phần đánh dấu đã sửa", async () => {
    let applied: HeaderFooterModel | null = null;
    const r = await render(createElement(HeaderFooterDialog, { model: emptyHeaderFooter(), readOnly: false, focus: "footer", onApply: (m: HeaderFooterModel) => (applied = m), onClose: () => undefined }));
    const footer = [...r.div.ownerDocument.querySelectorAll("fieldset")].find((f) => f.querySelector("legend")?.textContent === "Chân trang")!;
    const preset = footer.querySelector<HTMLSelectElement>('select[aria-label="Mẫu nhanh"]')!;
    await act(async () => {
      preset.value = "1";
      preset.dispatchEvent(new Event("change", { bubbles: true }));
    });
    expect(footer.querySelector("textarea")!.value).toBe("Trang {Trang}/{Tổng số trang}");
    const apply = [...r.div.ownerDocument.querySelectorAll("button")].find((b) => b.textContent === "Áp dụng")!;
    await click(apply);
    const m = applied as unknown as HeaderFooterModel;
    const f = m.sections[0].parts.find((p) => p.kind === "footer")!;
    expect(f.dirty).toBe(true);
    expect(f.paragraphs[0].align).toBe("center");
    expect(f.paragraphs[0].segments).toEqual([{ text: "Trang " }, { field: "PAGE" }, { text: "/" }, { field: "NUMPAGES" }]);
    await r.done();
  });

  it("tệp có header: hiện chữ gốc; 'Khác ở trang đầu' thêm ô Trang đầu; gõ vào đầu trang giữ định dạng run gốc", async () => {
    const model = await readHeaderFooter(await richDocx());
    let applied: HeaderFooterModel | null = null;
    const r = await render(createElement(HeaderFooterDialog, { model, readOnly: false, onApply: (m: HeaderFooterModel) => (applied = m), onClose: () => undefined }));
    const doc = r.div.ownerDocument;
    expect(doc.querySelector<HTMLSelectElement>("select")!.options.length).toBe(2); // hai section
    const header = [...doc.querySelectorAll("fieldset")].find((f) => f.querySelector("legend")?.textContent === "Đầu trang")!;
    const ta = header.querySelector("textarea")!;
    expect(ta.value).toBe("CÔNG TY TNHH VÍ DỤ");
    await act(async () => setValue(ta, "CÔNG TY CỔ PHẦN VÍ DỤ"));
    const titlePg = [...doc.querySelectorAll("label")].find((l) => l.textContent?.includes("Khác ở trang đầu"))!.querySelector("input")!;
    await click(titlePg);
    expect([...doc.querySelectorAll("h3")].map((h) => h.textContent)).toContain("Trang đầu");
    await click([...doc.querySelectorAll("button")].find((b) => b.textContent === "Áp dụng")!);
    const m = applied as unknown as HeaderFooterModel;
    expect(m.sections[0].titlePg).toBe(true);
    expect(m.dirty).toBe(true);
    const h = m.sections[0].parts.find((p) => p.kind === "header" && p.type === "default")!;
    expect(partToText(h)).toBe("CÔNG TY CỔ PHẦN VÍ DỤ");
    expect(h.paragraphs[0].baseRPr).toContain('w:val="808080"');
    await r.done();
  });

  it("Esc trong lúc gõ bộ gõ (IME) không đóng hộp thoại; Esc thường thì đóng", async () => {
    let closed = 0;
    const r = await render(createElement(HeaderFooterDialog, { model: emptyHeaderFooter(), readOnly: false, onApply: () => undefined, onClose: () => void closed++ }));
    await act(async () => void window.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", isComposing: true, bubbles: true })));
    expect(closed).toBe(0);
    await act(async () => void window.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true })));
    expect(closed).toBe(1);
    await r.done();
  });

  it("chỉ đọc: nút Áp dụng tắt, ô soạn tắt", async () => {
    const r = await render(createElement(HeaderFooterDialog, { model: emptyHeaderFooter(), readOnly: true, onApply: () => undefined, onClose: () => undefined }));
    const doc = r.div.ownerDocument;
    expect([...doc.querySelectorAll("button")].find((b) => b.textContent === "Áp dụng")!.disabled).toBe(true);
    expect([...doc.querySelectorAll("textarea")].every((t) => t.disabled)).toBe(true);
    await r.done();
  });

  it("xóa đoạn 1: đoạn còn lại giữ pPr/rPr gốc của chính nó; cỡ chữ 16 hiện đúng", async () => {
    const model: HeaderFooterModel = {
      evenAndOdd: false,
      sections: [
        {
          titlePg: false,
          landscape: false,
          parts: [
            {
              kind: "header",
              type: "default",
              editable: true,
              paragraphs: [
                { align: "center", bold: false, italic: false, segments: [{ text: "Công ty Ví Dụ" }], basePPr: '<w:pPr><w:jc w:val="center"/></w:pPr>', baseRPr: "<w:rPr/>" },
                { align: "right", bold: false, italic: true, sizePt: 16, segments: [{ text: "Số 1" }], basePPr: '<w:pPr><w:spacing w:after="0"/></w:pPr>', baseRPr: '<w:rPr><w:color w:val="1F4E9C"/></w:rPr>' },
              ],
            },
          ],
        },
      ],
    };
    let applied: HeaderFooterModel | null = null;
    const r = await render(createElement(HeaderFooterDialog, { model, readOnly: false, focus: "header", onApply: (m: HeaderFooterModel) => (applied = m), onClose: () => undefined }));
    const header = [...r.div.ownerDocument.querySelectorAll("fieldset")].find((f) => f.querySelector("legend")?.textContent === "Đầu trang")!;
    const sizes = [...header.querySelectorAll<HTMLSelectElement>("label.dx-hf-size select")];
    expect(sizes[1].value).toBe("16");
    const del = [...header.querySelectorAll("button")].find((b) => b.textContent === "Xóa đoạn")!;
    await click(del);
    await click([...r.div.ownerDocument.querySelectorAll("button")].find((b) => b.textContent === "Áp dụng")!);
    const p = (applied as unknown as HeaderFooterModel).sections[0].parts[0].paragraphs;
    expect(p).toHaveLength(1);
    expect(p[0].baseRPr).toContain("1F4E9C");
    expect(p[0].basePPr).toContain("w:spacing");
    await r.done();
  });
});

