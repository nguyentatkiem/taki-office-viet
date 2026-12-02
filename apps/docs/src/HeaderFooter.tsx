import { useMemo, useRef, useState } from "react";
import { Banner, Button, Modal } from "@taki/ui";
import { FIELD_TOKENS, paragraphFromText, paragraphText, partHtml, type HeaderFooterModel, type HFAlign, type HFKind, type HFParagraph, type HFPart, type HFType } from "@taki/docx-engine";

/** Nhãn tiếng Việt. */
export const HF_TEXT = {
  title: "Đầu trang và chân trang",
  header: "Đầu trang",
  footer: "Chân trang",
  types: { default: "Mọi trang", first: "Trang đầu", even: "Trang chẵn" } as Record<HFType, string>,
  typesOdd: { default: "Trang lẻ", first: "Trang đầu", even: "Trang chẵn" } as Record<HFType, string>,
  titlePg: "Khác ở trang đầu",
  evenOdd: "Khác trang chẵn và trang lẻ",
  page: "Chèn số trang",
  total: "Chèn tổng số trang",
  presets: "Mẫu nhanh",
  readonly: {
    image: "Phần này có ảnh — được giữ nguyên khi lưu, chưa sửa được trong ứng dụng.",
    table: "Phần này có bảng — được giữ nguyên khi lưu, chưa sửa được trong ứng dụng.",
    shape: "Phần này có hình/hộp văn bản — được giữ nguyên khi lưu, chưa sửa được trong ứng dụng.",
    field: "Phần này có trường khác số trang (ngày, tên tệp…) — được giữ nguyên khi lưu, chưa sửa được trong ứng dụng.",
    link: "Phần này có liên kết — được giữ nguyên khi lưu, chưa sửa được trong ứng dụng.",
    mixed: "Một đoạn trong phần này có nhiều kiểu chữ khác nhau — được giữ nguyên khi lưu để không mất định dạng; hãy sửa bằng Word.",
    other: "Phần này có nội dung chưa hỗ trợ — được giữ nguyên khi lưu.",
  },
  section: (i: number, landscape: boolean) => `Section ${i + 1} (${landscape ? "khổ ngang" : "khổ dọc"})`,
  inherit: "Section này đang dùng đầu/chân trang của section trước. Nhập nội dung để đặt riêng cho section này.",
  hint: `Mỗi ô là một đoạn; xuống dòng trong ô là ngắt dòng. ${FIELD_TOKENS.PAGE} là số trang, ${FIELD_TOKENS.NUMPAGES} là tổng số trang. Nhấn Esc để đóng.`,
};

const PRESETS: { label: string; text: string; align: HFAlign }[] = [
  { label: "Trang 1", text: `Trang ${FIELD_TOKENS.PAGE}`, align: "center" },
  { label: "Trang 1/5", text: `Trang ${FIELD_TOKENS.PAGE}/${FIELD_TOKENS.NUMPAGES}`, align: "center" },
  { label: "1", text: FIELD_TOKENS.PAGE, align: "right" },
  { label: "Trang 1 trên 5", text: `Trang ${FIELD_TOKENS.PAGE} trên ${FIELD_TOKENS.NUMPAGES}`, align: "center" },
];

function clone(m: HeaderFooterModel): HeaderFooterModel {
  return JSON.parse(JSON.stringify(m)) as HeaderFooterModel;
}

interface PartFmt {
  align: HFAlign;
  bold: boolean;
  italic: boolean;
  sizePt?: number;
}

/** Ô soạn một phần (đầu hoặc chân trang của một loại trang): mỗi đoạn có định dạng riêng. */
function PartEditor({ label, part, onChange, disabled }: { label: string; part: HFPart | undefined; onChange: (paragraphs: HFParagraph[]) => void; disabled: boolean }) {
  const originals = part?.paragraphs ?? [];
  // Mỗi ô giữ đoạn gốc của riêng nó (pPr/rPr gốc): xóa/thêm ô không làm định dạng gốc trượt sang ô khác.
  type Row = { text: string; fmt: PartFmt; orig?: HFParagraph };
  const [rows, setRows] = useState<Row[]>(() =>
    originals.length ? originals.map((p) => ({ text: paragraphText(p), fmt: { align: p.align, bold: p.bold, italic: p.italic, sizePt: p.sizePt }, orig: p })) : [{ text: "", fmt: { align: "center", bold: false, italic: false } }],
  );
  const [active, setActive] = useState(0);
  const refs = useRef<(HTMLTextAreaElement | null)[]>([]);
  const commit = (next: Row[]) => {
    setRows(next);
    onChange(next.map((r) => paragraphFromText(r.text, r.fmt, r.orig ?? originals[0])));
  };
  const setRow = (i: number, patch: Partial<Row>) => commit(rows.map((r, k) => (k === i ? { ...r, ...patch } : r)));
  const insert = (token: string) => {
    const i = Math.min(active, rows.length - 1);
    const el = refs.current[i];
    const text = rows[i].text;
    const at = el ? el.selectionStart : text.length;
    const end = el ? el.selectionEnd : text.length;
    setRow(i, { text: text.slice(0, at) + token + text.slice(end) });
    requestAnimationFrame(() => {
      el?.focus();
      el?.setSelectionRange(at + token.length, at + token.length);
    });
  };
  if (part && !part.editable) {
    return (
      <fieldset className="dx-hf-part">
        <legend>{label}</legend>
        <Banner kind="info">{HF_TEXT.readonly[part.reason ?? "other"]}</Banner>
        <div className="dx-hf-preview" dangerouslySetInnerHTML={{ __html: partHtml(part, { fields: "values", page: 1, total: 1 }) }} />
      </fieldset>
    );
  }
  return (
    <fieldset className="dx-hf-part">
      <legend>{label}</legend>
      <div className="dx-hf-tools">
        <Button variant="ghost" disabled={disabled} onClick={() => insert(FIELD_TOKENS.PAGE)}>
          {HF_TEXT.page}
        </Button>
        <Button variant="ghost" disabled={disabled} onClick={() => insert(FIELD_TOKENS.NUMPAGES)}>
          {HF_TEXT.total}
        </Button>
        <select
          aria-label={HF_TEXT.presets}
          value=""
          disabled={disabled}
          onChange={(e) => {
            const p = PRESETS[Number(e.target.value)];
            if (p) commit([{ text: p.text, fmt: { ...rows[0].fmt, align: p.align }, orig: rows[0].orig }]);
          }}
        >
          <option value="">{HF_TEXT.presets}…</option>
          {PRESETS.map((p, i) => (
            <option key={p.label} value={i}>
              {p.label}
            </option>
          ))}
        </select>
      </div>
      {rows.map((r, i) => {
        const seg = (a: HFAlign, l: string) => (
          <button type="button" className={`dx-hf-seg ${r.fmt.align === a ? "is-on" : ""}`} aria-pressed={r.fmt.align === a} disabled={disabled} onClick={() => setRow(i, { fmt: { ...r.fmt, align: a } })}>
            {l}
          </button>
        );
        return (
          <div key={i} className="dx-hf-para">
            <div className="dx-hf-tools" role="toolbar" aria-label={`Định dạng ${label.toLowerCase()}${rows.length > 1 ? ` đoạn ${i + 1}` : ""}`}>
              {seg("left", "Trái")}
              {seg("center", "Giữa")}
              {seg("right", "Phải")}
              <button type="button" className={`dx-hf-seg ${r.fmt.bold ? "is-on" : ""}`} aria-pressed={r.fmt.bold} disabled={disabled} onClick={() => setRow(i, { fmt: { ...r.fmt, bold: !r.fmt.bold } })} title="Đậm">
                <b>Đ</b>
              </button>
              <button type="button" className={`dx-hf-seg ${r.fmt.italic ? "is-on" : ""}`} aria-pressed={r.fmt.italic} disabled={disabled} onClick={() => setRow(i, { fmt: { ...r.fmt, italic: !r.fmt.italic } })} title="Nghiêng">
                <i>N</i>
              </button>
              <label className="dx-hf-size">
                Cỡ
                <select value={r.fmt.sizePt ?? ""} disabled={disabled} onChange={(e) => setRow(i, { fmt: { ...r.fmt, sizePt: e.target.value ? Number(e.target.value) : undefined } })}>
                  <option value="">Mặc định</option>
                  {[...new Set([8, 9, 10, 11, 12, 13, 14, 16, 18, 20, 24, ...(r.fmt.sizePt ? [r.fmt.sizePt] : [])])].sort((a, b) => a - b).map((n) => (
                    <option key={n} value={n}>
                      {n}
                    </option>
                  ))}
                </select>
              </label>
              {rows.length > 1 && (
                <button type="button" className="dx-hf-seg" disabled={disabled} title="Xóa đoạn này" onClick={() => commit(rows.filter((_, k) => k !== i))}>
                  Xóa đoạn
                </button>
              )}
            </div>
            <textarea
              ref={(el) => {
                refs.current[i] = el;
              }}
              className="dx-hf-text"
              rows={Math.max(1, r.text.split("\n").length)}
              value={r.text}
              disabled={disabled}
              aria-label={rows.length > 1 ? `${label} — đoạn ${i + 1}` : label}
              spellCheck={false}
              lang="vi"
              onFocus={() => setActive(i)}
              onChange={(e) => setRow(i, { text: e.target.value })}
            />
          </div>
        );
      })}
      <Button variant="ghost" disabled={disabled} onClick={() => commit([...rows, { text: "", fmt: { ...rows[rows.length - 1].fmt }, orig: rows[rows.length - 1].orig }])}>
        Thêm đoạn
      </Button>
    </fieldset>
  );
}

/** Hộp thoại đầu trang / chân trang (DOC-05). */
export function HeaderFooterDialog({ model, readOnly, onApply, onClose, focus }: { model: HeaderFooterModel; readOnly: boolean; onApply: (m: HeaderFooterModel) => void; onClose: () => void; focus?: HFKind }) {
  const [draft, setDraft] = useState(() => clone(model));
  const [sec, setSec] = useState(0);
  const [changed, setChanged] = useState(false);
  const section = draft.sections[sec];
  const types: HFType[] = ["default", ...(section.titlePg ? (["first"] as HFType[]) : []), ...(draft.evenAndOdd ? (["even"] as HFType[]) : [])];
  const labels = draft.evenAndOdd ? HF_TEXT.typesOdd : HF_TEXT.types;
  const inherits = sec > 0 && !section.parts.length;
  const kinds: HFKind[] = focus === "footer" ? ["footer", "header"] : ["header", "footer"];

  const setPart = (kind: HFKind, type: HFType, paragraphs: HFParagraph[]) => {
    setDraft((d) => {
      const next = clone(d);
      const s = next.sections[sec];
      const old = s.parts.find((p) => p.kind === kind && p.type === type);
      if (old) {
        old.paragraphs = paragraphs;
        old.dirty = true;
      } else s.parts.push({ kind, type, paragraphs, editable: true, dirty: true });
      return next;
    });
    setChanged(true);
  };
  const keyOf = useMemo(() => `${sec}-${draft.evenAndOdd}-${section.titlePg}`, [sec, draft.evenAndOdd, section.titlePg]);

  return (
    <Modal
      title={HF_TEXT.title}
      wide
      onClose={onClose}
      footer={
        <>
          <Button variant="ghost" onClick={onClose}>
            Hủy
          </Button>
          <Button
            variant="primary"
            disabled={readOnly || !changed}
            onClick={() => {
              onApply(draft);
              onClose();
            }}
          >
            Áp dụng
          </Button>
        </>
      }
    >
      <div className="dx-hf">
        {draft.sections.length > 1 && (
          <label className="dx-hf-row">
            Section
            <select value={sec} onChange={(e) => setSec(Number(e.target.value))}>
              {draft.sections.map((s, i) => (
                <option key={i} value={i}>
                  {HF_TEXT.section(i, s.landscape)}
                </option>
              ))}
            </select>
          </label>
        )}
        <div className="dx-hf-row">
          <label>
            <input
              type="checkbox"
              checked={section.titlePg}
              disabled={readOnly}
              onChange={(e) => {
                const v = e.target.checked;
                setDraft((d) => {
                  const n = clone(d);
                  n.sections[sec].titlePg = v;
                  n.dirty = true;
                  return n;
                });
                setChanged(true);
              }}
            />{" "}
            {HF_TEXT.titlePg}
          </label>
          <label>
            <input
              type="checkbox"
              checked={draft.evenAndOdd}
              disabled={readOnly}
              onChange={(e) => {
                const v = e.target.checked;
                setDraft((d) => ({ ...clone(d), evenAndOdd: v, dirty: true }));
                setChanged(true);
              }}
            />{" "}
            {HF_TEXT.evenOdd}
          </label>
        </div>
        {inherits && <Banner kind="info">{HF_TEXT.inherit}</Banner>}
        <p className="dx-hf-hint">{HF_TEXT.hint}</p>
        {types.map((type) => (
          <div key={`${keyOf}-${type}`} className="dx-hf-group">
            <h3>{labels[type]}</h3>
            {kinds.map((kind) => (
              <PartEditor
                key={kind}
                label={kind === "header" ? HF_TEXT.header : HF_TEXT.footer}
                part={section.parts.find((p) => p.kind === kind && p.type === type)}
                disabled={readOnly}
                onChange={(ps) => setPart(kind, type, ps)}
              />
            ))}
          </div>
        ))}
      </div>
    </Modal>
  );
}
