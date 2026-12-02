import {
  PDFArray,
  PDFCheckBox,
  PDFDict,
  PDFDocument,
  PDFDropdown,
  PDFName,
  PDFOptionList,
  PDFRadioGroup,
  PDFRef,
  PDFSignature,
  PDFTextField,
  StandardFonts,
  type PDFField,
} from "pdf-lib";
import { TakiError } from "@taki/core";
import type { PdfOpResult, PdfWarning } from "./index";

/** Biểu mẫu AcroForm (PDF-06): đọc, điền, làm phẳng; phát hiện chữ ký số (không xác minh). */

export type FormFieldType = "text" | "checkbox" | "radio" | "dropdown" | "optionlist" | "signature" | "button" | "unknown";

export interface FormWidget {
  page: number;
  rect: [number, number, number, number];
}

export interface FormField {
  name: string;
  type: FormFieldType;
  value: string | boolean | string[] | null;
  options: string[];
  readOnly: boolean;
  required: boolean;
  multiline: boolean;
  /** Danh sách chọn nhiều (optionlist có cờ MultiSelect). */
  multiSelect?: boolean;
  maxLength?: number;
  widgets: FormWidget[];
  /** Chỉ với chữ ký số: trường đã có giá trị /V (đã ký). Ứng dụng KHÔNG xác minh tính hợp lệ. */
  signed?: boolean;
}

export interface SignatureInfo {
  name: string;
  signed: boolean;
  page: number | null;
}

async function loadDoc(bytes: Uint8Array): Promise<PDFDocument> {
  let doc: PDFDocument;
  try {
    doc = await PDFDocument.load(bytes.slice(), { ignoreEncryption: true, updateMetadata: false });
  } catch (e) {
    throw new TakiError("INVALID_FILE", "pdf", { cause: e });
  }
  if (doc.isEncrypted) throw new TakiError("PASSWORD_REQUIRED");
  return doc;
}

function typeOf(f: PDFField): FormFieldType {
  if (f instanceof PDFTextField) return "text";
  if (f instanceof PDFCheckBox) return "checkbox";
  if (f instanceof PDFRadioGroup) return "radio";
  if (f instanceof PDFDropdown) return "dropdown";
  if (f instanceof PDFOptionList) return "optionlist";
  if (f instanceof PDFSignature) return "signature";
  if (f.constructor?.name === "PDFButton") return "button";
  return "unknown";
}

function widgetsOf(doc: PDFDocument, f: PDFField): FormWidget[] {
  const pages = doc.getPages();
  const out: FormWidget[] = [];
  for (const w of f.acroField.getWidgets()) {
    const r = w.getRectangle();
    let page = -1;
    const pRef = w.P();
    if (pRef) page = pages.findIndex((p) => p.ref === pRef);
    if (page < 0) {
      // Không có /P: tìm trang có widget trong /Annots
      page = pages.findIndex((p) => {
        const annots = p.node.lookupMaybe(PDFName.of("Annots"), PDFArray);
        if (!annots) return false;
        for (let i = 0; i < annots.size(); i++) {
          const a = annots.get(i);
          if (a instanceof PDFRef && doc.context.lookup(a) === w.dict) return true;
        }
        return false;
      });
    }
    out.push({ page, rect: [r.x, r.y, r.x + r.width, r.y + r.height] });
  }
  return out;
}

export async function listFormFields(bytes: Uint8Array): Promise<FormField[]> {
  const doc = await loadDoc(bytes);
  let fields: PDFField[];
  try {
    fields = doc.getForm().getFields();
  } catch {
    return [];
  }
  return fields.map((f) => {
    const type = typeOf(f);
    let value: FormField["value"] = null;
    let options: string[] = [];
    let multiline = false;
    let multiSelect = false;
    let maxLength: number | undefined;
    try {
      if (f instanceof PDFTextField) {
        value = f.getText() ?? "";
        multiline = f.isMultiline();
        maxLength = f.getMaxLength();
      } else if (f instanceof PDFCheckBox) value = f.isChecked();
      else if (f instanceof PDFRadioGroup) {
        value = f.getSelected() ?? null;
        options = f.getOptions();
      } else if (f instanceof PDFDropdown) {
        value = f.getSelected()[0] ?? null;
        options = f.getOptions();
      } else if (f instanceof PDFOptionList) {
        value = f.getSelected();
        options = f.getOptions();
        multiSelect = f.isMultiselect();
      }
    } catch {
      /* giá trị hỏng: để null */
    }
    const signed = type === "signature" ? !!f.acroField.dict.get(PDFName.of("V")) : undefined;
    return { name: f.getName(), type, value, options, readOnly: f.isReadOnly(), required: f.isRequired(), multiline, maxLength, multiSelect, widgets: widgetsOf(doc, f), signed };
  });
}

export async function listSignatures(bytes: Uint8Array): Promise<SignatureInfo[]> {
  const fields = await listFormFields(bytes);
  return fields.filter((f) => f.type === "signature").map((f) => ({ name: f.name, signed: !!f.signed, page: f.widgets[0]?.page ?? null }));
}

/** Ký tự mã hóa được bằng phông chuẩn WinAnsi (Helvetica) của pdf-lib. */
export function isWinAnsi(s: string): boolean {
  // eslint-disable-next-line no-control-regex
  return /^[\u0000-\u00ff\u2018\u2019\u201c\u201d\u2013\u2014\u2026\u20ac]*$/.test(s);
}

/**
 * Điền biểu mẫu.
 * - Giá trị chỉ gồm ký tự Latin cơ bản: dựng hình hiển thị bằng Helvetica (mở ở mọi trình đọc).
 * - Có chữ tiếng Việt: pdf-lib không nhúng được phông Unicode khi thiếu fontkit → giữ giá trị trong trường và bật
 *   /NeedAppearances để trình đọc tự dựng hình hiển thị (Acrobat, pdf.js, Chrome hỗ trợ). Không ghi chữ sai.
 * - Làm phẳng cần hình hiển thị đúng → bị từ chối khi có chữ tiếng Việt (FEATURE_UNAVAILABLE "flattenUnicode").
 */
export async function fillForm(bytes: Uint8Array, values: Record<string, string | boolean | string[]>, opts: { flatten?: boolean } = {}): Promise<PdfOpResult & { needAppearances: boolean }> {
  const doc = await loadDoc(bytes);
  const form = doc.getForm();
  const warnings: PdfWarning[] = [];
  const hasSigned = form.getFields().some((f) => f instanceof PDFSignature && !!f.acroField.dict.get(PDFName.of("V")));
  if (hasSigned) warnings.push("signatureInvalidated");
  const unicode = Object.values(values).some((v) => (typeof v === "string" && !isWinAnsi(v)) || (Array.isArray(v) && v.some((x) => !isWinAnsi(x))));
  if (unicode && opts.flatten) throw new TakiError("FEATURE_UNAVAILABLE", "flattenUnicode");
  for (const [name, v] of Object.entries(values)) {
    let f: PDFField;
    try {
      f = form.getField(name);
    } catch {
      throw new TakiError("INVALID_FILE", `field:${name}`);
    }
    if (f.isReadOnly()) continue;
    if (f instanceof PDFTextField) {
      const str = String(v ?? "");
      const max = f.getMaxLength();
      f.setText(max !== undefined ? str.slice(0, max) : str);
    } else if (f instanceof PDFCheckBox) {
      if (v === true || v === "true") f.check();
      else f.uncheck();
    } else if (f instanceof PDFRadioGroup) {
      // Chuỗi rỗng = bỏ chọn (trước đây bị bỏ qua nên không xóa được lựa chọn).
      if (typeof v === "string" && v) f.select(v);
      else f.clear();
    } else if (f instanceof PDFDropdown) {
      if (typeof v === "string" && v) f.select(v);
      else f.clear();
    } else if (f instanceof PDFOptionList) {
      const arr = Array.isArray(v) ? v.filter(Boolean) : typeof v === "string" && v ? [v] : [];
      if (arr.length) f.select(arr);
      else f.clear();
    }
  }
  if (unicode) {
    form.acroForm.dict.set(PDFName.of("NeedAppearances"), doc.context.obj(true));
    return { bytes: await doc.save({ useObjectStreams: false, updateFieldAppearances: false }), warnings, needAppearances: true };
  }
  const font = await doc.embedFont(StandardFonts.Helvetica);
  form.updateFieldAppearances(font);
  if (opts.flatten) {
    form.flatten({ updateFieldAppearances: false });
    warnings.push("formMayBeLost");
  }
  return { bytes: await doc.save({ useObjectStreams: false }), warnings, needAppearances: false };
}

/** Có AcroForm hay không (để bật bảng Biểu mẫu). */
export async function hasAcroForm(bytes: Uint8Array): Promise<boolean> {
  const doc = await loadDoc(bytes);
  const acro = doc.catalog.lookupMaybe(PDFName.of("AcroForm"), PDFDict);
  const fields = acro?.lookupMaybe(PDFName.of("Fields"), PDFArray);
  return !!fields && fields.size() > 0;
}
