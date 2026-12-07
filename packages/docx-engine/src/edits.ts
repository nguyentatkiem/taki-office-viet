/**
 * Sửa nội dung mà trình soạn chỉ hiển thị dạng ô (giữ XML gốc khi lưu):
 * - chú thích cuối trang (word/footnotes.xml): thay chữ từng đoạn, giữ định dạng đoạn/run đầu và dấu tham chiếu;
 * - mã trường (DATE, TIME, PAGE, NUMPAGES, REF, MERGEFIELD, SEQ…): đổi mã, tính lại kết quả khi được, đặt w:dirty="true"
 *   để Word cập nhật khi mở;
 * - công thức: LaTeX rút gọn ↔ OMML (phân số, chỉ số trên/dưới, căn, tổng/tích/tích phân, ma trận, ngoặc).
 */
import JSZip from "jszip";
import { findInlineObjects, opaqueKey } from "./inlineobj";
import { attr, children, kids, unescapeXml } from "./xmlscan";

const escXml = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const CTRL = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g;
const tRun = (rPr: string, text: string) => `<w:r>${rPr}<w:t xml:space="preserve">${escXml(text.replace(CTRL, ""))}</w:t></w:r>`;

/* ------------------------------- chú thích cuối trang ------------------------------- */

/** Một đoạn chữ có định dạng của chú thích đã sửa (đậm/nghiêng/gạch chân/chỉ số trên-dưới/liên kết). */
export interface NoteRun {
  t: string;
  b?: boolean;
  i?: boolean;
  u?: boolean;
  sup?: boolean;
  sub?: boolean;
  href?: string;
}
/** Một đoạn của chú thích đã sửa: chữ thuần (phông/cỡ của run chữ đầu, không đậm/nghiêng/gạch/chỉ số) hoặc các run có định dạng riêng. */
export type NotePara = string | NoteRun[];
/** Mã chú thích → các đoạn đã sửa. */
export type FootnoteEdits = Record<string, NotePara[]>;

/** Thứ tự phần tử con của w:rPr theo lược đồ (Word đọc khắt khe). */
const RPR_ORDER = ["w:rStyle", "w:rFonts", "w:b", "w:bCs", "w:i", "w:iCs", "w:caps", "w:smallCaps", "w:strike", "w:dstrike", "w:outline", "w:shadow", "w:emboss", "w:imprint", "w:noProof", "w:snapToGrid", "w:vanish", "w:webHidden", "w:color", "w:spacing", "w:w", "w:kern", "w:position", "w:sz", "w:szCs", "w:highlight", "w:u", "w:effect", "w:bdr", "w:shd", "w:fitText", "w:vertAlign", "w:rtl", "w:cs", "w:em", "w:lang", "w:eastAsianLayout", "w:specVanish", "w:oMath"];
const RICH_PROPS = new Set(["w:b", "w:bCs", "w:i", "w:iCs", "w:u", "w:vertAlign"]);

/** w:rPr của run có định dạng: nền là rPr của run chữ đầu (bỏ đậm/nghiêng/gạch/chỉ số) + định dạng của run. */
function richRPr(base: string, r: NoteRun): string {
  const inner = base ? kids(base).filter((k) => !RICH_PROPS.has(k.name) && !(r.href && (k.name === "w:color" || k.name === "w:u"))) : [];
  const add: { name: string; xml: string }[] = [];
  if (r.b) add.push({ name: "w:b", xml: "<w:b/>" }, { name: "w:bCs", xml: "<w:bCs/>" });
  if (r.i) add.push({ name: "w:i", xml: "<w:i/>" }, { name: "w:iCs", xml: "<w:iCs/>" });
  if (r.u || r.href) add.push({ name: "w:u", xml: '<w:u w:val="single"/>' });
  if (r.href) add.push({ name: "w:color", xml: '<w:color w:val="0563C1"/>' });
  if (r.sup || r.sub) add.push({ name: "w:vertAlign", xml: `<w:vertAlign w:val="${r.sup ? "superscript" : "subscript"}"/>` });
  const all = [...inner.map((k) => ({ name: k.name, xml: k.xml })), ...add];
  const rank = (n: string) => {
    const i = RPR_ORDER.indexOf(n);
    return i < 0 ? RPR_ORDER.length : i;
  };
  all.sort((a, b) => rank(a.name) - rank(b.name));
  return all.length ? `<w:rPr>${all.map((k) => k.xml).join("")}</w:rPr>` : "";
}

/** Liên kết an toàn để ghi vào trường HYPERLINK (http/https/mailto). */
function safeHref(h: string): string | null {
  // Ký tự điều khiển (C0/C1) không hợp lệ trong XML 1.0 / URL → bỏ; khoảng trắng mã hóa; dấu nháy kép, gạch ngược bỏ
  // (w:instr là chuỗi trong ngoặc kép).
  const v = h.replace(/[\u0000-\u001F\u007F-\u009F\uFFFE\uFFFF]/g, "").trim();
  if (!/^(https?:\/\/[^\s/?#]+|mailto:[^\s])/i.test(v)) return null;
  const out = v.replace(/["\\]/g, "").replace(/\s/g, "%20");
  return out.length <= 2048 ? out : null;
}

/** Các run của một đoạn có định dạng (liên kết → trường HYPERLINK đơn, không cần quan hệ mới). */
function richRuns(base: string, runs: NoteRun[], lead: boolean): string {
  const list = runs.filter((r) => r.t);
  if (lead && list.length) list[0] = { ...list[0], t: ` ${list[0].t.replace(/^\s+/, "")}` };
  let out = "";
  for (let i = 0; i < list.length; ) {
    const href = list[i].href ? safeHref(list[i].href!) : null;
    if (!href) {
      out += tRun(richRPr(base, { ...list[i], href: undefined }), list[i].t);
      i++;
      continue;
    }
    let inner = "";
    while (i < list.length && list[i].href && safeHref(list[i].href!) === href) inner += tRun(richRPr(base, list[i]), list[i++].t);
    out += `<w:fldSimple w:instr="${escXml(` HYPERLINK "${href}" `)}">${inner}</w:fldSimple>`;
  }
  return out;
}

/**
 * Thay nội dung các chú thích (mã → các đoạn). Đoạn đầu giữ w:pPr và run dấu tham chiếu (w:footnoteRef); mọi đoạn giữ
 * w:pPr của đoạn đầu (kiểu đoạn chú thích). Đoạn chữ thuần dùng w:rPr của run chữ đầu tiên; đoạn có định dạng ghi từng
 * run với w:rPr = rPr nền + đậm/nghiêng/gạch chân/chỉ số trên-dưới; liên kết thành trường HYPERLINK.
 * Chú thích không có trong `edits` giữ nguyên từng byte.
 */
export function editFootnotesXml(xml: string, edits: FootnoteEdits, tag: "footnote" | "endnote" = "footnote"): string {
  // Chú thích tự đóng (`<w:footnote …/>`) phải khớp riêng — nếu không, biểu thức nuốt luôn chú thích kế tiếp.
  return xml.replace(new RegExp(`<w:${tag}\\b((?:[^>"/]|"[^"]*"|/(?!>))*)(?:/>|>([\\s\\S]*?)</w:${tag}>)`, "g"), (whole, head: string, inner: string | undefined) => {
    inner ??= "";
    const id = attr(`<x${head}>`, "w:id");
    const type = attr(`<x${head}>`, "w:type");
    if (!id || (type && type !== "normal") || !edits[id]) return whole;
    const paras = children(inner).filter((c) => c.name === "w:p");
    const first = paras[0]?.xml ?? "<w:p/>";
    const pPr = kids(first).find((k) => k.name === "w:pPr")?.xml ?? "";
    const runs = paras.flatMap((p) => kids(p.xml).filter((k) => k.name === "w:r").map((k) => k.xml));
    const refTag = tag === "footnote" ? "w:footnoteRef" : "w:endnoteRef";
    const refRun = runs.find((r) => r.includes(`<${refTag}`)) ?? `<w:r><w:rPr><w:rStyle w:val="${tag === "footnote" ? "FootnoteReference" : "EndnoteReference"}"/></w:rPr><${refTag}/></w:r>`;
    const textRun = runs.find((r) => !r.includes(`<${refTag}`) && /<w:t\b/.test(r));
    const rPr = textRun ? (kids(textRun).find((k) => k.name === "w:rPr")?.xml ?? "") : "";
    const lines: NotePara[] = edits[id].length ? edits[id] : [""];
    const out = lines.map((line, i) => {
      // Đoạn chữ thuần = không định dạng riêng: bỏ đậm/nghiêng/gạch/chỉ số của run nền (như màn hình và PDF hiển thị;
      // bỏ đậm cả đoạn trong trình sửa phải giữ được khi lưu). Giữ phông, cỡ, màu.
      const plain = typeof line === "string" ? richRPr(rPr, { t: line }) : "";
      const body = typeof line === "string" ? tRun(plain, i === 0 ? ` ${line.replace(/^\s+/, "")}` : line) : richRuns(rPr, line, i === 0);
      return `<w:p>${pPr}${i === 0 ? refRun : ""}${body}</w:p>`;
    });
    return `<w:${tag}${head}>${out.join("")}</w:${tag}>`;
  });
}

/** Áp chỉnh sửa chú thích vào gói DOCX (giữ nguyên mọi phần khác). */
export async function applyFootnoteEdits(bytes: Uint8Array, edits: FootnoteEdits): Promise<Uint8Array> {
  if (!Object.keys(edits).length) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  const f = zip.file("word/footnotes.xml");
  if (!f) return bytes;
  const xml = await f.async("string");
  const next = editFootnotesXml(xml, edits);
  if (next === xml) return bytes;
  zip.file("word/footnotes.xml", next);
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

/* ------------------------------------- trường ------------------------------------- */

/** Chuỗi lệnh của trường ngoài cùng. */
export function fieldInstr(xml: string): string {
  if (xml.startsWith("<w:fldSimple")) return unescapeXml(attr(xml, "w:instr") ?? "");
  let depth = 0;
  let s = "";
  for (const m of xml.matchAll(/<w:fldChar\b[^>]*w:fldCharType="(begin|separate|end)"|<w:instrText(?:\s[^>]*)?>([^<]*)<\/w:instrText>/g)) {
    if (m[1] === "begin") depth++;
    else if (m[1] === "end") depth--;
    else if (m[1] === undefined && depth === 1) s += unescapeXml(m[2]);
  }
  return s;
}

export interface FieldEdit {
  code: string;
  /** Kết quả hiển thị mới (null: giữ kết quả cũ, Word tính lại nhờ w:dirty). */
  result: string | null;
}

const rPrOf = (run: string) => kids(run).find((k) => k.name === "w:rPr")?.xml ?? "";
const setDirty = (fldTag: string) => (/\sw:dirty=/.test(fldTag) ? fldTag.replace(/\sw:dirty="[^"]*"/, () => ' w:dirty="true"') : fldTag.replace(/(\/?>)$/, (_m, end: string) => ` w:dirty="true"${end}`));

/** Trường lồng trường khác (IF { MERGEFIELD … }, fldSimple chứa fldChar…): TAKI không sửa (mã ngoài bỏ mã con). */
export function isNestedField(xml: string): boolean {
  if (xml.startsWith("<w:fldSimple")) return /<w:fldChar\b|<w:fldSimple\b/.test(xml.slice(1));
  return (xml.match(/w:fldCharType="begin"/g) ?? []).length > 1;
}

/** Loại trường được sửa trong TAKI (danh sách cho phép — trường nạp tệp/liên kết ngoài như INCLUDETEXT, INCLUDEPICTURE, LINK, DDE bị chặn). */
export const EDITABLE_FIELDS = ["DATE", "TIME", "CREATEDATE", "SAVEDATE", "PRINTDATE", "PAGE", "NUMPAGES", "SECTIONPAGES", "MERGEFIELD", "REF", "PAGEREF", "NOTEREF", "SEQ", "AUTHOR", "TITLE", "SUBJECT", "FILENAME", "DOCPROPERTY", "STYLEREF"];

/** null nếu mã sửa được; ngược lại là lý do (tiếng Việt). */
export function fieldEditProblem(code: string): string | null {
  const name = /^\s*([A-Za-z]+)/.exec(code)?.[1]?.toUpperCase();
  if (!name) return "Mã trường trống.";
  if (!EDITABLE_FIELDS.includes(name)) return `Trường ${name} không sửa được trong TAKI (chỉ: ${EDITABLE_FIELDS.slice(0, 9).join(", ")}…). Hãy sửa trong Word.`;
  if (/[{}]/.test(code)) return "Không hỗ trợ trường lồng nhau ({ … }).";
  return null;
}

/** Viết lại XML trường với mã mới (và kết quả mới nếu có); luôn đặt w:dirty="true". */
export function rewriteField(xml: string, edit: FieldEdit): string {
  // Phòng vệ: không viết lại trường lồng nhau (mất trường con) hay mã ngoài danh sách cho phép.
  if (isNestedField(xml) || fieldEditProblem(edit.code)) return xml;
  const code = ` ${edit.code.trim().replace(CTRL, "")} `;
  if (xml.startsWith("<w:fldSimple")) {
    const open = /^<w:fldSimple\b[^>]*>/.exec(xml)?.[0] ?? "";
    // Hàm thay thế (không phải chuỗi): mã người dùng có thể chứa $&, $', $` …
    let tag = open.replace(/\sw:instr="[^"]*"/, () => ` w:instr="${escXml(code)}"`);
    tag = setDirty(tag);
    if (open.endsWith("/>")) return edit.result === null ? tag : `${tag.slice(0, -2)}>${tRun("", edit.result)}</w:fldSimple>`;
    if (edit.result === null) return tag + xml.slice(open.length);
    const runs = kids(xml).filter((k) => k.name === "w:r");
    return `${tag}${tRun(runs[0] ? rPrOf(runs[0].xml) : "", edit.result)}</w:fldSimple>`;
  }
  // Trường phức: begin … instrText … separate … kết quả … end (các run cùng cấp).
  const els = children(xml);
  const type = (r: string) => /<w:fldChar\b[^>]*w:fldCharType="(begin|separate|end)"/.exec(r)?.[1];
  let depth = 0;
  let beginIdx = -1;
  let sepIdx = -1;
  let endIdx = -1;
  els.forEach((e, i) => {
    const t = e.name === "w:r" ? type(e.xml) : undefined;
    if (t === "begin") {
      depth++;
      if (depth === 1 && beginIdx < 0) beginIdx = i;
    } else if (t === "separate" && depth === 1 && sepIdx < 0) sepIdx = i;
    else if (t === "end") {
      if (depth === 1 && endIdx < 0) endIdx = i;
      depth--;
    }
  });
  if (beginIdx < 0 || endIdx < 0) return xml;
  const begin = els[beginIdx].xml.replace(/<w:fldChar\b[^>]*?\/?>/, (m) => setDirty(m));
  const firstInstr = els.slice(beginIdx + 1, sepIdx >= 0 ? sepIdx : endIdx).find((e) => /<w:instrText\b/.test(e.xml));
  const instrRun = `<w:r>${firstInstr ? rPrOf(firstInstr.xml) : rPrOf(els[beginIdx].xml)}<w:instrText xml:space="preserve">${escXml(code)}</w:instrText></w:r>`;
  const resultEls = sepIdx >= 0 ? els.slice(sepIdx + 1, endIdx) : [];
  const firstRes = resultEls.find((e) => e.name === "w:r" && /<w:t\b/.test(e.xml));
  const sepRun = sepIdx >= 0 ? els[sepIdx].xml : `<w:r>${rPrOf(els[beginIdx].xml)}<w:fldChar w:fldCharType="separate"/></w:r>`;
  const result = edit.result === null ? resultEls.map((e) => e.xml).join("") : tRun(firstRes ? rPrOf(firstRes.xml) : "", edit.result);
  const before = xml.slice(0, els[beginIdx].start);
  const after = xml.slice(els[endIdx].end);
  return `${before}${begin}${instrRun}${sepRun}${result}${els[endIdx].xml}${after}`;
}

const pad = (n: number, w = 2) => String(n).padStart(w, "0");

/** Định dạng ngày theo ảnh \@ của Word (d, dd, ddd, dddd, M, MM, MMM, MMMM, yy, yyyy, H, HH, h, hh, m, mm, s, ss, AM/PM). */
export function formatWordDate(d: Date, pic: string): string {
  const DAYS = ["Chủ nhật", "Thứ hai", "Thứ ba", "Thứ tư", "Thứ năm", "Thứ sáu", "Thứ bảy"];
  const out: string[] = [];
  const re = /'([^']*)'|dddd|ddd|dd|d|MMMM|MMM|MM|M|yyyy|yy|HH|H|hh|h|mm|m|ss|s|AM\/PM|am\/pm|./g;
  for (const m of pic.matchAll(re)) {
    const t = m[0];
    const h12 = d.getHours() % 12 || 12;
    const v: Record<string, string> = {
      d: String(d.getDate()), dd: pad(d.getDate()), ddd: DAYS[d.getDay()], dddd: DAYS[d.getDay()],
      M: String(d.getMonth() + 1), MM: pad(d.getMonth() + 1), MMM: `Thg ${d.getMonth() + 1}`, MMMM: `tháng ${d.getMonth() + 1}`,
      yy: pad(d.getFullYear() % 100), yyyy: String(d.getFullYear()),
      H: String(d.getHours()), HH: pad(d.getHours()), h: String(h12), hh: pad(h12),
      m: String(d.getMinutes()), mm: pad(d.getMinutes()), s: String(d.getSeconds()), ss: pad(d.getSeconds()),
      "AM/PM": d.getHours() < 12 ? "AM" : "PM", "am/pm": d.getHours() < 12 ? "am" : "pm",
    };
    out.push(m[1] !== undefined ? m[1] : (v[t] ?? t));
  }
  return out.join("");
}

export interface FieldContext {
  now?: Date;
  page?: number;
  pages?: number;
  /** Chữ của dấu trang (REF). */
  bookmarks?: Record<string, string>;
  /** Số thứ tự SEQ đã có trước trường này, theo tên dãy. */
  seq?: Record<string, number>;
}

/** Tính kết quả của một mã trường khi có thể; null nếu cần Word tính (giữ kết quả cũ). */
export function computeFieldResult(code: string, ctx: FieldContext = {}): string | null {
  const m = /^\s*(\w+)\s*(.*)$/s.exec(code);
  if (!m) return null;
  const name = m[1].toUpperCase();
  const rest = m[2];
  const pic = /\\@\s*(?:"([^"]*)"|(\S+))/.exec(rest);
  const arg = /^\s*(?:"([^"]*)"|([^\s\\]+))/.exec(rest);
  const argv = arg ? (arg[1] ?? arg[2]) : "";
  const now = ctx.now ?? new Date();
  switch (name) {
    case "DATE":
    case "CREATEDATE":
    case "SAVEDATE":
    case "PRINTDATE":
      return formatWordDate(now, pic ? (pic[1] ?? pic[2]) : "dd/MM/yyyy");
    case "TIME":
      return formatWordDate(now, pic ? (pic[1] ?? pic[2]) : "HH:mm");
    case "PAGE":
      return ctx.page ? String(ctx.page) : null;
    case "NUMPAGES":
    case "SECTIONPAGES":
      return ctx.pages ? String(ctx.pages) : null;
    case "MERGEFIELD":
      return argv ? `«${argv}»` : null;
    case "REF":
      return argv && ctx.bookmarks?.[argv] !== undefined ? ctx.bookmarks[argv] : null;
    case "SEQ":
      return argv && ctx.seq ? String((ctx.seq[argv] ?? 0) + 1) : null;
    default:
      return null;
  }
}

/* ------------------------------------ công thức ------------------------------------ */

const GREEK: Record<string, string> = {
  alpha: "α", beta: "β", gamma: "γ", delta: "δ", epsilon: "ε", varepsilon: "ε", zeta: "ζ", eta: "η", theta: "θ", iota: "ι", kappa: "κ", lambda: "λ", mu: "μ", nu: "ν", xi: "ξ", pi: "π", rho: "ρ",
  sigma: "σ", tau: "τ", upsilon: "υ", phi: "φ", varphi: "φ", chi: "χ", psi: "ψ", omega: "ω", Gamma: "Γ", Delta: "Δ", Theta: "Θ", Lambda: "Λ", Xi: "Ξ", Pi: "Π", Sigma: "Σ", Phi: "Φ", Psi: "Ψ", Omega: "Ω",
};
const SYMS: Record<string, string> = {
  cdot: "·", times: "×", div: "÷", pm: "±", mp: "∓", le: "≤", leq: "≤", ge: "≥", geq: "≥", ne: "≠", neq: "≠", approx: "≈", equiv: "≡", infty: "∞", to: "→", rightarrow: "→", leftarrow: "←",
  Rightarrow: "⇒", Leftrightarrow: "⇔", in: "∈", notin: "∉", subset: "⊂", subseteq: "⊆", cup: "∪", cap: "∩", forall: "∀", exists: "∃", partial: "∂", nabla: "∇", ldots: "…", cdots: "⋯", circ: "∘", degree: "°",
};
const NARY: Record<string, string> = { sum: "∑", prod: "∏", coprod: "∐", int: "∫", iint: "∬", iiint: "∭", oint: "∮", bigcup: "⋃", bigcap: "⋂" };
const FUNCS = new Set(["sin", "cos", "tan", "cot", "sec", "csc", "log", "ln", "lg", "exp", "lim", "max", "min", "arcsin", "arccos", "arctan", "sinh", "cosh", "tanh"]);
const UNI_TO_CMD: Record<string, string> = Object.fromEntries([...Object.entries(GREEK), ...Object.entries(SYMS)].map(([k, v]) => [v, `\\${k}`]));

class LatexError extends Error {}
const MAX_MATRIX_CELLS = 400;
const MAX_OMML_CHARS = 200_000;
const MATH_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math";

/** Biên dịch LaTeX rút gọn → OMML (`<m:oMath>…</m:oMath>`). Ném lỗi với thông báo tiếng Việt khi sai cú pháp. */
export function latexToOmml(src: string, display = false): string {
  if (src.length > 4000) throw new LatexError("Công thức quá dài (tối đa 4000 ký tự).");
  let i = 0;
  let depth = 0;
  let nest = 0;
  const s = src;
  const run = (t: string, plain = false) => (t ? `<m:r>${plain ? '<m:rPr><m:sty m:val="p"/></m:rPr>' : ""}<m:t xml:space="preserve">${escXml(t)}</m:t></m:r>` : "");
  const ws = () => {
    while (i < s.length && /\s/.test(s[i])) i++;
  };
  const cmdName = () => {
    const m = /^\\([A-Za-z]+|.)/.exec(s.slice(i));
    if (!m) throw new LatexError("Lệnh LaTeX không hợp lệ.");
    i += m[0].length;
    return m[1];
  };
  /** Một nhóm {…} hoặc một nguyên tử. */
  const arg = (): string => {
    ws();
    if (s[i] === "{") {
      i++;
      const inner = seq("}");
      if (s[i] !== "}") throw new LatexError("Thiếu dấu } đóng nhóm.");
      i++;
      return inner;
    }
    const a = atom();
    if (a === null) throw new LatexError("Thiếu đối số sau lệnh.");
    return a;
  };
  const scripts = (): { sub?: string; sup?: string } => {
    const r: { sub?: string; sup?: string } = {};
    for (;;) {
      ws();
      if (s[i] === "_" && r.sub === undefined) {
        i++;
        r.sub = arg();
      } else if (s[i] === "^" && r.sup === undefined) {
        i++;
        r.sup = arg();
      } else return r;
    }
  };
  const matrix = (env: string): string => {
    const rows: string[][] = [[]];
    let cells = 0;
    for (;;) {
      const cell = seq("&\\end");
      rows[rows.length - 1].push(cell);
      if (++cells > MAX_MATRIX_CELLS) throw new LatexError(`Ma trận quá lớn (tối đa ${MAX_MATRIX_CELLS} ô).`);
      if (s.startsWith("&", i)) {
        i++;
        continue;
      }
      if (s.startsWith("\\\\", i)) {
        i += 2;
        rows.push([]);
        continue;
      }
      if (s.startsWith("\\end", i)) {
        i += 4;
        const m = /^\{(\w+\*?)\}/.exec(s.slice(i));
        if (!m || m[1] !== env) throw new LatexError(`Thiếu \\end{${env}}.`);
        i += m[0].length;
        break;
      }
      throw new LatexError(`Thiếu \\end{${env}}.`);
    }
    if (rows.length > 1 && rows[rows.length - 1].length === 1 && !rows[rows.length - 1][0]) rows.pop();
    // Nhiều dòng canh hàng (aligned/align/gathered/split) → mảng phương trình của Word: mỗi dòng một m:e,
    // điểm canh "&" ghép liền (OMML không có cột riêng cho eqArr).
    if (/^(aligned|align\*?|gathered|gather\*?|split)$/.test(env)) return `<m:eqArr>${rows.map((r) => `<m:e>${r.join("")}</m:e>`).join("")}</m:eqArr>`;
    const cols = Math.max(...rows.map((r) => r.length));
    if (rows.length * cols > MAX_MATRIX_CELLS) throw new LatexError(`Ma trận quá lớn (tối đa ${MAX_MATRIX_CELLS} ô).`);
    const body = rows.map((r) => `<m:mr>${Array.from({ length: cols }, (_, k) => `<m:e>${r[k] ?? ""}</m:e>`).join("")}</m:mr>`).join("");
    const mm = `<m:m><m:mPr><m:mcs><m:mc><m:mcPr><m:count m:val="${cols}"/><m:mcJc m:val="center"/></m:mcPr></m:mc></m:mcs></m:mPr>${body}</m:m>`;
    const fence: Record<string, [string, string]> = { pmatrix: ["(", ")"], bmatrix: ["[", "]"], Bmatrix: ["{", "}"], vmatrix: ["|", "|"], cases: ["{", ""] };
    const f = fence[env];
    return f ? delim(f[0], f[1], [mm]) : mm;
  };
  const delim = (beg: string, end: string, parts: string[]) =>
    `<m:d><m:dPr><m:begChr m:val="${escXml(beg)}"/><m:endChr m:val="${escXml(end)}"/></m:dPr>${parts.map((p) => `<m:e>${p}</m:e>`).join("")}</m:d>`;
  const fenceChar = (): string => {
    ws();
    if (s[i] === "\\") {
      const c = cmdName();
      return c === "{" ? "{" : c === "}" ? "}" : c === "|" ? "‖" : c === "langle" ? "⟨" : c === "rangle" ? "⟩" : c === "lfloor" ? "⌊" : c === "rfloor" ? "⌋" : c === "lceil" ? "⌈" : c === "rceil" ? "⌉" : "";
    }
    const ch = s[i++] ?? "";
    return ch === "." ? "" : ch;
  };
  /** Nguyên tử (không gồm chỉ số); null khi gặp ký tự kết thúc. */
  const atom = (): string | null => {
    ws();
    if (i >= s.length) return null;
    const c = s[i];
    if (c === "}" || c === "&") return null;
    if (c === "{") return arg();
    if (c === "\\") {
      if (s.startsWith("\\\\", i) || s.startsWith("\\end", i) || s.startsWith("\\right", i)) return null;
      const name = cmdName();
      if (name === "frac" || name === "dfrac" || name === "tfrac") {
        const a = arg();
        const b = arg();
        return `<m:f><m:num>${a}</m:num><m:den>${b}</m:den></m:f>`;
      }
      if (name === "sqrt") {
        ws();
        let deg = "";
        if (s[i] === "[") {
          i++;
          deg = seq("]");
          if (s[i] !== "]") throw new LatexError("Thiếu dấu ] của bậc căn.");
          i++;
        }
        const e = arg();
        return deg ? `<m:rad><m:deg>${deg}</m:deg><m:e>${e}</m:e></m:rad>` : `<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>${e}</m:e></m:rad>`;
      }
      if (NARY[name]) {
        const sc = scripts();
        const e = atomWithScripts() ?? "";
        const und = name === "sum" || name === "prod" || name === "coprod" || name === "bigcup" || name === "bigcap";
        const pr = `<m:naryPr><m:chr m:val="${NARY[name]}"/><m:limLoc m:val="${und ? "undOvr" : "subSup"}"/>${sc.sub === undefined ? '<m:subHide m:val="1"/>' : ""}${sc.sup === undefined ? '<m:supHide m:val="1"/>' : ""}</m:naryPr>`;
        return `<m:nary>${pr}<m:sub>${sc.sub ?? ""}</m:sub><m:sup>${sc.sup ?? ""}</m:sup><m:e>${e}</m:e></m:nary>`;
      }
      if (name === "begin") {
        const m = /^\{(\w+\*?)\}/.exec(s.slice(i));
        if (!m) throw new LatexError("\\begin thiếu tên môi trường.");
        i += m[0].length;
        if (!/^(matrix|pmatrix|bmatrix|Bmatrix|vmatrix|cases|array|aligned|align\*?|gathered|gather\*?|split)$/.test(m[1])) throw new LatexError(`Môi trường \\begin{${m[1]}} chưa hỗ trợ.`);
        if (m[1] === "array") {
          const spec = /^\{[^}]*\}/.exec(s.slice(i));
          if (spec) i += spec[0].length;
        }
        if (++depth > 40) throw new LatexError("Công thức lồng quá sâu.");
        const r = matrix(m[1]);
        depth--;
        return r;
      }
      if (name === "left") {
        const beg = fenceChar();
        const parts = [seq("\\right")];
        if (!s.startsWith("\\right", i)) throw new LatexError("Thiếu \\right tương ứng với \\left.");
        i += 6;
        const end = fenceChar();
        return delim(beg, end, parts);
      }
      if (name === "text" || name === "mathrm" || name === "operatorname") {
        ws();
        if (s[i] !== "{") throw new LatexError(`\\${name} cần {…}.`);
        const close = s.indexOf("}", i);
        if (close < 0) throw new LatexError("Thiếu dấu } đóng nhóm.");
        const t = s.slice(i + 1, close);
        i = close + 1;
        return run(t, true);
      }
      if (FUNCS.has(name)) return run(name, true);
      if (GREEK[name]) return run(GREEK[name]);
      if (SYMS[name]) return run(SYMS[name]);
      if (name === "," || name === ";" || name === " " || name === "quad") return run(" ");
      if (name === "{" || name === "}" || name === "%" || name === "$" || name === "#" || name === "_" || name === "&") return run(name);
      throw new LatexError(`Lệnh \\${name} chưa hỗ trợ.`);
    }
    if (c === "^" || c === "_") return ""; // chỉ số không có cơ sở: cơ sở rỗng
    // Chữ/số: gom các chữ số liền nhau, chữ cái từng ký tự (như Word).
    if (/[0-9.]/.test(c)) {
      const m = /^[0-9]+(?:\.[0-9]+)?|^\./.exec(s.slice(i))!;
      i += m[0].length;
      return run(m[0]);
    }
    const cp = String.fromCodePoint(s.codePointAt(i)!);
    i += cp.length;
    return run(cp);
  };
  const atomWithScripts = (): string | null => {
    if (++nest > 60) throw new LatexError("Công thức lồng quá sâu.");
    try {
      return atomWithScripts0();
    } finally {
      nest--;
    }
  };
  const atomWithScripts0 = (): string | null => {
    const before = i;
    const base = atom();
    if (base === null) return null;
    if (i === before && s[i] !== "^" && s[i] !== "_") throw new LatexError("Cú pháp công thức không hợp lệ.");
    const sc = scripts();
    if (sc.sub !== undefined && sc.sup !== undefined) return `<m:sSubSup><m:e>${base}</m:e><m:sub>${sc.sub}</m:sub><m:sup>${sc.sup}</m:sup></m:sSubSup>`;
    if (sc.sup !== undefined) return `<m:sSup><m:e>${base}</m:e><m:sup>${sc.sup}</m:sup></m:sSup>`;
    if (sc.sub !== undefined) return `<m:sSub><m:e>${base}</m:e><m:sub>${sc.sub}</m:sub></m:sSub>`;
    return base;
  };
  /** Dãy nguyên tử tới ký tự dừng (`}`, `]`, `&`/`\\`/`\end`, `\right`). */
  const seq = (stop: string): string => {
    if (++depth > 40) throw new LatexError("Công thức lồng quá sâu.");
    let out = "";
    for (;;) {
      ws();
      if (i >= s.length) break;
      if (stop === "]" && s[i] === "]") break;
      if (s[i] === "}" && stop !== "") break;
      if (s[i] === "}" && stop === "") throw new LatexError("Thừa dấu } .");
      if ((s[i] === "&" || s.startsWith("\\\\", i) || s.startsWith("\\end", i)) && stop.includes("&")) break;
      if (s.startsWith("\\right", i) && stop === "\\right") break;
      if (s[i] === "&" || s.startsWith("\\\\", i) || s.startsWith("\\end", i)) throw new LatexError("Dấu & hoặc \\\\ chỉ dùng trong ma trận.");
      if (s.startsWith("\\right", i)) throw new LatexError("\\right không có \\left tương ứng.");
      const a = atomWithScripts();
      if (a === null) break;
      out += a;
    }
    depth--;
    return out;
  };
  const body = seq("");
  if (i < s.length) throw new LatexError("Cú pháp công thức không hợp lệ.");
  if (!body) throw new LatexError("Công thức trống.");
  if (body.length > MAX_OMML_CHARS) throw new LatexError("Công thức quá lớn sau khi chuyển.");
  const math = `<m:oMath>${body}</m:oMath>`;
  return display ? `<m:oMathPara>${math}</m:oMathPara>` : math;
}

/** OMML → LaTeX rút gọn (để sửa). `lossy` = có phần tử chưa hỗ trợ (chỉ giữ chữ). */
export function ommlToLatex(xml: string): { latex: string; lossy: boolean } {
  let lossy = false;
  const g = (x: string) => `{${walk(x)}}`;
  const part = (x: string, name: string) => kids(x).find((k) => k.name === name)?.xml ?? "";
  const val = (x: string, name: string) => {
    const el = x ? children(x).find((k) => k.name === name) ?? kids(x).find((k) => k.name === name) : undefined;
    return el ? attr(el.xml, "m:val") : undefined;
  };
  const prOf = (x: string, name: string) => kids(x).find((k) => k.name === name)?.xml ?? "";
  const text = (t: string) =>
    [...t]
      .map((ch) => (UNI_TO_CMD[ch] ? `${UNI_TO_CMD[ch]} ` : ch === "{" || ch === "}" ? `\\${ch}` : ch))
      .join("")
      .replace(/ $/, "");
  const walk = (x: string): string => {
    let out = "";
    for (const k of children(x)) {
      const inner = k.xml;
      switch (k.name) {
        case "m:oMathPara":
        case "m:oMath":
        case "m:e":
        case "m:num":
        case "m:den":
        case "m:sub":
        case "m:sup":
        case "m:deg":
        case "m:fName":
          out += walk(kidsXml(inner));
          break;
        case "m:r": {
          const t = [...inner.matchAll(/<m:t(?:\s[^>]*)?>([^<]*)<\/m:t>/g)].map((m) => unescapeXml(m[1])).join("");
          const plain = /<m:sty m:val="p"\/>/.test(inner);
          if (plain && FUNCS.has(t)) out += `\\${t} `;
          else if (plain && /[A-Za-z]{2,}/.test(t)) out += `\\text{${t}}`;
          else out += text(t);
          break;
        }
        case "m:f":
          out += `\\frac${g(kidsXml(part(inner, "m:num")))}${g(kidsXml(part(inner, "m:den")))}`;
          break;
        case "m:sSup":
          out += `${g(kidsXml(part(inner, "m:e")))}^${g(kidsXml(part(inner, "m:sup")))}`;
          break;
        case "m:sSub":
          out += `${g(kidsXml(part(inner, "m:e")))}_${g(kidsXml(part(inner, "m:sub")))}`;
          break;
        case "m:sSubSup":
          out += `${g(kidsXml(part(inner, "m:e")))}_${g(kidsXml(part(inner, "m:sub")))}^${g(kidsXml(part(inner, "m:sup")))}`;
          break;
        case "m:rad": {
          const pr = prOf(inner, "m:radPr");
          const hide = val(pr, "m:degHide");
          const deg = walk(kidsXml(part(inner, "m:deg")));
          out += `\\sqrt${deg && hide !== "1" && hide !== "on" ? `[${deg}]` : ""}{${walk(kidsXml(part(inner, "m:e")))}}`;
          break;
        }
        case "m:nary": {
          const pr = prOf(inner, "m:naryPr");
          const chr = val(pr, "m:chr") ?? "∫";
          const cmd = Object.entries(NARY).find(([, v]) => v === chr)?.[0];
          if (!cmd) lossy = true;
          const sub = walk(kidsXml(part(inner, "m:sub")));
          const sup = walk(kidsXml(part(inner, "m:sup")));
          out += `\\${cmd ?? "int"}${sub ? `_{${sub}}` : ""}${sup ? `^{${sup}}` : ""} ${g(kidsXml(part(inner, "m:e")))}`;
          break;
        }
        case "m:d": {
          const pr = prOf(inner, "m:dPr");
          const beg = val(pr, "m:begChr") ?? "(";
          const end = val(pr, "m:endChr") ?? ")";
          const es = kids(inner).filter((e) => e.name === "m:e").map((e) => walk(kidsXml(e.xml)));
          const f = (c: string) => (c === "" ? "." : c === "{" || c === "}" ? `\\${c}` : c === "‖" ? "\\|" : c);
          const only = kids(inner).filter((e) => e.name === "m:e");
          const mat = only.length === 1 ? kids(only[0].xml) : [];
          if (mat.length === 1 && mat[0].name === "m:m") {
            const env = beg === "(" ? "pmatrix" : beg === "[" ? "bmatrix" : beg === "{" && end === "}" ? "Bmatrix" : beg === "|" ? "vmatrix" : beg === "{" && !end ? "cases" : "";
            if (env) {
              out += matrixLatex(mat[0].xml, env);
              break;
            }
          }
          out += `\\left${f(beg)}${es.join(",")}\\right${f(end)}`;
          break;
        }
        case "m:m":
          out += matrixLatex(inner, "matrix");
          break;
        case "m:eqArr":
          out += `\\begin{aligned}${kids(inner)
            .filter((e) => e.name === "m:e")
            .map((e) => walk(kidsXml(e.xml)))
            .join(" \\\\ ")}\\end{aligned}`;
          break;
        case "m:func":
          out += `${walk(kidsXml(part(inner, "m:fName")))} ${g(kidsXml(part(inner, "m:e")))}`;
          break;
        case "m:rPr":
        case "m:ctrlPr":
        case "w:rPr":
        case "m:oMathParaPr":
          break;
        default:
          if (/Pr$/.test(k.name)) break;
          lossy = true;
          out += walk(kidsXml(inner));
      }
    }
    return out;
  };
  const kidsXml = (el: string) => (el ? kids(el).map((k) => k.xml).join("") : "");
  const matrixLatex = (m: string, env: string) =>
    `\\begin{${env}}${kids(m)
      .filter((r) => r.name === "m:mr")
      .map((r) => kids(r.xml).filter((e) => e.name === "m:e").map((e) => walk(kidsXml(e.xml))).join(" & "))
      .join(" \\\\ ")}\\end{${env}}`;
  const latex = walk(xml).replace(/\s+/g, " ").trim();
  return { latex, lossy };
}

export { LatexError };

/* ------------------------------ thông tin đối tượng ------------------------------ */

export interface InlineObjInfo {
  kind: "field" | "equation";
  /** Mã trường (field) hoặc LaTeX (equation). */
  code: string;
  /** Công thức có phần chưa chuyển được sang LaTeX. */
  lossy?: boolean;
  /** Công thức dạng khối (m:oMathPara). */
  display?: boolean;
  /** Trường lồng nhau / loại trường không sửa được: lý do (hộp sửa chỉ xem). */
  readOnly?: string;
}

/** Khóa ô → mã trường / LaTeX của công thức (đọc từ document.xml gốc, cùng thứ tự với lúc mở). */
export async function inlineObjectInfo(bytes: Uint8Array, prefix: string): Promise<Record<string, InlineObjInfo>> {
  const zip = await JSZip.loadAsync(bytes);
  const doc = (await zip.file("word/document.xml")?.async("string")) ?? "";
  const out: Record<string, InlineObjInfo> = {};
  findInlineObjects(doc).forEach((o, n) => {
    const key = opaqueKey(prefix, n);
    if (o.kind === "field") {
      const code = fieldInstr(o.xml).trim();
      const ro = isNestedField(o.xml) ? "Trường lồng trường khác — sửa trong Word để không mất trường con." : fieldEditProblem(code);
      out[key] = { kind: "field", code, ...(ro ? { readOnly: ro } : {}) };
    }
    else {
      const r = ommlToLatex(o.xml);
      out[key] = { kind: "equation", code: r.latex, ...(r.lossy ? { lossy: true } : {}), ...(o.xml.startsWith("<m:oMathPara") ? { display: true } : {}) };
    }
  });
  return out;
}

/** Chỉnh sửa ô đối tượng khi lưu: khóa → mã trường mới / OMML công thức mới. */
export type OpaqueEdits = Record<string, { field?: FieldEdit; omml?: string }>;

/** Áp chỉnh sửa lên XML gốc của một ô. */
export function applyOpaqueEdit(xml: string, e: OpaqueEdits[string]): string {
  if (e.omml) {
    const m = xml.startsWith("<m:oMathPara") && !e.omml.startsWith("<m:oMathPara") ? `<m:oMathPara>${e.omml}</m:oMathPara>` : e.omml;
    // Khai báo không gian tên ngay trên phần tử gốc (tài liệu gốc có thể chỉ khai báo trên công thức cũ).
    return m.replace(/^<(m:oMath(?:Para)?)>/, (_x, t: string) => `<${t} xmlns:m="${MATH_NS}">`);
  }
  if (e.field && !xml.startsWith("<m:")) return rewriteField(xml, e.field);
  return xml;
}

/* ------------------------------ chèn trường / công thức mới ------------------------------ */

/** Trường chèn được từ ruy-băng (Chèn → Trường). */
export type InsertFieldType = "DATE" | "TIME" | "PAGE" | "NUMPAGES" | "MERGEFIELD" | "SEQ";
export const INSERT_FIELD_TYPES: InsertFieldType[] = ["DATE", "TIME", "PAGE", "NUMPAGES", "MERGEFIELD", "SEQ"];

/** Tên trường trộn / tên dãy SEQ hợp lệ: chữ (kể cả tiếng Việt), số, gạch dưới; bắt đầu bằng chữ; ≤ 40 ký tự. */
export function fieldNameProblem(name: string): string | null {
  const n = name.trim();
  if (!n) return "Hãy nhập tên.";
  if (n.length > 40) return "Tên dài quá 40 ký tự.";
  if (!/^\p{L}[\p{L}\p{N}_]*$/u.test(n)) return "Tên chỉ gồm chữ, số và dấu gạch dưới, bắt đầu bằng chữ (không dấu cách).";
  return null;
}

/** Mã trường cho một loại trường chèn mới (MERGEFIELD/SEQ cần tên). */
export function insertFieldCode(type: InsertFieldType, name = ""): string {
  switch (type) {
    case "DATE":
      return 'DATE \\@ "dd/MM/yyyy"';
    case "TIME":
      return 'TIME \\@ "HH:mm"';
    case "PAGE":
      return "PAGE";
    case "NUMPAGES":
      return "NUMPAGES";
    case "MERGEFIELD":
      return `MERGEFIELD ${name.trim()}`;
    case "SEQ":
      return `SEQ ${name.trim()} \\* ARABIC`;
  }
}

/**
 * Trường phức hoàn chỉnh (các run cùng cấp): begin (w:dirty="true" — Word tính lại khi mở) · instrText · separate ·
 * kết quả đã tính · end. Mỗi run mở bằng đúng `<w:r>` (bộ ghi chèn định dạng run vào sau).
 */
export function complexFieldXml(code: string, result: string): string {
  const c = code.replace(CTRL, "").trim();
  if (!c || fieldEditProblem(c)) throw new Error("Mã trường không hợp lệ.");
  return (
    `<w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r>` +
    `<w:r><w:instrText xml:space="preserve"> ${escXml(c)} </w:instrText></w:r>` +
    `<w:r><w:fldChar w:fldCharType="separate"/></w:r>` +
    tRun("", result || " ") +
    `<w:r><w:fldChar w:fldCharType="end"/></w:r>`
  );
}

/** Công thức chèn mới: OMML nội dòng (`m:oMath`) hoặc khối (`m:oMathPara`) có khai báo không gian tên trên phần tử gốc. */
export function newObjectOmml(latex: string, display: boolean): string {
  const omml = latexToOmml(latex.replace(CTRL, ""), display);
  const m = display && !omml.startsWith("<m:oMathPara") ? `<m:oMathPara>${omml}</m:oMathPara>` : omml;
  return m.replace(/^<(m:oMath(?:Para)?)>/, (_x, t: string) => `<${t} xmlns:m="${MATH_NS}">`);
}
