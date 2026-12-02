import JSZip from "jszip";
import { dateToExcelSerial, parseDate, parseNumber } from "@taki/vn-tools";
import { isBlank, PLACEHOLDER_RE, resolver, type FieldDef, type FillOptions, type FillValues } from "./fields";
import { readXml, writeXml } from "./opc";
import { setTextNodeValue, textNodeValue } from "./text";
import { attr, child, childrenNamed, el, findAll, setAttr, type XDoc, type XEl } from "./xml";

const WHOLE_RE = /^\s*\{\{\s*([\w.]+)\s*\}\}\s*$/;

/** Văn bản của một <si> (t trực tiếp hoặc rich text r/t). */
function siText(si: XEl): string {
  const t = child(si, "t");
  if (t) return textNodeValue(t);
  return childrenNamed(si, "r")
    .map((r) => {
      const rt = child(r, "t");
      return rt ? textNodeValue(rt) : "";
    })
    .join("");
}

function worksheetParts(zip: JSZip): string[] {
  return Object.keys(zip.files).filter((n) => /^xl\/worksheets\/sheet\d+\.xml$/.test(n));
}

/** Tạo (hoặc dùng lại) style ô = style hiện tại + định dạng ngày dd/mm/yyyy. */
class DateStyles {
  private cache = new Map<number, number>();
  private fmtId = -1;
  constructor(private styles: XDoc | null) {}
  styleFor(baseXf: number): number | null {
    const s = this.styles;
    if (!s) return null;
    if (this.cache.has(baseXf)) return this.cache.get(baseXf)!;
    const root = s.root;
    if (this.fmtId < 0) {
      let numFmts = child(root, "numFmts");
      if (!numFmts) {
        numFmts = el("numFmts", { count: 0 });
        root.children.unshift(numFmts);
      }
      const existing = childrenNamed(numFmts, "numFmt");
      const same = existing.find((n) => attr(n, "formatCode") === "dd/mm/yyyy");
      if (same) this.fmtId = Number(attr(same, "numFmtId"));
      else {
        this.fmtId = Math.max(163, ...existing.map((n) => Number(attr(n, "numFmtId") ?? 0))) + 1;
        numFmts.children.push(el("numFmt", { numFmtId: this.fmtId, formatCode: "dd/mm/yyyy" }));
        setAttr(numFmts, "count", existing.length + 1);
      }
    }
    const cellXfs = child(root, "cellXfs");
    if (!cellXfs) return null;
    const xfs = childrenNamed(cellXfs, "xf");
    const base = xfs[baseXf] ?? xfs[0];
    const nx: XEl = base ? JSON.parse(JSON.stringify(base)) : el("xf", { numFmtId: 0, fontId: 0, fillId: 0, borderId: 0, xfId: 0 });
    setAttr(nx, "numFmtId", this.fmtId);
    setAttr(nx, "applyNumberFormat", 1);
    cellXfs.children.push(nx);
    const idx = xfs.length;
    setAttr(cellXfs, "count", idx + 1);
    this.cache.set(baseXf, idx);
    return idx;
  }
}

/**
 * Điền placeholder trong XLSX theo từng ô (không regex trên cả part):
 * - Ô chỉ chứa một placeholder kiểu number/date → giá trị số / số seri ngày Excel + định dạng dd/mm/yyyy.
 * - Ô nội suy (có chữ khác) và kiểu taxCode/text → chuỗi (giữ số 0 đầu của MST).
 * Mẫu gốc không đổi; workbook được đánh dấu tính lại khi mở.
 */
export async function fillXlsx(bytes: Uint8Array, values: FillValues, opts: FillOptions = {}): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes.slice());
  const resolve = resolver(values, opts);
  const types = new Map((opts.fields ?? []).map((f: FieldDef) => [f.key, f.type]));
  const sst = await readXml(zip, "xl/sharedStrings.xml");
  const sis = sst ? childrenNamed(sst.root, "si") : [];
  const styles = await readXml(zip, "xl/styles.xml");
  const dates = new DateStyles(styles);
  let changed = false;
  let stylesChanged = false;

  for (const part of worksheetParts(zip)) {
    const doc = await readXml(zip, part);
    if (!doc) continue;
    let partChanged = false;
    for (const c of findAll(doc.root, "c")) {
      const t = attr(c, "t");
      let text: string | null = null;
      if (t === "s") {
        const v = child(c, "v");
        const idx = v ? Number(textNodeValue(v)) : NaN;
        if (Number.isInteger(idx) && sis[idx]) text = siText(sis[idx]);
      } else if (t === "inlineStr") {
        const is = child(c, "is");
        if (is) text = siText(is);
      } else if (t === "str") {
        // công thức trả chuỗi — không phải placeholder
        continue;
      }
      if (text === null || !text.includes("{{")) continue;
      const whole = WHOLE_RE.exec(text);
      const key = whole?.[1];
      const ftype = key ? types.get(key) : undefined;
      const raw = key ? values[key] : undefined;

      // Ô số/ngày nguyên khối
      if (key && (ftype === "number" || ftype === "date")) {
        if (isBlank(raw)) {
          if (opts.missing === "keep") continue;
          clearCell(c);
          partChanged = true;
          continue;
        }
        if (ftype === "number") {
          const n = parseNumber(String(raw), "vi");
          if (n.ok) {
            setNumber(c, n.value);
            partChanged = true;
            continue;
          }
        } else {
          const d = parseDate(String(raw), "dmy");
          if (d.ok) {
            setNumber(c, dateToExcelSerial(d.value));
            const s = dates.styleFor(Number(attr(c, "s") ?? 0));
            if (s !== null) {
              setAttr(c, "s", s);
              stylesChanged = true;
            }
            partChanged = true;
            continue;
          }
        }
        // Không đọc được → giữ chuỗi người dùng nhập
      }

      const out = text.replace(PLACEHOLDER_RE, (m, k: string) => resolve(k) ?? m);
      if (out === text) continue;
      setInlineString(c, out);
      partChanged = true;
    }
    if (partChanged) {
      writeXml(zip, part, doc);
      changed = true;
    }
  }
  if (stylesChanged && styles) writeXml(zip, "xl/styles.xml", styles);
  if (changed) {
    // Bỏ giá trị tính sẵn (<v>) của mọi ô công thức: LibreOffice mặc định KHÔNG tính lại khi mở (kể cả có fullCalcOnLoad),
    // nên giá trị cũ của mẫu sẽ hiện ra / in ra PDF. Không có <v>, cả Excel và LibreOffice đều phải tính.
    for (const part of worksheetParts(zip)) {
      const doc = await readXml(zip, part);
      if (!doc) continue;
      let stripped = false;
      for (const c of findAll(doc.root, "c")) {
        if (!child(c, "f")) continue;
        const before = c.children.length;
        c.children = c.children.filter((n) => !(n.type === "el" && n.name === "v"));
        if (c.children.length !== before || attr(c, "t")) {
          setAttr(c, "t", null);
          stripped = true;
        }
      }
      if (stripped) writeXml(zip, part, doc);
    }
    // Excel/LibreOffice tính lại công thức phụ thuộc ô vừa điền khi mở; bỏ calcChain cũ.
    const wb = await readXml(zip, "xl/workbook.xml");
    if (wb) {
      let calcPr = child(wb.root, "calcPr");
      if (!calcPr) {
        calcPr = el("calcPr", { calcId: 191029 });
        const after = wb.root.children.findIndex((n) => n.type === "el" && /^(oleSize|customWorkbookViews|pivotCaches|smartTagPr|smartTagTypes|webPublishing|fileRecoveryPr|webPublishObjects|extLst)$/.test(n.name));
        if (after >= 0) wb.root.children.splice(after, 0, calcPr);
        else wb.root.children.push(calcPr);
      }
      setAttr(calcPr, "fullCalcOnLoad", 1);
      writeXml(zip, "xl/workbook.xml", wb);
    }
    if (zip.file("xl/calcChain.xml")) {
      zip.remove("xl/calcChain.xml");
      const ct = await readXml(zip, "[Content_Types].xml");
      if (ct) {
        ct.root.children = ct.root.children.filter((n) => !(n.type === "el" && attr(n, "PartName") === "/xl/calcChain.xml"));
        writeXml(zip, "[Content_Types].xml", ct);
      }
      const rels = await readXml(zip, "xl/_rels/workbook.xml.rels");
      if (rels) {
        rels.root.children = rels.root.children.filter((n) => !(n.type === "el" && /calcChain/.test(attr(n, "Target") ?? "")));
        writeXml(zip, "xl/_rels/workbook.xml.rels", rels);
      }
    }
  }
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

function clearCell(c: XEl) {
  setAttr(c, "t", null);
  c.children = c.children.filter((n) => !(n.type === "el" && (n.name === "v" || n.name === "is")));
}
function setNumber(c: XEl, n: number) {
  setAttr(c, "t", null);
  c.children = c.children.filter((x) => !(x.type === "el" && (x.name === "v" || x.name === "is")));
  c.children.push(el("v", {}, [{ type: "text", raw: String(n) }]));
}
function setInlineString(c: XEl, s: string) {
  setAttr(c, "t", "inlineStr");
  c.children = c.children.filter((x) => !(x.type === "el" && (x.name === "v" || x.name === "is" || x.name === "f")));
  const t = el("t", { "xml:space": "preserve" });
  setTextNodeValue(t, s, "");
  c.children.push(el("is", {}, [t]));
}

export async function listXlsxPlaceholders(bytes: Uint8Array): Promise<string[]> {
  const zip = await JSZip.loadAsync(bytes.slice());
  const keys = new Set<string>();
  const sst = await readXml(zip, "xl/sharedStrings.xml");
  const sis = sst ? childrenNamed(sst.root, "si") : [];
  const texts: string[] = [];
  // Chỉ chuỗi dùng chung còn được ô tham chiếu (sau khi điền, sharedStrings vẫn giữ chuỗi mẫu cũ không còn dùng).
  for (const part of worksheetParts(zip)) {
    const doc = await readXml(zip, part);
    for (const c of doc ? findAll(doc.root, "c") : []) {
      if (attr(c, "t") === "s") {
        const v = child(c, "v");
        const si = v ? sis[Number(textNodeValue(v))] : undefined;
        if (si) texts.push(siText(si));
      }
    }
    for (const is of doc ? findAll(doc.root, "is") : []) texts.push(siText(is));
  }
  for (const s of texts) for (const m of s.matchAll(/\{\{\s*([\w.]+)\s*\}\}/g)) keys.add(m[1]);
  return [...keys];
}
