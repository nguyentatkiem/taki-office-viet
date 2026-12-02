import JSZip from "jszip";
import { convertLegacy, convertLegacySegments, type LegacyEncoding } from "./convert";
import { classifyFont, encodingOfFont, type FontInfo } from "./fonts";
import { suspiciousWords } from "./syllable";

/** Một đơn vị xem trước: đoạn văn (DOCX), chuỗi (XLSX) hoặc dòng (văn bản thuần). */
export interface PreviewRow {
  index: number;
  before: string;
  after: string;
  suspicious: string[];
  /** Có thay đổi khi chuyển? */
  changed: boolean;
}

export interface OoxmlConvertOptions {
  /** Chỉ áp dụng cho các đơn vị được chọn (mặc định: tất cả). */
  include?: (index: number) => boolean;
  /**
   * DOCX: "auto" = chỉ chuyển run dùng phông bảng mã cũ đúng loại (nếu tài liệu có phông cũ), ngược lại chuyển tất cả.
   * "all" = chuyển mọi run.
   */
  scope?: "auto" | "all";
  /** Đổi phông cũ sang phông Unicode đề xuất ở các run đã chuyển (mặc định true). */
  replaceFonts?: boolean;
}

const decodeXml = (s: string) =>
  s.replace(/&(#x[0-9a-f]+|#\d+|amp|lt|gt|quot|apos);/gi, (m, e: string) => {
    if (e[0] === "#") return String.fromCodePoint(e[1] === "x" || e[1] === "X" ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10));
    return { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" }[e.toLowerCase()] ?? m;
  });
const encodeXml = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

/** Ký tự không hợp lệ trong XML 1.0 (ngoại trừ tab/LF/CR). */
const XML_INVALID = /[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g;

const DOCX_PARTS = /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/;

function attr(tag: string, name: string): string | null {
  const m = new RegExp(`\\b${name.replace(":", "\\:")}="([^"]*)"`).exec(tag);
  return m ? m[1] : null;
}

/** Bỏ phần thuộc tính CŨ của theo dõi thay đổi (<w:rPrChange>…</w:rPrChange>) để chỉ đọc/ghi thuộc tính hiện hành. */
function splitRPrChange(rPr: string): { head: string; change: string; tail: string } {
  const i = rPr.indexOf("<w:rPrChange");
  if (i < 0) return { head: rPr, change: "", tail: "" };
  const close = "</w:rPrChange>";
  const j = rPr.indexOf(close, i);
  const selfClose = /^<w:rPrChange\b[^>]*\/>/.exec(rPr.slice(i));
  const end = selfClose ? i + selfClose[0].length : j < 0 ? rPr.length : j + close.length;
  return { head: rPr.slice(0, i), change: rPr.slice(i, end), tail: rPr.slice(end) };
}
const currentRPr = (rPr: string) => {
  const p = splitRPrChange(rPr);
  return p.head + p.tail;
};

/** Phông ascii/hAnsi của một khối rPr (bỏ qua thuộc tính cũ trong w:rPrChange). */
function rFontsOf(rPr: string): string | null {
  const m = /<w:rFonts\b[^>]*>/.exec(currentRPr(rPr));
  if (!m) return null;
  return attr(m[0], "w:ascii") ?? attr(m[0], "w:hAnsi") ?? attr(m[0], "w:cs");
}
/** Kiểu ký tự (w:rStyle) của run. */
function rStyleOf(rPr: string): string | null {
  const m = /<w:rStyle\b[^>]*>/.exec(currentRPr(rPr));
  return m ? attr(m[0], "w:val") : null;
}

/** Vị trí kết thúc của phần tử <w:rPr> bắt đầu tại `at` (đếm lồng nhau — w:rPrChange chứa w:rPr con). */
function rPrEnd(xml: string, at: number): number {
  const re = /<w:rPr\/>|<w:rPr\b[^>]*>|<\/w:rPr>/g;
  re.lastIndex = at;
  let depth = 0;
  for (let m = re.exec(xml); m; m = re.exec(xml)) {
    if (m[0] === "</w:rPr>") depth--;
    else if (!m[0].endsWith("/>")) depth++;
    if (depth === 0) return m.index + m[0].length;
  }
  return xml.length;
}

interface StyleFonts {
  defaultFont: string | null;
  styles: Map<string, { font: string | null; basedOn: string | null }>;
}

/** rPr đầu tiên (cân bằng lồng nhau) trong một đoạn XML. */
function firstRPr(xml: string): string | null {
  const m = /<w:rPr\b[^>]*>/.exec(xml);
  if (!m || m[0].endsWith("/>")) return null;
  return xml.slice(m.index, rPrEnd(xml, m.index));
}

function readStyles(xml: string | null): StyleFonts {
  const out: StyleFonts = { defaultFont: null, styles: new Map() };
  if (!xml) return out;
  const dd = /<w:docDefaults>[\s\S]*?<\/w:docDefaults>/.exec(xml);
  if (dd) out.defaultFont = rFontsOf(dd[0]);
  for (const m of xml.matchAll(/<w:style\b([^>]*)>([\s\S]*?)<\/w:style>/g)) {
    const id = attr(m[1], "w:styleId");
    if (!id) continue;
    const based = /<w:basedOn\s+w:val="([^"]*)"/.exec(m[2]);
    const rpr = firstRPr(m[2].replace(/<w:pPr\b[\s\S]*?<\/w:pPr>/, ""));
    out.styles.set(id, { font: rpr ? rFontsOf(rpr) : null, basedOn: based ? based[1] : null });
    if (/w:default="1"/.test(m[1]) && /w:type="paragraph"/.test(m[1]) && rpr && rFontsOf(rpr)) out.defaultFont = rFontsOf(rpr);
  }
  return out;
}

function styleFont(sf: StyleFonts, id: string | null): string | null {
  let cur = id;
  for (let guard = 0; cur && guard < 20; guard++) {
    const s = sf.styles.get(cur);
    if (!s) break;
    if (s.font) return s.font;
    cur = s.basedOn;
  }
  return null;
}

const TOKEN = /<w:p\b[^>]*\/>|<w:p\b[^>]*>|<\/w:p>|<w:pStyle\b[^>]*\/>|<w:r\b[^>]*\/>|<w:r\b[^>]*>|<\/w:r>|<w:rPr\/>|<w:rPr>|<w:t\b[^>]*\/>|<w:t\b[^>]*>([\s\S]*?)<\/w:t>/g;

interface RunCtx {
  openPiece: number;
  rPrPiece: number | null;
  font: string | null;
  /** Phông lấy từ kiểu ký tự (w:rStyle) — sẽ đặt phông trực tiếp cho run khi chuyển. */
  styleFont: string | null;
  fontFixed?: boolean;
}

interface Segment {
  piece: number;
  open: string;
  raw: string;
  conv: string;
  convertible: boolean;
  upper: boolean;
  font: string | null;
  run: RunCtx | undefined;
}

/**
 * Đi qua một phần XML của DOCX: tập hợp văn bản theo đoạn (đoạn trong cùng khi lồng textbox),
 * chuyển cả đoạn như một chuỗi (dấu VNI/VIQR có thể nằm ở run sau) rồi ghi lại từng w:t.
 */
function walkDocxPart(
  xml: string,
  sf: StyleFonts,
  ctx: { next: number; enc: LegacyEncoding; mode: "auto" | "all"; legacyInDoc: boolean },
  write: null | { include: (i: number) => boolean; replaceFonts: boolean },
  rows: PreviewRow[],
): string {
  const pieces: string[] = [];
  let last = 0;
  const paraStack: { index: number; style: string | null; segs: Segment[] }[] = [];
  const runStack: RunCtx[] = [];
  const fixes: { piece: number; font: string; insert: boolean }[] = [];
  const effFont = (run: RunCtx | undefined) => run?.font ?? run?.styleFont ?? styleFont(sf, paraStack[paraStack.length - 1]?.style ?? null) ?? sf.defaultFont;
  const shouldConvert = (font: string | null) => {
    if (ctx.mode === "all" || !ctx.legacyInDoc) return true;
    return !!font && encodingOfFont(font) === ctx.enc;
  };
  /** Chuyển các đoạn chữ liên tiếp cùng loại (cùng được chuyển, cùng chế độ chữ HOA) như một chuỗi. */
  const convertSegs = (segs: Segment[]) => {
    for (let i = 0; i < segs.length; ) {
      if (!segs[i].convertible) {
        i++;
        continue;
      }
      let j = i + 1;
      while (j < segs.length && segs[j].convertible && segs[j].upper === segs[i].upper) j++;
      const group = segs.slice(i, j);
      const outs = convertLegacySegments(
        group.map((g) => g.raw),
        ctx.enc,
        { tcvn3Uppercase: group[0].upper },
      );
      group.forEach((g, k) => (g.conv = outs[k]));
      i = j;
    }
  };
  const writeSegs = (segs: Segment[], include: boolean) => {
    if (!write || !include) return;
    for (const g of segs) {
      if (g.conv === g.raw) continue;
      pieces[g.piece] = g.open + encodeXml(g.conv.replace(XML_INVALID, "")) + "</w:t>";
      // Đổi phông cũ → phông Unicode cho run đã chuyển (một lần mỗi run)
      const run = g.run;
      if (write.replaceFonts && run && !run.fontFixed) {
        const sug = g.font ? classifyFont(g.font).suggestion : null;
        if (sug) {
          run.fontFixed = true;
          if (run.rPrPiece !== null) fixes.push({ piece: run.rPrPiece, font: sug, insert: false });
          else fixes.push({ piece: run.openPiece, font: sug, insert: true });
        }
      }
    }
  };
  TOKEN.lastIndex = 0;
  for (let m = TOKEN.exec(xml); m; m = TOKEN.exec(xml)) {
    let tok = m[0];
    const at = m.index;
    if (tok === "<w:rPr>") {
      tok = xml.slice(at, rPrEnd(xml, at));
      TOKEN.lastIndex = at + tok.length;
    }
    pieces.push(xml.slice(last, at));
    last = at + tok.length;
    if (tok.startsWith("<w:p") && !tok.startsWith("<w:pStyle")) {
      if (!tok.endsWith("/>")) paraStack.push({ index: ctx.next++, style: null, segs: [] });
      else ctx.next++;
    } else if (tok === "</w:p>") {
      const p = paraStack.pop();
      if (p && p.segs.length) {
        convertSegs(p.segs);
        const before = p.segs.map((g) => g.raw).join("");
        const after = p.segs.map((g) => g.conv).join("");
        if (before || after) rows.push({ index: p.index, before, after, changed: before !== after, suspicious: suspiciousWords(after).map((s) => s.word) });
        writeSegs(p.segs, !write || write.include(p.index));
      }
    } else if (tok.startsWith("<w:pStyle")) {
      const p = paraStack[paraStack.length - 1];
      if (p) p.style = attr(tok, "w:val");
    } else if (tok.startsWith("<w:r") && !tok.startsWith("<w:rPr")) {
      if (!tok.endsWith("/>")) runStack.push({ openPiece: pieces.length, rPrPiece: null, font: null, styleFont: null });
    } else if (tok === "</w:r>") {
      runStack.pop();
    } else if (tok.startsWith("<w:rPr")) {
      const run = runStack[runStack.length - 1];
      if (run && run.rPrPiece === null) {
        run.font = rFontsOf(tok);
        run.styleFont = styleFont(sf, rStyleOf(tok));
        run.rPrPiece = pieces.length;
      }
    } else if (tok.startsWith("<w:t") && !tok.endsWith("/>")) {
      const p = paraStack[paraStack.length - 1];
      const run = runStack[runStack.length - 1];
      const font = effFont(run);
      const seg: Segment = {
        piece: pieces.length,
        open: /^<w:t\b[^>]*>/.exec(tok)![0],
        raw: decodeXml(m[1] ?? ""),
        conv: "",
        convertible: shouldConvert(font),
        upper: !!font && classifyFont(font).uppercase,
        font,
        run,
      };
      seg.conv = seg.raw;
      if (p) p.segs.push(seg);
      else {
        // w:t ngoài đoạn văn (hiếm): chuyển riêng.
        pieces.push(tok);
        convertSegs([seg]);
        writeSegs([seg], true);
        continue;
      }
    }
    pieces.push(tok);
  }
  pieces.push(xml.slice(last));
  if (!write) return xml;
  // pieces[i] tại chỉ số đã ghi chính là token (<w:rPr…> hoặc <w:r…>)
  for (const fx of fixes) {
    if (fx.insert) pieces[fx.piece] = pieces[fx.piece] + `<w:rPr><w:rFonts w:ascii="${fx.font}" w:hAnsi="${fx.font}" w:cs="${fx.font}"/></w:rPr>`;
    else pieces[fx.piece] = setRunFonts(pieces[fx.piece], fx.font);
  }
  return pieces.join("");
}

/** Đặt phông cho run: chỉ sửa thuộc tính hiện hành (không đụng w:rPrChange); w:rFonts đứng sau w:rStyle theo thứ tự schema. */
function setRunFonts(rPr: string, font: string): string {
  const tag = `<w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:cs="${font}"/>`;
  if (rPr === "<w:rPr/>") return `<w:rPr>${tag}</w:rPr>`;
  const { head, change, tail } = splitRPrChange(rPr);
  const fix = (part: string) => part.replace(/<w:rFonts\b[^>]*?(\/?)>/, (_m, slash: string) => `<w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:cs="${font}"${slash ? "/" : ""}>`);
  if (/<w:rFonts\b/.test(head)) return fix(head) + change + tail;
  if (/<w:rFonts\b/.test(tail)) return head + change + fix(tail);
  const rs = /<w:rStyle\b[^>]*\/>/.exec(head);
  if (rs) return head.slice(0, rs.index + rs[0].length) + tag + head.slice(rs.index + rs[0].length) + change + tail;
  return head.replace(/^<w:rPr>/, () => `<w:rPr>${tag}`) + change + tail;
}

async function loadZip(bytes: Uint8Array) {
  return JSZip.loadAsync(bytes);
}

function docxPartNames(zip: JSZip): string[] {
  const names = Object.keys(zip.files).filter((n) => DOCX_PARTS.test(n));
  const order = (n: string) => (n.includes("document") ? 0 : n.includes("header") ? 1 : n.includes("footer") ? 2 : 3);
  return names.sort((a, b) => order(a) - order(b) || a.localeCompare(b, "en", { numeric: true }));
}

async function docxLegacyInDoc(zip: JSZip): Promise<boolean> {
  return (await fontsUsed(zip)).some((f) => f.kind === "tcvn3" || f.kind === "vni");
}

/** Xem trước đoạn văn của DOCX trước/sau khi chuyển. */
export async function previewDocx(bytes: Uint8Array, enc: LegacyEncoding, opts: Pick<OoxmlConvertOptions, "scope"> = {}): Promise<PreviewRow[]> {
  const zip = await loadZip(bytes);
  const sf = readStyles((await zip.file("word/styles.xml")?.async("string")) ?? null);
  const ctx = { next: 0, enc, mode: opts.scope ?? "auto", legacyInDoc: await docxLegacyInDoc(zip) };
  const rows: PreviewRow[] = [];
  for (const name of docxPartNames(zip)) walkDocxPart(await zip.file(name)!.async("string"), sf, ctx, null, rows);
  return rows.sort((a, b) => a.index - b.index);
}

/**
 * Chuyển chữ trong DOCX (thân, header/footer, chú thích) trên BẢN SAO.
 * Các phần khác giữ nguyên từng byte; chỉ XML có chữ được chuyển mới được ghi lại.
 */
export async function convertDocxText(bytes: Uint8Array, enc: LegacyEncoding, opts: OoxmlConvertOptions = {}): Promise<Uint8Array> {
  const zip = await loadZip(bytes);
  const sf = readStyles((await zip.file("word/styles.xml")?.async("string")) ?? null);
  const ctx = { next: 0, enc, mode: opts.scope ?? "auto", legacyInDoc: await docxLegacyInDoc(zip) };
  const include = opts.include ?? (() => true);
  const replaceFonts = opts.replaceFonts ?? true;
  for (const name of docxPartNames(zip)) {
    const xml = await zip.file(name)!.async("string");
    const out = walkDocxPart(xml, sf, ctx, { include, replaceFonts }, []);
    if (out !== xml) zip.file(name, out);
  }
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

const XLSX_SHARED = "xl/sharedStrings.xml";

function xlsxStringUnits(xml: string): { start: number; end: number; inner: string }[] {
  const out: { start: number; end: number; inner: string }[] = [];
  for (const m of xml.matchAll(/<si>([\s\S]*?)<\/si>|<si\/>/g)) out.push({ start: m.index ?? 0, end: (m.index ?? 0) + m[0].length, inner: m[1] ?? "" });
  return out;
}

function convertTNodes(inner: string, enc: LegacyEncoding): { before: string; after: string; xml: string } {
  let before = "";
  let after = "";
  const xml = inner.replace(/(<t\b[^>]*>)([\s\S]*?)(<\/t>)/g, (_m, open: string, body: string, close: string) => {
    const raw = decodeXml(body);
    const conv = convertLegacy(raw, enc);
    before += raw;
    after += conv;
    return open + (conv === raw ? body : encodeXml(conv.replace(XML_INVALID, ""))) + close;
  });
  return { before, after, xml };
}

/** Xem trước chuỗi trong XLSX (sharedStrings + chuỗi nội dòng). */
export async function previewXlsx(bytes: Uint8Array, enc: LegacyEncoding): Promise<PreviewRow[]> {
  const zip = await loadZip(bytes);
  const rows: PreviewRow[] = [];
  const ss = await zip.file(XLSX_SHARED)?.async("string");
  let idx = 0;
  if (ss) {
    for (const u of xlsxStringUnits(ss)) {
      const r = convertTNodes(u.inner, enc);
      if (r.before) rows.push({ index: idx, before: r.before, after: r.after, changed: r.before !== r.after, suspicious: suspiciousWords(r.after).map((s) => s.word) });
      idx++;
    }
  }
  for (const name of Object.keys(zip.files).filter((n) => /^xl\/worksheets\/sheet\d+\.xml$/.test(n)).sort((a, b) => a.localeCompare(b, "en", { numeric: true }))) {
    const xml = await zip.file(name)!.async("string");
    for (const m of xml.matchAll(/<is>([\s\S]*?)<\/is>/g)) {
      const r = convertTNodes(m[1], enc);
      if (r.before) rows.push({ index: idx, before: r.before, after: r.after, changed: r.before !== r.after, suspicious: suspiciousWords(r.after).map((s) => s.word) });
      idx++;
    }
  }
  return rows;
}

/** Chuyển chữ trong XLSX trên BẢN SAO. Số, công thức, kiểu và mọi phần khác giữ nguyên. */
export async function convertXlsxText(bytes: Uint8Array, enc: LegacyEncoding, opts: OoxmlConvertOptions = {}): Promise<Uint8Array> {
  const zip = await loadZip(bytes);
  const include = opts.include ?? (() => true);
  let idx = 0;
  let allIncluded = true;
  const ss = await zip.file(XLSX_SHARED)?.async("string");
  if (ss) {
    let out = "";
    let last = 0;
    for (const u of xlsxStringUnits(ss)) {
      out += ss.slice(last, u.start);
      const whole = ss.slice(u.start, u.end);
      if (include(idx)) {
        const r = convertTNodes(u.inner, enc);
        // Hàm thay thế: chuỗi dữ liệu có thể chứa "$&", "$'"… (không được hiểu là mẫu thay thế).
        out += whole.replace(u.inner, () => r.xml);
      } else {
        allIncluded = false;
        out += whole;
      }
      last = u.end;
      idx++;
    }
    out += ss.slice(last);
    if (out !== ss) zip.file(XLSX_SHARED, out);
  }
  for (const name of Object.keys(zip.files).filter((n) => /^xl\/worksheets\/sheet\d+\.xml$/.test(n)).sort((a, b) => a.localeCompare(b, "en", { numeric: true }))) {
    const xml = await zip.file(name)!.async("string");
    const out = xml.replace(/<is>([\s\S]*?)<\/is>/g, (whole, inner: string) => {
      const mine = idx++;
      if (!include(mine)) {
        allIncluded = false;
        return whole;
      }
      return `<is>${convertTNodes(inner, enc).xml}</is>`;
    });
    if (out !== xml) zip.file(name, out);
  }
  // Phông của workbook: chỉ thay khi chuyển toàn bộ (tránh làm hỏng hiển thị chuỗi chưa chuyển).
  if ((opts.replaceFonts ?? true) && allIncluded) {
    const styles = await zip.file("xl/styles.xml")?.async("string");
    if (styles) {
      const out = styles.replace(/<name val="([^"]*)"\s*\/>/g, (m, n: string) => {
        const c = classifyFont(n);
        return encodingOfFont(n) === enc && c.suggestion ? `<name val="${c.suggestion}"/>` : m;
      });
      if (out !== styles) zip.file("xl/styles.xml", out);
    }
    if (ss) {
      const cur = await zip.file(XLSX_SHARED)!.async("string");
      const out = cur.replace(/<rFont val="([^"]*)"\s*\/>/g, (m, n: string) => {
        const c = classifyFont(n);
        return encodingOfFont(n) === enc && c.suggestion ? `<rFont val="${c.suggestion}"/>` : m;
      });
      if (out !== cur) zip.file(XLSX_SHARED, out);
    }
  }
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

/** Phông được dùng trong DOCX (run, kiểu, bảng phông). */
export async function fontsUsed(input: Uint8Array | JSZip): Promise<FontInfo[]> {
  const zip = input instanceof Uint8Array ? await loadZip(input) : input;
  const counts = new Map<string, number>();
  const add = (n: string | null) => {
    if (!n || /^\+/.test(n)) return; // phông theme (+mn-lt)
    counts.set(n, (counts.get(n) ?? 0) + 1);
  };
  const names = [...docxPartNames(zip), "word/styles.xml"];
  for (const name of names) {
    const xml = await zip.file(name)?.async("string");
    if (!xml) continue;
    for (const m of xml.matchAll(/<w:rFonts\b[^>]*>/g)) {
      const seen = new Set<string>();
      for (const a of ["w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"]) {
        const v = attr(m[0], a);
        if (v && !seen.has(v)) {
          seen.add(v);
          add(v);
        }
      }
    }
  }
  const ft = await zip.file("word/fontTable.xml")?.async("string");
  if (ft) for (const m of ft.matchAll(/<w:font\s+w:name="([^"]*)"/g)) if (!counts.has(m[1])) counts.set(m[1], 0);
  return [...counts.entries()]
    .map(([name, count]) => ({ ...classifyFont(name), count }))
    .sort((a, b) => b.count - a.count || a.name.localeCompare(b.name));
}

/** Thay tên phông trong mọi phần XML của DOCX (run, kiểu, bảng phông). */
export async function replaceDocxFonts(bytes: Uint8Array, map: Record<string, string>): Promise<Uint8Array> {
  const zip = await loadZip(bytes);
  const keys = Object.keys(map);
  if (!keys.length) return bytes;
  for (const name of Object.keys(zip.files).filter((n) => /^word\/.*\.xml$/.test(n))) {
    const xml = await zip.file(name)!.async("string");
    const out = xml.replace(/(w:(?:ascii|hAnsi|cs|eastAsia|name|val)=")([^"]*)(")/g, (m, a: string, v: string, b: string) => (map[v] !== undefined ? a + map[v] + b : m));
    if (out !== xml) zip.file(name, out);
  }
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

// ---------- Văn bản thuần ----------

export type PlainEncoding = LegacyEncoding | "cp1258";

/**
 * Giải mã bytes văn bản thuần. Thử UTF-8 trước (chữ "rác" TCVN3/VNI thường đã được lưu lại dưới dạng UTF-8);
 * byte đơn của bảng mã cũ hầu như không bao giờ là UTF-8 hợp lệ → khi đó đọc như cp1252 (hoặc cp1258).
 */
export function decodePlain(bytes: Uint8Array, enc: PlainEncoding): string {
  if (bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) return new TextDecoder("utf-8").decode(bytes.subarray(3));
  try {
    return new TextDecoder("utf-8", { fatal: true }).decode(bytes);
  } catch {
    /* không phải UTF-8 */
  }
  if (enc === "cp1258") return new TextDecoder("windows-1258").decode(bytes).normalize("NFC");
  return new TextDecoder("windows-1252").decode(bytes);
}

/** Xem trước theo dòng. */
export function previewPlain(text: string, enc: PlainEncoding): PreviewRow[] {
  const rows: PreviewRow[] = [];
  text.split(/\r?\n/).forEach((line, index) => {
    if (!line.trim()) return;
    const after = enc === "cp1258" ? line : convertLegacy(line, enc);
    rows.push({ index, before: line, after, changed: line !== after, suspicious: suspiciousWords(after).map((s) => s.word) });
  });
  return rows;
}

/** Chuyển văn bản thuần → UTF-8 (có BOM nếu bom=true). Dòng không được chọn giữ nguyên chữ gốc. */
export function convertPlain(bytes: Uint8Array, enc: PlainEncoding, opts: { include?: (line: number) => boolean; bom?: boolean; html?: boolean } = {}): Uint8Array {
  const text = decodePlain(bytes, enc);
  const include = opts.include ?? (() => true);
  const eol = /\r\n/.test(text) ? "\r\n" : "\n";
  let out = text
    .split(/\r?\n/)
    .map((line, i) => (include(i) && enc !== "cp1258" ? convertLegacy(line, enc) : line))
    .join(eol);
  if (opts.html) out = out.replace(/(<meta[^>]*charset=)["']?[\w-]+["']?/i, '$1"utf-8"');
  const body = new TextEncoder().encode(out);
  if (!opts.bom) return body;
  const r = new Uint8Array(body.length + 3);
  r.set([0xef, 0xbb, 0xbf]);
  r.set(body, 3);
  return r;
}
