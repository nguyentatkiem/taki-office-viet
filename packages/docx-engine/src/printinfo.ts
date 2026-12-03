/**
 * Dữ liệu cho bản PDF / In của tài liệu Word mở từ tệp (DOC-05):
 * - đánh số danh sách theo numbering.xml (numFmt/lvlText/start từng cấp, đếm liên tục theo numId như Word);
 * - chú thích cuối trang (in ở cuối section chứa tham chiếu) và chú thích cuối tài liệu (cuối tài liệu),
 *   đánh số theo footnotePr/endnotePr (mặc định 1, 2, 3 và i, ii, iii).
 * Trình soạn không biểu diễn các phần này; trước đây bản PDF bỏ mất nội dung chú thích và in mọi cấp danh sách là "1.".
 */
import JSZip from "jszip";
import { parse, type HTMLElement } from "node-html-parser";
import { modelSource } from "./fidelity";
import { renderNotesXml, type RenderOptions } from "./hfrender";
import { formatPageNumber, type PageNumberFormat } from "./pagenum";
import { attr, kids, unescapeXml } from "./xmlscan";

export interface ListLevel {
  fmt: string;
  text: string;
  start: number;
}

export interface PrintInfo {
  /** numId → các cấp (0..8). */
  numbering: Record<string, ListLevel[]>;
  /** Mã khối đoạn (B<n>, B<n>.<k>) → đánh số trực tiếp của đoạn gốc. */
  paraNum: Record<string, { numId: string; ilvl: number }>;
  /** Mã chú thích → các đoạn chữ. */
  footnotes: Record<string, string[]>;
  /** Mã chú thích → HTML đầy đủ (định dạng, bảng, ảnh, xuống dòng, đánh số); nhãn là `sup.tk-fnlabel`. */
  footnotesHtml?: Record<string, string>;
  /** Tham chiếu dùng dấu tùy chỉnh (w:customMarkFollows): mã → dấu (chữ ngay sau tham chiếu). Không chiếm số. */
  customMarks?: Record<string, string>;
  endnotes: Record<string, string[]>;
  footnoteFmt: string;
  endnoteFmt: string;
  /** footnotePr/numRestart: đánh số lại mỗi trang / mỗi section / liên tục. */
  footnoteRestart?: "continuous" | "eachSect" | "eachPage";
}

const NOTE_FMTS: Record<string, PageNumberFormat> = { decimal: "decimal", lowerRoman: "lowerRoman", upperRoman: "upperRoman", lowerLetter: "lowerLetter", upperLetter: "upperLetter" };

/** Định dạng một số theo numFmt Word (dạng không hỗ trợ → số thường). */
export function formatNumber(n: number, fmt: string): string {
  if (fmt === "decimalZero") return n < 10 ? `0${n}` : String(n);
  if (fmt === "none") return "";
  return formatPageNumber(n, NOTE_FMTS[fmt] ?? "decimal");
}

function paraTexts(xml: string): string[] {
  const out: string[] = [];
  // Đoạn rỗng tự đóng <w:p/> trước (không gộp với đoạn kế tiếp).
  for (const p of xml.matchAll(/<w:p\b[^>]*\/>|<w:p\b[^>]*[^/]>([\s\S]*?)<\/w:p>|<w:p>([\s\S]*?)<\/w:p>/g)) {
    let t = "";
    for (const m of (p[1] ?? p[2] ?? "").matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>|<w:tab\/>|<w:br\/>/g)) t += m[1] !== undefined ? unescapeXml(m[1]) : m[0] === "<w:tab/>" ? "\t" : "\n";
    out.push(t);
  }
  // Bỏ đoạn trống đầu/cuối (chú thích thường có khoảng trắng sau dấu tham chiếu).
  while (out.length && !out[0].trim()) out.shift();
  while (out.length && !out[out.length - 1].trim()) out.pop();
  return out.map((x) => x.replace(/^\s+/, ""));
}

function readNotes(xml: string, tag: "footnote" | "endnote"): Record<string, string[]> {
  const out: Record<string, string[]> = {};
  for (const m of xml.matchAll(new RegExp(`<w:${tag}\\b([^>]*)>([\\s\\S]*?)</w:${tag}>`, "g"))) {
    const head = `<x${m[1]}>`;
    const type = attr(head, "w:type");
    const id = attr(head, "w:id");
    if (!id || (type && type !== "normal")) continue;
    out[id] = paraTexts(m[2]);
  }
  return out;
}

function readNumbering(xml: string): Record<string, ListLevel[]> {
  const abstract = new Map<string, ListLevel[]>();
  for (const m of xml.matchAll(/<w:abstractNum\b[^>]*>[\s\S]*?<\/w:abstractNum>/g)) {
    const id = attr(m[0], "w:abstractNumId");
    if (!id) continue;
    const levels: ListLevel[] = [];
    for (const l of kids(m[0]).filter((k) => k.name === "w:lvl")) {
      const ilvl = Number(attr(l.xml, "w:ilvl") ?? 0);
      const lk = kids(l.xml);
      const get = (n: string) => attr(lk.find((k) => k.name === n)?.xml ?? "<x/>", "w:val");
      if (ilvl >= 0 && ilvl < 9) levels[ilvl] = { fmt: get("w:numFmt") ?? "decimal", text: get("w:lvlText") ?? `%${ilvl + 1}.`, start: Number(get("w:start") ?? 1) || 0 };
    }
    abstract.set(id, levels);
  }
  const out: Record<string, ListLevel[]> = {};
  for (const m of xml.matchAll(/<w:num\b[^>]*>[\s\S]*?<\/w:num>/g)) {
    const numId = attr(m[0], "w:numId");
    const absId = /<w:abstractNumId w:val="([^"]+)"\/>/.exec(m[0])?.[1];
    if (!numId || !absId) continue;
    const levels = [...(abstract.get(absId) ?? [])];
    for (const o of m[0].matchAll(/<w:lvlOverride\b[^>]*w:ilvl="(\d+)"[^>]*>([\s\S]*?)<\/w:lvlOverride>/g)) {
      const k = Number(o[1]);
      const so = /<w:startOverride w:val="(\d+)"\/>/.exec(o[2])?.[1];
      if (so !== undefined && levels[k]) levels[k] = { ...levels[k], start: Number(so) };
    }
    out[numId] = levels;
  }
  return out;
}

/** Đọc thông tin in từ gói gốc. */
export async function readPrintInfo(bytes: Uint8Array, opts: RenderOptions = {}): Promise<PrintInfo> {
  const zip = await JSZip.loadAsync(bytes);
  const read = async (n: string) => ((await zip.file(n)?.async("string")) as string | undefined) ?? "";
  const doc = await read("word/document.xml");
  const settings = await read("word/settings.xml");
  const paraNum: PrintInfo["paraNum"] = {};
  const model = modelSource(doc);
  if (model) {
    for (const [id, p] of model.paras) {
      if (p === "<w:p/>") continue;
      const pPr = kids(p).find((k) => k.name === "w:pPr")?.xml;
      const numPr = pPr ? kids(pPr).find((k) => k.name === "w:numPr")?.xml : undefined;
      if (!numPr) continue;
      const nk = kids(numPr);
      const numId = attr(nk.find((k) => k.name === "w:numId")?.xml ?? "<x/>", "w:val");
      const ilvl = Number(attr(nk.find((k) => k.name === "w:ilvl")?.xml ?? "<x/>", "w:val") ?? 0) || 0;
      if (numId && numId !== "0") paraNum[id] = { numId, ilvl };
    }
  }
  const fmtIn = (tag: string, def: string) => {
    const pr = new RegExp(`<w:${tag}\\b[^>]*>([\\s\\S]*?)</w:${tag}>`).exec(settings)?.[1] ?? "";
    return /<w:numFmt w:val="([^"]+)"/.exec(pr)?.[1] ?? def;
  };
  const numbering = readNumbering(await read("word/numbering.xml"));
  const fnXml = await read("word/footnotes.xml");
  let footnotesHtml: Record<string, string> | undefined;
  try {
    footnotesHtml = fnXml ? await renderNotesXml(fnXml, zip, "word/footnotes.xml", "footnote", numbering, opts) : undefined;
  } catch {
    footnotesHtml = undefined; // in phần chữ như trước
  }
  // Dấu tùy chỉnh: <w:footnoteReference w:customMarkFollows="1" …/> rồi chữ của dấu trong cùng run.
  const customMarks: Record<string, string> = {};
  for (const m of doc.matchAll(/<w:footnoteReference\b([^>]*)\/>((?:(?!<\/w:r>)[\s\S])*)/g)) {
    const cm = attr(`<x${m[1]}>`, "w:customMarkFollows");
    const id = attr(`<x${m[1]}>`, "w:id");
    if (!id || !(cm === "1" || cm === "true" || cm === "on")) continue;
    customMarks[id] = [...m[2].matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>|<w:sym\b[^>]*w:char="([0-9A-Fa-f]+)"/g)].map((x) => (x[1] !== undefined ? unescapeXml(x[1]) : String.fromCharCode(parseInt(x[2], 16)))).join("");
  }
  return {
    numbering,
    paraNum,
    footnotes: readNotes(fnXml, "footnote"),
    ...(footnotesHtml ? { footnotesHtml } : {}),
    ...(Object.keys(customMarks).length ? { customMarks } : {}),
    endnotes: readNotes(await read("word/endnotes.xml"), "endnote"),
    footnoteFmt: fmtIn("footnotePr", "decimal"),
    footnoteRestart: (() => {
      const pr = /<w:footnotePr\b[^>]*>([\s\S]*?)<\/w:footnotePr>/.exec(settings)?.[1] ?? "";
      const v = /<w:numRestart w:val="([^"]+)"/.exec(pr)?.[1];
      return v === "eachSect" || v === "eachPage" ? v : "continuous";
    })(),
    endnoteFmt: fmtIn("endnotePr", "lowerRoman"),
  };
}

const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
/** Chuỗi CSS trong thuộc tính style (nháy đơn — nháy kép bị thoát thành &quot;). */
const cssString = (s: string) => `'${s.replace(/\\/g, "\\\\").replace(/'/g, "\\'").replace(/[<>&"]/g, "")}'`;
/** Danh sách mới (không có trong tệp gốc): 1. / a. / i. như mặc định của Word. */
const DEFAULT_LEVELS: ListLevel[] = Array.from({ length: 9 }, (_, i) => ({ fmt: ["decimal", "lowerLetter", "lowerRoman"][i % 3], text: `%${i + 1}.`, start: 1 }));

/**
 * HTML trình soạn → HTML in: dấu danh sách số theo Word (list-style-type dạng chuỗi), tham chiếu chú thích
 * thành số mũ có mã `data-note`. Giữ nguyên `data-tk-id` (cần để tách section).
 */
export function applyPrintNumbering(html: string, prefix: string | undefined, info: PrintInfo): string {
  const root = parse(html, { comment: false });
  const counters = new Map<string, number[]>();
  const meta = new Map<HTMLElement, { numId: string; ilvl: number }>();
  const idOf = (el: HTMLElement): string | null => {
    const firstP = el.childNodes.find((c) => (c as HTMLElement).rawTagName?.toLowerCase() === "p") as HTMLElement | undefined;
    const v = el.getAttribute("data-tk-id") ?? firstP?.getAttribute("data-tk-id");
    if (!v || !prefix) return null;
    const first = v.split(",").find((x) => x.startsWith(prefix + "_"));
    return first ? first.slice(prefix.length + 1) : null;
  };
  let autoList = 0;
  const autoIds = new Map<HTMLElement, string>();
  for (const li of root.querySelectorAll("li")) {
    const list = li.parentNode as HTMLElement | null;
    if (!list || (list.rawTagName || "").toLowerCase() !== "ol") continue;
    let depth = 0;
    let top: HTMLElement = list;
    for (let p: HTMLElement | null = list; p && p.rawTagName; p = p.parentNode as HTMLElement | null) {
      if (/^(ol|ul)$/i.test(p.rawTagName)) {
        depth++;
        top = p;
      }
    }
    const id = idOf(li);
    let num: { numId: string; ilvl: number } | undefined = id ? info.paraNum[id] : undefined;
    if (!num) {
      // Mục mới (không có trong tệp gốc): theo mục liền trước cùng danh sách, ngược lại theo danh sách cha.
      const prev = (list.childNodes.filter((c) => (c as HTMLElement).rawTagName?.toLowerCase() === "li") as HTMLElement[]).filter((x) => meta.has(x)).pop();
      const parentLi = list.parentNode as HTMLElement | null;
      if (prev) num = meta.get(prev);
      else if (parentLi && meta.has(parentLi)) num = { numId: meta.get(parentLi)!.numId, ilvl: Math.min(8, meta.get(parentLi)!.ilvl + 1) };
      else {
        if (!autoIds.has(top)) autoIds.set(top, `auto:${autoList++}`);
        num = { numId: autoIds.get(top)!, ilvl: Math.min(8, depth - 1) };
      }
    }
    if (!num) continue;
    meta.set(li, num);
    const levels = info.numbering[num.numId] ?? DEFAULT_LEVELS;
    const lvl = levels[num.ilvl] ?? DEFAULT_LEVELS[num.ilvl] ?? DEFAULT_LEVELS[0];
    if (lvl.fmt === "bullet") continue;
    const c = counters.get(num.numId) ?? [];
    for (let k = num.ilvl + 1; k < 9; k++) c[k] = undefined as unknown as number;
    c[num.ilvl] = (c[num.ilvl] ?? lvl.start - 1) + 1;
    counters.set(num.numId, c);
    const marker = lvl.text.replace(/%([1-9])/g, (_m, d: string) => {
      const k = Number(d) - 1;
      const L = levels[k] ?? DEFAULT_LEVELS[k];
      return formatNumber(c[k] ?? L?.start ?? 1, L?.fmt ?? "decimal");
    });
    const st = li.getAttribute("style");
    li.setAttribute("style", `list-style-type:${cssString(marker + " ")}${st ? ";" + st : ""}`);
  }
  // Tham chiếu chú thích → số theo thứ tự xuất hiện (Word đánh số theo vị trí, không theo mã). Như khi lưu DOCX,
  // một chú thích chỉ có một tham chiếu: bản sao dán thêm bị bỏ (bản in khớp tệp lưu).
  // Tham chiếu dấu tùy chỉnh: nhãn là dấu (chữ ngay sau đã là dấu đó → bỏ chữ trùng), không chiếm số.
  const seq = { fn: 0, en: 0 };
  const seen = new Set<string>();
  for (const sp of root.querySelectorAll("span[data-tk-opaque]")) {
    const key = sp.getAttribute("data-tk-opaque") ?? "";
    const m = /^(fn|en):(-?\d+)$/.exec(key);
    if (!m) continue;
    if (seen.has(key)) {
      sp.remove();
      continue;
    }
    seen.add(key);
    const kind = m[1] as "fn" | "en";
    const custom = kind === "fn" ? info.customMarks?.[m[2]] : undefined;
    let label: string;
    if (custom !== undefined) {
      label = custom || "*";
      const next = sp.nextSibling as unknown as { nodeType: number; rawText: string } | null;
      const raw = esc(custom);
      if (custom && next && next.nodeType === 3 && next.rawText.startsWith(raw)) next.rawText = next.rawText.slice(raw.length);
    } else label = formatNumber(++seq[kind], kind === "fn" ? info.footnoteFmt : info.endnoteFmt);
    sp.replaceWith(`<sup class="dx-noteref" data-note="${kind}:${m[2]}" data-n="${esc(label)}"${custom !== undefined ? ' data-custom="1"' : ""}>${esc(label)}</sup>`);
  }
  return root.toString();
}

function noteList(refs: { id: string; label: string }[], notes: Record<string, string[]>, cls: string): string {
  const items = refs
    .filter((r) => notes[r.id])
    .map((r) => `<div class="dx-note"><sup>${esc(r.label)}</sup> ${notes[r.id].map((t) => esc(t)).join("<br/>")}</div>`)
    .join("");
  return items ? `<div class="${cls}">${items}</div>` : "";
}

const refsIn = (html: string, kind: "fn" | "en") => [...html.matchAll(new RegExp(`data-note="${kind}:(-?\\d+)" data-n="([^"]*)"`, "g"))].map((m) => ({ id: m[1], label: m[2] }));

/** Chú thích cuối trang đặt ở chân trang chứa tham chiếu (Main dựng; xem renderSectionedPdf). */
export interface PageFootnote {
  /** Mã liên kết duy nhất trong bản in (khớp `https://taki.invalid/fn/<id>`). */
  id: string;
  label: string;
  paras: string[];
  /** HTML đầy đủ của chú thích (nhãn là `sup.tk-fnlabel`); thiếu thì in `paras`. */
  html?: string;
  /** Dấu tùy chỉnh: không đánh số lại theo trang. */
  custom?: boolean;
}

/** Tiền tố liên kết đánh dấu vị trí tham chiếu chú thích trong bản PDF tạm (bị gỡ khỏi bản cuối). */
export const FOOTNOTE_LINK = "https://taki.invalid/fn/";

const NOTE_RE = /<sup class="dx-noteref" data-note="fn:(-?\d+)" data-n="([^"]*)"( data-custom="1")?>[^<]*<\/sup>/y;
const A_OPEN = /<a\b[^>]*>/y;
const A_CLOSE = /<\/a\s*>/y;

/**
 * Tham chiếu chú thích cuối trang trong một phần nội dung → liên kết đánh dấu (để Main biết trang của từng tham chiếu)
 * và danh sách chú thích. `restart`: đánh số lại từ 1 trong phần này (numRestart eachSect).
 * `seq` là bộ đếm mã liên kết chung cho cả tài liệu. Tham chiếu nằm trong liên kết của người dùng: đóng liên kết đó
 * trước dấu và mở lại sau (không lồng thẻ <a> — trình duyệt sẽ cắt liên kết).
 */
export function linkFootnotes(html: string, info: PrintInfo, seq: { n: number }, restart = false): { html: string; notes: PageFootnote[] } {
  const notes: PageFootnote[] = [];
  let local = 0;
  const open: string[] = [];
  let out = "";
  let i = 0;
  while (i < html.length) {
    const lt = html.indexOf("<", i);
    if (lt < 0) {
      out += html.slice(i);
      break;
    }
    out += html.slice(i, lt);
    i = lt;
    NOTE_RE.lastIndex = i;
    A_OPEN.lastIndex = i;
    A_CLOSE.lastIndex = i;
    const nm = NOTE_RE.exec(html);
    if (nm) {
      const id = String(seq.n++);
      const custom = !!nm[3];
      const lab = nm[2].replace(/&quot;/g, '"').replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&amp;/g, "&");
      const label = restart && !custom ? formatNumber(++local, info.footnoteFmt) : lab;
      notes.push({ id, label, paras: info.footnotes[nm[1]] ?? [], ...(info.footnotesHtml?.[nm[1]] !== undefined ? { html: info.footnotesHtml[nm[1]] } : {}), ...(custom ? { custom: true } : {}) });
      const mark = `<a class="dx-fnl" href="${FOOTNOTE_LINK}${id}"><sup class="dx-noteref" data-fn="${id}"${custom ? ' data-custom="1"' : ""}>${esc(label)}</sup></a>`;
      out += open.length ? `${"</a>".repeat(open.length)}${mark}${open.join("")}` : mark;
      i += nm[0].length;
      continue;
    }
    const ao = A_OPEN.exec(html);
    if (ao) {
      open.push(ao[0]);
      out += ao[0];
      i += ao[0].length;
      continue;
    }
    const ac = A_CLOSE.exec(html);
    if (ac) {
      open.pop();
      out += ac[0];
      i += ac[0].length;
      continue;
    }
    out += "<";
    i++;
  }
  return { html: out, notes };
}

/** Khối chú thích cuối trang cho một phần nội dung (in cuối section chứa tham chiếu). */
export function footnotesBlock(html: string, info: PrintInfo): string {
  return noteList(refsIn(html, "fn"), info.footnotes, "dx-footnotes");
}

/** Khối chú thích cuối tài liệu (in sau nội dung cuối cùng). */
export function endnotesBlock(fullHtml: string, info: PrintInfo): string {
  return noteList(refsIn(fullHtml, "en"), info.endnotes, "dx-endnotes");
}

/** CSS cho khối chú thích trong bản in. */
export const NOTES_CSS = `a.dx-fnl{color:inherit;text-decoration:none}.dx-footnotes,.dx-endnotes{margin-top:12pt;padding-top:4pt;border-top:0.5pt solid #000;width:40%;font-size:9pt}.dx-footnotes .dx-note,.dx-endnotes .dx-note{width:250%;margin:0 0 2pt}.dx-noteref{font-size:70%;vertical-align:super;line-height:0}`;
