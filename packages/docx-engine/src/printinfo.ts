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
  endnotes: Record<string, string[]>;
  footnoteFmt: string;
  endnoteFmt: string;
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
  for (const p of xml.matchAll(/<w:p\b[^>]*>([\s\S]*?)<\/w:p>|<w:p\b[^>]*\/>/g)) {
    let t = "";
    for (const m of (p[1] ?? "").matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>|<w:tab\/>|<w:br\/>/g)) t += m[1] !== undefined ? unescapeXml(m[1]) : m[0] === "<w:tab/>" ? "\t" : "\n";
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
export async function readPrintInfo(bytes: Uint8Array): Promise<PrintInfo> {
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
  return {
    numbering: readNumbering(await read("word/numbering.xml")),
    paraNum,
    footnotes: readNotes(await read("word/footnotes.xml"), "footnote"),
    endnotes: readNotes(await read("word/endnotes.xml"), "endnote"),
    footnoteFmt: fmtIn("footnotePr", "decimal"),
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
  // Tham chiếu chú thích → số theo thứ tự xuất hiện (Word đánh số theo vị trí, không theo mã).
  const seq = { fn: 0, en: 0 };
  for (const sp of root.querySelectorAll("span[data-tk-opaque]")) {
    const key = sp.getAttribute("data-tk-opaque") ?? "";
    const m = /^(fn|en):(-?\d+)$/.exec(key);
    if (!m) continue;
    const kind = m[1] as "fn" | "en";
    const n = ++seq[kind];
    const label = formatNumber(n, kind === "fn" ? info.footnoteFmt : info.endnoteFmt);
    sp.replaceWith(`<sup class="dx-noteref" data-note="${kind}:${m[2]}" data-n="${esc(label)}">${esc(label)}</sup>`);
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

/** Khối chú thích cuối trang cho một phần nội dung (in cuối section chứa tham chiếu). */
export function footnotesBlock(html: string, info: PrintInfo): string {
  return noteList(refsIn(html, "fn"), info.footnotes, "dx-footnotes");
}

/** Khối chú thích cuối tài liệu (in sau nội dung cuối cùng). */
export function endnotesBlock(fullHtml: string, info: PrintInfo): string {
  return noteList(refsIn(fullHtml, "en"), info.endnotes, "dx-endnotes");
}

/** CSS cho khối chú thích trong bản in. */
export const NOTES_CSS = `.dx-footnotes,.dx-endnotes{margin-top:12pt;padding-top:4pt;border-top:0.5pt solid #000;width:40%;font-size:9pt}.dx-footnotes .dx-note,.dx-endnotes .dx-note{width:250%;margin:0 0 2pt}.dx-noteref{font-size:70%;vertical-align:super;line-height:0}`;
