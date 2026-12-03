/**
 * Word 97–2003 (.doc/.dot) → mô hình trung gian: bảng mảnh (piece table), định dạng ký tự (CHPX), đoạn (PAPX), kiểu (STSH),
 * danh sách, bảng (độ rộng cột), ảnh nội dòng PNG/JPEG/DIB (luồng Data) — [MS-DOC].
 * Phần (PlcfSed/SEPX: khổ giấy, hướng, lề, trang đầu riêng), đầu/chân trang (PlcfHdd: chẵn/lẻ/trang đầu, kế thừa phần
 * trước), chú thích cuối trang/cuối tài liệu (PlcffndRef/Txt, PlcfendRef/Txt), nền ô bảng (SHD), ảnh EMF/WMF (giữ dạng siêu tệp).
 * Không chuyển: hình vẽ nổi (Office Art), hộp chữ, chú thích lề (comment).
 */
import { Cfb } from "./cfb";
import { groupLeaves, readArtShapes, readTextboxes, type ArtRect, type ArtShape } from "./docdraw";
import { applyChp, applyPap, docBlipStore, eachSprm, INFLATE_BUDGET, readInlineImage, readLists, readStyles, type BlipImage, type CharProps, type ListFormat, type ParaProps } from "./docfmt";
import type { CommentMarkRun, FieldRun, FloatAnchor, NoteRefRun, Run } from "./model";
import { GEOM } from "./pptdraw";

export class DocError extends Error {}

export type DocShapeRun = {
  shape: { geom: string; fill?: string; line?: string; lineWidth?: number; flipH?: boolean; flipV?: boolean; rotate?: number; text?: DocPara[]; inset?: [number, number, number, number]; valign?: "top" | "middle" | "bottom"; anchor: FloatAnchor };
};
export type DocRunOut = Run | { image: Uint8Array; ext: "png" | "jpg" | "bmp" | "emf" | "wmf"; widthPx: number; heightPx: number; anchor?: FloatAnchor } | NoteRefRun | FieldRun | DocShapeRun | CommentMarkRun;
export interface DocPara {
  type: "p";
  /** Chữ thuần của đoạn (để tương thích/kiểm thử). */
  text: string;
  runs: DocRunOut[];
  align?: "left" | "center" | "right" | "justify";
  heading?: 1 | 2 | 3 | 4 | 5 | 6;
  list?: { level: number; ordered: boolean; id?: number; format?: Exclude<ListFormat, "bullet"> };
  indent?: { left?: number; right?: number; firstLine?: number; hanging?: number };
  spacing?: { before?: number; after?: number; line?: number; lineRule?: "auto" | "exact" | "atLeast" };
  pageBreakBefore?: boolean;
}
export type DocBlock = DocPara | { type: "table"; rows: DocPara[][][]; colWidthsTw?: number[]; spans?: number[][]; shades?: (string | undefined)[][] };
export type DocHeaderSet = { default?: DocBlock[]; first?: DocBlock[]; even?: DocBlock[] };
export interface DocSection {
  /** Phần gồm các khối blocks[trước đó, blockEnd). */
  blockEnd: number;
  page: { widthTw: number; heightTw: number; landscape: boolean; margin: { top: number; right: number; bottom: number; left: number; header: number; footer: number } };
  titlePage: boolean;
  start: "continuous" | "nextPage" | "evenPage" | "oddPage";
  headers: DocHeaderSet;
  footers: DocHeaderSet;
}

export interface DocText {
  /** Đoạn văn và bảng theo thứ tự (bảng dựng lại từ dấu kết thúc ô/hàng). */
  blocks: DocBlock[];
  fonts: string[];
  encrypted: boolean;
  macros: boolean;
  /** Số ảnh/đối tượng nhúng bị bỏ qua (EMF/WMF, hình vẽ nổi, OLE…). */
  objects: number;
  /** Số ảnh nội dòng đã chuyển. */
  images: number;
  /** Có bảng. */
  tables: boolean;
  /** Có đầu/chân trang hoặc chú thích không chuyển được (cấu trúc hỏng hoặc vượt ngân sách). */
  extraStories: boolean;
  /** Các phần theo thứ tự (luôn ≥ 1 khi đọc được). */
  sections: DocSection[];
  evenAndOdd: boolean;
  footnotes: Map<number, DocPara[]>;
  endnotes: Map<number, DocPara[]>;
  /** Nhận xét theo id (0, 1, …). */
  comments: Map<number, { author: string; initials?: string; paras: DocPara[] }>;
  /** Số hình nổi/hộp chữ/hình khối đã chuyển. */
  drawings: number;
}

/** Ngân sách: số hình nổi (kể cả hình con trong nhóm) và số nhận xét mỗi tệp. */
export const DOC_LIMITS = { drawings: 2000, comments: 10_000, groupDepth: 16, artVisits: 200_000 };

const CP1252: Record<number, number> = {
  0x80: 0x20ac, 0x82: 0x201a, 0x83: 0x0192, 0x84: 0x201e, 0x85: 0x2026, 0x86: 0x2020, 0x87: 0x2021, 0x88: 0x02c6, 0x89: 0x2030, 0x8a: 0x0160, 0x8b: 0x2039, 0x8c: 0x0152, 0x8e: 0x017d,
  0x91: 0x2018, 0x92: 0x2019, 0x93: 0x201c, 0x94: 0x201d, 0x95: 0x2022, 0x96: 0x2013, 0x97: 0x2014, 0x98: 0x02dc, 0x99: 0x2122, 0x9a: 0x0161, 0x9b: 0x203a, 0x9c: 0x0153, 0x9e: 0x017e, 0x9f: 0x0178,
};

const MAX_CHARS = 20 * 1024 * 1024;
/** Tổng dung lượng ảnh nội dòng chuyển sang DOCX. */
const IMAGE_BUDGET = 100 * 1024 * 1024;
const MAX_IMAGE = 20 * 1024 * 1024;

export function readDoc(bytes: Uint8Array, cfb = new Cfb(bytes)): DocText {
  const wd = cfb.read("WordDocument");
  if (!wd || wd.length < 0x200) throw new DocError("noWordDocument");
  const dv = new DataView(wd.buffer, wd.byteOffset, wd.byteLength);
  const ident = dv.getUint16(0, true);
  const nFib = dv.getUint16(2, true);
  // Word 6.0/95 (wIdent 0xA5DC hoặc nFib < 0xC1) có cấu trúc khác — chỉ chuyển được qua LibreOffice.
  if (ident === 0xa5dc || (ident === 0xa5ec && nFib < 0x00c1)) throw new DocError("word95");
  if (ident !== 0xa5ec) throw new DocError("badFib");
  const flags = dv.getUint16(0x0a, true);
  const encrypted = (flags & 0x0100) !== 0;
  const macros = cfb.has("Macros") || cfb.has("_VBA_PROJECT");
  const base = { fonts: [] as string[], encrypted, macros, objects: 0, images: 0, tables: false, extraStories: false, sections: [] as DocSection[], evenAndOdd: false, footnotes: new Map<number, DocPara[]>(), endnotes: new Map<number, DocPara[]>(), comments: new Map<number, { author: string; initials?: string; paras: DocPara[] }>(), drawings: 0 };
  if (encrypted) return { ...base, blocks: [] };
  const tableName = flags & 0x0200 ? "1Table" : "0Table";
  const table = cfb.read(tableName);
  if (!table) throw new DocError("noTable");
  const tdv = new DataView(table.buffer, table.byteOffset, table.byteLength);

  // FibRgW97 → FibRgLw97 → FibRgFcLcb.
  let off = 32;
  const csw = dv.getUint16(off, true);
  off += 2 + csw * 2;
  const cslw = dv.getUint16(off, true);
  const lwOff = off + 2;
  const ccpText = dv.getInt32(lwOff + 3 * 4, true);
  const ccpFtn = dv.getInt32(lwOff + 4 * 4, true);
  const ccpHdd = dv.getInt32(lwOff + 5 * 4, true);
  const lw = (i: number) => (i < cslw ? Math.max(0, dv.getInt32(lwOff + i * 4, true)) : 0);
  const ccpMcr = lw(6);
  const ccpAtn = lw(7);
  const ccpEdn = lw(8);
  const ccpTxbx = lw(9);
  off = lwOff + cslw * 4;
  const cbRgFcLcb = dv.getUint16(off, true);
  const fcLcb = off + 2;
  const pair = (i: number) => (i < cbRgFcLcb ? { fc: dv.getUint32(fcLcb + i * 8, true), lcb: dv.getUint32(fcLcb + i * 8 + 4, true) } : { fc: 0, lcb: 0 });
  const clx = pair(33);
  const ffn = pair(15);
  if (ccpText < 0 || ccpText > MAX_CHARS) throw new DocError("tooLarge");
  // Vị trí bắt đầu các mạch chữ (story) trong không gian CP: chính, chú thích, đầu/chân trang, macro, comment, chú thích cuối.
  const ftnStart = ccpText;
  const hddStart = ftnStart + Math.max(0, ccpFtn);
  const atnStart = hddStart + Math.max(0, ccpHdd) + ccpMcr;
  const ednStart = atnStart + ccpAtn;
  const txbxStart = ednStart + ccpEdn;
  const cpWanted = Math.min(MAX_CHARS, txbxStart + ccpTxbx + 1);

  // Phông chữ (SttbfFfn): chỉ số ftc → tên.
  const ffnNames: string[] = [];
  if (ffn.lcb > 4 && ffn.fc + ffn.lcb <= table.length) {
    try {
      let p = ffn.fc;
      const count = tdv.getUint16(p, true);
      p += 4;
      const end = ffn.fc + ffn.lcb;
      for (let i = 0; i < count && p < end; i++) {
        const cb = table[p] + 1;
        const nameStart = p + 40;
        let name = "";
        for (let q = nameStart; q + 1 < Math.min(p + cb, end); q += 2) {
          const c = tdv.getUint16(q, true);
          if (!c) break;
          name += String.fromCharCode(c);
        }
        ffnNames[i] = name;
        if (name) base.fonts.push(name);
        p += cb;
      }
    } catch {
      /* bảng phông hỏng: bỏ qua */
    }
  }

  // Bảng mảnh.
  if (!clx.lcb || clx.fc + clx.lcb > table.length) throw new DocError("noClx");
  let p = clx.fc;
  const clxEnd = clx.fc + clx.lcb;
  while (p < clxEnd && table[p] === 0x01) p += 3 + tdv.getUint16(p + 1, true);
  if (table[p] !== 0x02) throw new DocError("badClx");
  const lcb = tdv.getUint32(p + 1, true);
  p += 5;
  if (p + lcb > table.length) throw new DocError("badClx");
  const n = (lcb - 4) / 12;
  if (!Number.isInteger(n) || n < 1) throw new DocError("badClx");
  const cps: number[] = [];
  for (let i = 0; i <= n; i++) cps.push(tdv.getInt32(p + i * 4, true));
  const pcdOff = p + (n + 1) * 4;
  let text = "";
  /** Ánh xạ vị trí ký tự → offset trong WordDocument (để tra thuộc tính đoạn). */
  const pieces: { cp: number; len: number; off: number; step: number }[] = [];
  for (let i = 0; i < n && text.length < cpWanted; i++) {
    const fcRaw = tdv.getUint32(pcdOff + i * 8 + 2, true);
    const compressed = (fcRaw & 0x40000000) !== 0;
    const fc = fcRaw & 0x3fffffff;
    const len = Math.max(0, Math.min(cps[i + 1] - cps[i], cpWanted - text.length, MAX_CHARS));
    pieces.push({ cp: text.length, len, off: compressed ? fc / 2 : fc, step: compressed ? 1 : 2 });
    if (compressed) {
      const start = fc / 2;
      if (start + len > wd.length) {
        // Mảnh ngoài phạm vi: lỗi nếu thuộc phần chính; nếu thuộc mạch phụ thì dừng ở đây.
        if (text.length < ccpText) throw new DocError("pieceOutOfRange");
        break;
      }
      let s = "";
      for (let k = 0; k < len; k++) {
        const b = wd[start + k];
        s += String.fromCharCode(CP1252[b] ?? b);
      }
      text += s;
    } else {
      if (fc + len * 2 > wd.length) {
        if (text.length < ccpText) throw new DocError("pieceOutOfRange");
        break;
      }
      let s = "";
      for (let k = 0; k < len; k++) s += String.fromCharCode(dv.getUint16(fc + k * 2, true));
      text += s;
    }
    if (text.length > MAX_CHARS) throw new DocError("tooLarge");
  }

  // Định dạng: kiểu, đoạn (PAPX), ký tự (CHPX), danh sách. Lỗi cấu trúc → bỏ phần định dạng, chữ vẫn chuyển.
  const styles = readStyles(table, pair(1).fc, pair(1).lcb);
  const papx = readPapxRuns(wd, table, pair(13), styles.para);
  const chpx = readChpxRuns(wd, table, pair(12));
  const listOrdered = readLists(table, pair(73), pair(74));
  const dataStream = cfb.read("Data");
  // Ảnh đặt qua kho BStore (Word 2000+/LibreOffice): pib trong hình nội dòng → FBSE trong DggInfo (cặp 50).
  // Hình nổi (ký tự 0x08) trong phần chính: PlcSpaMom (cặp 40) — cp + FSPA 26 byte (spid, khung twip).
  const spa = new Map<number, { spid: number; w: number; h: number; rect: ArtRect; flags: number }>();
  try {
    const sp = pair(40);
    const nSpa = (sp.lcb - 4) / 30;
    if (Number.isInteger(nSpa) && nSpa > 0 && sp.fc + sp.lcb <= table.length) {
      for (let i = 0; i < nSpa && i < 10_000; i++) {
        const q = sp.fc + (nSpa + 1) * 4 + i * 26;
        const rect = { l: tdv.getInt32(q + 4, true), t: tdv.getInt32(q + 8, true), r: tdv.getInt32(q + 12, true), b: tdv.getInt32(q + 16, true) };
        spa.set(tdv.getInt32(sp.fc + i * 4, true), { spid: tdv.getUint32(q, true), w: rect.r - rect.l, h: rect.b - rect.t, rect, flags: tdv.getUint16(q + 20, true) });
      }
    }
  } catch {
    spa.clear();
  }
  const inflate = { left: INFLATE_BUDGET };
  const store = docBlipStore(table, pair(50), wd, { left: IMAGE_BUDGET }, MAX_IMAGE, inflate);
  // Ảnh nội dòng ghi nhớ theo picLocation (nhiều ký tự ảnh trỏ cùng PICF: đọc/giải nén một lần).
  const inlineMemo = new Map<number, (BlipImage & { widthPx: number; heightPx: number }) | null>();
  const inlineAt = (fc: number) => {
    if (!inlineMemo.has(fc)) inlineMemo.set(fc, dataStream ? readInlineImage(dataStream, fc, MAX_IMAGE, store.byPib, store.pibOfSpid, inflate) : null);
    return inlineMemo.get(fc)!;
  };
  let imageBytes = 0;
  // Hình nổi (Office Art của phần chính) + hộp chữ (PlcftxbxTxt).
  const art = spa.size ? readArtShapes(table, pair(50)) : new Map<number, ArtShape>();
  const txbx = ccpTxbx > 0 && art.size ? readTextboxes(table, pair(56), ccpTxbx) : null;
  let drawLeft = DOC_LIMITS.drawings;
  const artVisits = { left: DOC_LIMITS.artVisits };
  let zSeq = 0;
  const txbxMemo = new Map<string, DocPara[]>();
  const shapeText = (sh: ArtShape): DocPara[] | undefined => {
    if (!txbx) return undefined;
    let rg = txbx.bySpid.get(sh.spid);
    if (!rg && sh.lTxid !== undefined && sh.lTxid >>> 16 > 0) rg = txbx.byIndex[(sh.lTxid >>> 16) - 1];
    if (!rg || !(rg[1] > rg[0])) return undefined;
    const key = `${rg[0]}:${rg[1]}`;
    let paras = txbxMemo.get(key);
    if (!paras) {
      try {
        paras = parseRange(txbxStart + rg[0], txbxStart + rg[1], "note").flatMap((bl) => (bl.type === "p" ? [bl] : bl.rows.flat(2)));
      } catch {
        paras = [];
      }
      txbxMemo.set(key, paras);
    }
    return paras.length ? paras : undefined;
  };
  /** OfficeArtCOLORREF → RRGGBB (chỉ RGB; màu hệ thống/bảng màu → không xác định). */
  const artRgb = (v: number | undefined): string | undefined => {
    if (v === undefined || (v >>> 24) & 0x1f) return undefined;
    return [v & 0xff, (v >> 8) & 0xff, (v >> 16) & 0xff].map((x) => x.toString(16).padStart(2, "0")).join("").toUpperCase();
  };
  const TW_MAX = 31680 * 2;
  const clampTw = (v: number) => Math.round(Math.max(-TW_MAX, Math.min(TW_MAX, v)));
  /** FSPA → vị trí nổi: mốc ngang (bx) / dọc (by), kiểu bao chữ (wr, wrk), nằm sau chữ. */
  const anchorOf = (flags: number, r: ArtRect, rot: number, sh?: ArtShape): FloatAnchor | null => {
    let { l, t } = r;
    let w = r.r - r.l;
    let h = r.b - r.t;
    if (!Number.isFinite(w) || !Number.isFinite(h)) return null;
    if (w < 0) [l, w] = [l + w, -w];
    if (h < 0) [t, h] = [t + h, -h];
    // Xoay 45–135°/225–315°: khung lưu đã xoay → đổi rộng/cao quanh tâm.
    if ((rot >= 45 && rot < 135) || (rot >= 225 && rot < 315)) {
      const cx = l + w / 2;
      const cy = t + h / 2;
      [w, h] = [h, w];
      l = cx - w / 2;
      t = cy - h / 2;
    }
    // Mốc vị trí: thuộc tính posrelh/posrelv của hình (Word 2000+, LibreOffice) ưu tiên hơn bx/by của FSPA.
    // 0 lề, 1 trang, 2 cột/đoạn, 3 ký tự/dòng (chỉ có trong posrelh/posrelv; bx/by của FSPA chỉ 0–2).
    const bx = sh?.posRelH !== undefined && sh.posRelH <= 3 ? sh.posRelH : Math.min((flags >> 1) & 3, 2);
    const by = sh?.posRelV !== undefined && sh.posRelV <= 3 ? sh.posRelV : Math.min((flags >> 3) & 3, 2);
    const alignH = (["", "left", "center", "right", "inside", "outside"] as const)[sh?.posH ?? 0] || undefined;
    const alignV = (["", "top", "center", "bottom", "inside", "outside"] as const)[sh?.posV ?? 0] || undefined;
    const wr = (flags >> 5) & 15;
    const wrk = (flags >> 9) & 15;
    const wrap = (["square", "topAndBottom", "square", "none", "tight", "through"] as const)[wr] ?? "square";
    return {
      xTw: clampTw(l),
      yTw: clampTw(t),
      wTw: Math.max(1, Math.min(TW_MAX, Math.round(w))),
      hTw: Math.max(1, Math.min(TW_MAX, Math.round(h))),
      relH: bx === 1 ? "page" : bx === 2 ? "column" : bx === 3 ? "character" : "margin",
      relV: by === 1 ? "page" : by === 2 ? "paragraph" : by === 3 ? "line" : "margin",
      ...(alignH ? { alignH } : {}),
      ...(alignV ? { alignV } : {}),
      wrap,
      ...(wrap === "square" ? { side: (["bothSides", "left", "right", "largest"] as const)[wrk] ?? "bothSides" } : {}),
      ...(wrap === "none" && flags & 0x4000 ? { behind: true } : {}),
      z: zSeq++,
    };
  };
  /** Hình nổi tại ký tự 0x08 → run ảnh nổi / hình vẽ (nhóm: trải phẳng các hình con). null = không chuyển được. */
  const drawShape = (f: { flags: number; rect: ArtRect }, top: ArtShape): DocRunOut[] | null => {
    const leaves = groupLeaves(top, f.rect, drawLeft, artVisits, DOC_LIMITS.groupDepth);
    const outRuns: DocRunOut[] = [];
    for (const { shape: sh, rect: r, pos } of leaves) {
      const rot = sh.rotation !== undefined && Number.isFinite(sh.rotation) ? Math.round((((sh.rotation % 360) + 360) % 360) * 100) / 100 : 0;
      const anchor = anchorOf(f.flags, r, rot, pos);
      if (!anchor) continue;
      if (sh.pib) {
        const bi = store.byPib(sh.pib);
        if (bi && imageBytes + bi.data.length <= IMAGE_BUDGET) {
          imageBytes += bi.data.length;
          outRuns.push({ image: bi.data, ext: bi.ext, widthPx: Math.max(1, Math.min(1600, Math.round(anchor.wTw / 15))), heightPx: Math.max(1, Math.min(2400, Math.round(anchor.hTw / 15))), anchor, ...(rot ? { rotate: rot } : {}), ...(sh.flipH ? { flipH: true } : {}), ...(sh.flipV ? { flipV: true } : {}) });
          base.images++;
        } else base.objects++;
        continue;
      }
      const text = shapeText(sh);
      const isLine = sh.type === 20 || sh.type === 32;
      const geom = sh.type === 202 || sh.type === 75 ? "rect" : isLine ? "line" : (GEOM[sh.type] ?? (text ? "rect" : undefined));
      if (!geom) {
        base.objects++;
        continue;
      }
      const fill = !isLine && (sh.filled ?? true) ? (artRgb(sh.fillColor) ?? "FFFFFF") : undefined;
      const line = (sh.lined ?? true) ? (artRgb(sh.lineColor) ?? "000000") : undefined;
      const lw = sh.lineWidth !== undefined && sh.lineWidth > 0 && sh.lineWidth < 12700 * 100 ? Math.round((sh.lineWidth / 12700) * 100) / 100 : undefined;
      const ins = sh.inset;
      const em = (v: number | undefined, d: number) => (v !== undefined && v >= 0 && v < 914400 * 20 ? v : d);
      outRuns.push({
        shape: {
          geom,
          ...(fill ? { fill } : {}),
          ...(line ? { line } : {}),
          ...(line && lw ? { lineWidth: lw } : {}),
          ...(sh.flipH ? { flipH: true } : {}),
          ...(sh.flipV ? { flipV: true } : {}),
          ...(rot ? { rotate: rot } : {}),
          ...(text ? { text, inset: [em(ins[0], 91440), em(ins[1], 45720), em(ins[2], 91440), em(ins[3], 45720)] as [number, number, number, number], valign: (["top", "middle", "bottom", "top", "middle", "bottom", "top", "bottom", "top", "bottom"] as const)[sh.anchorText ?? 0] ?? "top" } : {}),
          anchor,
        },
      });
    }
    drawLeft -= leaves.length;
    base.drawings += outRuns.length;
    return outRuns.length ? outRuns : null;
  };
  // Tra cứu nhị phân (mảnh theo cp tăng dần; PAPX/CHPX đã sắp theo fc).
  const fcOf = (cp: number): number => {
    let lo = 0;
    let hi = pieces.length - 1;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      const pc = pieces[mid];
      if (cp < pc.cp) hi = mid - 1;
      else if (cp >= pc.cp + pc.len) lo = mid + 1;
      else return pc.off + (cp - pc.cp) * pc.step;
    }
    return -1;
  };
  const runAt = <T extends { start: number; end: number }>(runs: T[] | null, fc: number): T | null => {
    if (!runs) return null;
    let lo = 0;
    let hi = runs.length - 1;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      const r = runs[mid];
      if (fc < r.start) hi = mid - 1;
      else if (fc >= r.end) lo = mid + 1;
      else return r;
    }
    return null;
  };
  const paraAt = (cp: number): ParaProps | null => runAt(papx, fcOf(cp))?.props ?? null;
  const isRowEnd = (cp: number): boolean | null => (papx ? !!paraAt(cp)?.ttp : null);
  const chpCache = new Map<string, CharProps>();
  const chpAt = (cp: number, istd: number): CharProps => {
    const r = runAt(chpx, fcOf(cp));
    const key = `${r ? r.start : -1}:${istd}`;
    let c = chpCache.get(key);
    if (!c) {
      const base = styles.char(istd);
      c = r && r.grpprl ? applyChp(wd, r.grpprl[0], r.grpprl[1], base, (i) => styles.char(i)) : base;
      if (chpCache.size < 100_000) chpCache.set(key, c);
    }
    return c;
  };
  const toRun = (text: string, c: CharProps): Run => ({
    text,
    ...(c.bold ? { bold: true } : {}),
    ...(c.italic ? { italic: true } : {}),
    ...(c.underline ? { underline: true } : {}),
    ...(c.strike ? { strike: true } : {}),
    ...(c.color && c.color !== "000000" ? { color: c.color } : {}),
    ...(c.hps && c.hps >= 2 && c.hps <= 3276 ? { sizePt: c.hps / 2 } : {}),
    ...(c.ftc !== undefined && ffnNames[c.ftc] ? { font: ffnNames[c.ftc] } : {}),
  });
  const runKey = (r: Run) => `${r.bold ? 1 : 0}${r.italic ? 1 : 0}${r.underline ? 1 : 0}${r.strike ? 1 : 0}|${r.color ?? ""}|${r.sizePt ?? ""}|${r.font ?? ""}`;

  /** Ngân sách ký tự cho mọi lần đọc mạch chữ (PlcfHdd/PlcffndTxt hỏng có thể trỏ nhiều lần vào cùng một vùng). */
  let parseBudget = MAX_CHARS * 2;
  const noteRefs = new Map<number, NoteRefRun>();
  /** Nhận xét: dấu phạm vi đặt trước ký tự tại cp (kết thúc trước bắt đầu), dấu tham chiếu tại ký tự 0x05. */
  const cmtAt = new Map<number, CommentMarkRun[]>();
  const cmtRef = new Map<number, number>();
  /** Đọc một mạch chữ [start, end) → khối. Ngoài phạm vi hoặc hết ngân sách → rỗng. */
  const parseRange = (start: number, end: number, story: "main" | "hdr" | "note"): DocBlock[] => {
    end = Math.min(end, text.length);
    if (!(start >= 0 && end > start)) return [];
    if (end - start > parseBudget) {
      base.extraStories = true;
      return [];
    }
    parseBudget -= end - start;
    // Đoạn đang dựng.
    let runs: DocRunOut[] = [];
    let curText = "";
    let curRun: Run | null = null;
    let paraStartCp = start;
    const pushChar = (s: string, c: CharProps) => {
      const r = toRun(s, c);
      if (curRun && runKey(curRun) === runKey(r)) curRun.text += s;
      else {
        curRun = r;
        runs.push(r);
      }
      curText += s;
    };
    const finishPara = (markCp: number): DocPara => {
      const pp = paraAt(markCp) ?? paraAt(paraStartCp);
      const para: DocPara = { type: "p", text: curText, runs: runs.filter((r) => !("text" in r) || r.text) };
      if (pp) {
        const h = styles.heading(pp.istd) ?? (pp.outline !== undefined && pp.outline < 9 ? pp.outline + 1 : undefined);
        if (h && h <= 6) para.heading = h as DocPara["heading"];
        if (pp.align && pp.align !== "left") para.align = pp.align;
        if (pp.pageBreakBefore) para.pageBreakBefore = true;
      const fmt = pp.ilfo && pp.ilfo > 0 && pp.ilfo < 2047 ? listOrdered(pp.ilfo, pp.ilvl ?? 0) : null;
      if (fmt !== null) para.list = { level: Math.min(pp.ilvl ?? 0, 8), ordered: !!fmt && fmt !== "bullet", ...(fmt && fmt !== "bullet" ? { id: pp.ilfo, format: fmt } : {}) };
        else {
          const ind: NonNullable<DocPara["indent"]> = {};
          if (pp.left) ind.left = pp.left;
          if (pp.right) ind.right = pp.right;
          if (pp.firstLine && pp.firstLine > 0) ind.firstLine = pp.firstLine;
          else if (pp.firstLine && pp.firstLine < 0) ind.hanging = -pp.firstLine;
          if (Object.keys(ind).length) para.indent = ind;
        }
        const sp: NonNullable<DocPara["spacing"]> = {};
        if (pp.before) sp.before = pp.before;
        if (pp.after) sp.after = pp.after;
        if (pp.line && pp.line.value > 0 && !(pp.line.rule === "auto" && pp.line.value === 240)) {
          sp.line = pp.line.value;
          sp.lineRule = pp.line.rule;
        }
        if (Object.keys(sp).length) para.spacing = sp;
      }
      runs = [];
      curText = "";
      curRun = null;
      paraStartCp = markCp + 1;
      return para;
    };

    // Trường: \x13 mã \x14 kết quả \x15 → giữ kết quả (lồng nhau được).
    const blocks: DocBlock[] = [];
    let cellParas: DocPara[] = [];
    let row: DocPara[][] = [];
    let rows: DocPara[][][] = [];
    let expectedCols: number | null = null;
    // Mép ô từng hàng (sprmTDefTable) → lưới cột chung + số cột gộp mỗi ô (ô gộp ngang).
    let rowEdges: (number[] | null)[] = [];
    let rowShades: ((string | undefined)[] | null)[] = [];
    const flushTable = () => {
      if (row.length) {
        rows.push(row);
        rowEdges.push(null);
        rowShades.push(null);
      }
      if (rows.length) {
        const shades = rowShades.some((r) => r?.some(Boolean)) && rowShades.length === rows.length ? rowShades.map((r, i) => rows[i].map((_, ci) => r?.[ci])) : undefined;
        blocks.push({ type: "table", rows, ...tableGrid(rows, rowEdges), ...(shades ? { shades } : {}) });
      }
      rows = [];
      row = [];
      cellParas = [];
      rowEdges = [];
      rowShades = [];
      expectedCols = null;
    };
    // Trường lồng nhau: ngăn xếp cờ "đang ở phần mã" + bộ đếm số tầng đang ở phần mã (O(1) mỗi ký tự).
    const stack: boolean[] = [];
    /** Mã trường đang đọc (tầng trên cùng) — nhận PAGE/NUMPAGES ở đầu/chân trang. */
    const codes: string[] = [];
    let codeDepth = 0;
    const MAX_FIELD_DEPTH = 10_000;
    let istd = 0;
    let shapeImageCp = -2;
    for (let cp = start; cp < end; cp++) {
      const ch = text[cp];
      const c = ch.charCodeAt(0);
      if (story === "main" && cmtAt.size) {
        const m = cmtAt.get(cp);
        if (m) {
          for (const x of m) runs.push(x);
          curRun = null;
        }
      }
      if (cp === paraStartCp) istd = paraAt(cp)?.istd ?? 0;
      if (c === 0x13) {
        if (stack.length >= MAX_FIELD_DEPTH) throw new DocError("tooManyFields");
        stack.push(true);
        codes.push("");
        codeDepth++;
        continue;
      }
      if (c === 0x14) {
        if (stack.length && stack[stack.length - 1]) {
          const code = codes[codes.length - 1].trim().toUpperCase();
          const field = story === "hdr" && codeDepth === 1 ? (/^PAGE\b/.test(code) ? "page" : /^(NUMPAGES|SECTIONPAGES)\b/.test(code) ? "numpages" : null) : null;
          if (field) {
            // Trường số trang ở đầu/chân trang: thay kết quả lưu sẵn bằng trường thật (kết quả bị bỏ qua như phần mã).
            runs.push({ field });
            curRun = null;
            continue;
          }
          stack[stack.length - 1] = false;
          codeDepth--;
        }
        continue;
      }
      if (c === 0x15) {
        codes.pop();
        if (stack.length && stack.pop()) codeDepth--;
        continue;
      }
      if (codeDepth > 0) {
        const top = codes.length - 1;
        if (stack[top] && codes[top].length < 64) codes[top] += ch;
        continue;
      }
      if (c === 0x02 && story === "main") {
        // Dấu chú thích tự đánh số (PlcffndRef/PlcfendRef trỏ đúng vị trí này).
        const fn = noteRefs.get(cp);
        if (fn) {
          runs.push(fn);
          curRun = null;
          continue;
        }
      }
      if (c === 0x08 && story === "main" && drawLeft > 0) {
        // Hình nổi: ảnh/hộp chữ/hình khối neo tại đoạn (vị trí, bao chữ theo FSPA).
        const f = spa.get(cp);
        const sh = f ? art.get(f.spid) : undefined;
        // Hình "như ký tự" (LibreOffice: \x13 SHAPE \x14 \x08 \x01 \x15, mốc ký tự/dòng) → giữ đường ảnh nội dòng.
        const inShapeField = codes.length > 0 && !stack[stack.length - 1] && /^SHAPE\b/i.test(codes[codes.length - 1].trim());
        const asChar = inShapeField || text[cp + 1] === "\x01" || (sh?.posRelH === 3 && sh?.posRelV === 3);
        const drawn = f && sh && !asChar ? drawShape(f, sh) : null;
        if (drawn) {
          for (const r of drawn) runs.push(r);
          curRun = null;
          shapeImageCp = cp;
          continue;
        }
      }
      if (c === 0x05 && story === "main") {
        const id = cmtRef.get(cp);
        if (id !== undefined) {
          runs.push({ comment: id, mark: "ref" });
          curRun = null;
          continue;
        }
      }
      if (c === 0x01 || c === 0x08) {
        // Trường SHAPE: "\x08\x01" — ảnh nội dòng 0x01 chỉ là bản dự phòng của hình 0x08 vừa chuyển.
        if (c === 0x01 && shapeImageCp === cp - 1) continue;
        const chp = c === 0x01 ? chpAt(cp, istd) : null;
        let img = chp?.picLocation !== undefined && dataStream && imageBytes < IMAGE_BUDGET ? inlineAt(chp.picLocation) : null;
        if (c === 0x08 && story === "main" && imageBytes < IMAGE_BUDGET) {
          // Ảnh nổi: đặt nội dòng tại điểm neo, giữ kích thước khung (hình vẽ không phải ảnh thì vẫn bỏ).
          const f = spa.get(cp);
          const pib = f ? store.pibOfSpid(f.spid) : undefined;
          const bi = pib ? store.byPib(pib) : null;
          if (bi && f) img = { ...bi, widthPx: Math.max(1, Math.round(Math.abs(f.w) / 15)), heightPx: Math.max(1, Math.round(Math.abs(f.h) / 15)) };
        }
        if (img && imageBytes + img.data.length <= IMAGE_BUDGET) {
          if (c === 0x08) shapeImageCp = cp;
          imageBytes += img.data.length;
          runs.push({ image: img.data, ext: img.ext, widthPx: Math.min(img.widthPx, 1600), heightPx: Math.min(img.heightPx, 2400) });
          curRun = null;
          base.images++;
        } else base.objects++;
        continue;
      }
      if (c === 0x07) {
        base.tables = true;
        // Dấu kết thúc hàng: đoạn có thuộc tính fTtp (đọc từ PAPX); không đọc được thì đoán theo số cột.
        const ttp = isRowEnd(cp);
        const cellEmpty = !curText && !runs.length && !cellParas.length;
        const para = finishPara(cp);
        if (ttp === true || (ttp === null && cellEmpty && row.length > 0 && (expectedCols === null || row.length >= expectedCols))) {
          const edges = ttp === true ? paraAt(cp)?.colEdges : undefined;
          rowEdges.push(edges && edges.length === row.length + 1 && edges.every((e, i) => i === 0 || (e > edges[i - 1] && e - edges[i - 1] < 31680)) ? edges : null);
          rowShades.push(ttp === true ? (paraAt(cp)?.cellShades ?? null) : null);
          rows.push(row);
          expectedCols ??= row.length;
          row = [];
          cellParas = [];
        } else {
          row.push([...cellParas, para]);
          cellParas = [];
        }
        continue;
      }
      if (c === 0x0d || c === 0x0c || c === 0x0e) {
        const para = finishPara(cp);
        if (row.length > 0 || cellParas.length > 0 || (paraAt(cp)?.inTable && rows.length + row.length > 0)) cellParas.push(para);
        else {
          if (rows.length) flushTable();
          blocks.push(para);
        }
        continue;
      }
      const chp = chpAt(cp, istd);
      if (chp.hidden) continue;
      if (c === 0x0b) pushChar("\n", chp);
      else if (c === 0x1e) pushChar("\u2011", chp);
      else if (c === 0x1f || c < 0x09 || (c >= 0x10 && c <= 0x1d) || c === 0xfffe || c === 0xffff) continue;
      else pushChar(ch, chp);
    }
    if (curText || runs.length) cellParas.push(finishPara(end - 1));
    if (rows.length || row.length) flushTable();
    else for (const p of cellParas) blocks.push(p);
    while (blocks.length && blocks[blocks.length - 1].type === "p" && !(blocks[blocks.length - 1] as DocPara).runs.length) blocks.pop();
    return blocks;
  };

  // Chú thích: PLC tham chiếu (cp trong phần chính, FRD 2 byte) + PLC nội dung (cp tương đối trong mạch chú thích).
  const readNotes = (refPair: { fc: number; lcb: number }, txtPair: { fc: number; lcb: number }, storyStart: number, storyLen: number, endnote: boolean, into: Map<number, DocPara[]>) => {
    try {
      if (refPair.lcb < 6 || txtPair.lcb < 8 || refPair.fc + refPair.lcb > table.length || txtPair.fc + txtPair.lcb > table.length) return;
      const nRef = (refPair.lcb - 4) / 6;
      const nTxt = txtPair.lcb / 4 - 1;
      if (!Number.isInteger(nRef) || !Number.isInteger(nTxt) || nTxt < nRef) return;
      for (let i = 0; i < nRef && i < 10_000; i++) {
        const cp = tdv.getInt32(refPair.fc + i * 4, true);
        const auto = tdv.getInt16(refPair.fc + (nRef + 1) * 4 + i * 2, true);
        const a = tdv.getInt32(txtPair.fc + i * 4, true);
        const b = tdv.getInt32(txtPair.fc + (i + 1) * 4, true);
        if (cp < 0 || cp >= ccpText || auto === 0 || !(a >= 0 && b > a && b <= storyLen)) continue;
        // Mỗi chú thích đọc riêng: lỗi ở một chú thích không làm mất các chú thích sau; dấu tham chiếu chỉ ghi khi đọc được nội dung.
        let paras: DocPara[];
        try {
          paras = parseRange(storyStart + a, storyStart + b, "note").flatMap((bl) => (bl.type === "p" ? [bl] : bl.rows.flat(2)));
        } catch {
          base.extraStories = true;
          continue;
        }
        // Sau dấu chú thích thường có tab/khoảng trắng: bộ ghi tự thêm dấu, nên bỏ khoảng trắng đầu.
        const r0 = paras[0]?.runs[0];
        if (r0 && "text" in r0) r0.text = r0.text.replace(/^[\t ]+/, "");
        const id = into.size + 1;
        into.set(id, paras.length ? paras : [{ type: "p", text: "", runs: [] }]);
        noteRefs.set(cp, endnote ? { noteRef: id, endnote: true } : { noteRef: id });
      }
    } catch {
      base.extraStories = true;
    }
  };
  if (ccpFtn > 0) readNotes(pair(2), pair(3), ftnStart, ccpFtn, false, base.footnotes);
  if (ccpEdn > 0) readNotes(pair(46), pair(47), ednStart, ccpEdn, true, base.endnotes);
  if ((ccpFtn > 0 && !base.footnotes.size) || (ccpEdn > 0 && !base.endnotes.size)) base.extraStories = true;

  // Nhận xét: PlcfandRef (cp + ATRDPre10 30 byte: chữ viết tắt, ibst → GrpXstAtnOwners, lTagBkmk), PlcfandTxt (mạch nhận xét),
  // phạm vi: SttbfAtnBkmk (ATNBE.lTag) → PlcfAtnBkf (cp đầu, ibkl) → PlcfAtnBkl (cp cuối).
  if (ccpAtn > 0) {
    try {
      const ref = pair(4);
      const txt = pair(5);
      const n = (ref.lcb - 4) / 34;
      const nTxt = txt.lcb / 4 - 1;
      if (Number.isInteger(n) && n > 0 && Number.isInteger(nTxt) && nTxt >= n && ref.fc + ref.lcb <= table.length && txt.fc + txt.lcb <= table.length) {
        const owners: string[] = [];
        const own = pair(36);
        if (own.fc + own.lcb <= table.length) {
          for (let q = own.fc; q + 2 <= own.fc + own.lcb && owners.length < DOC_LIMITS.comments; ) {
            const cch = tdv.getUint16(q, true);
            if (q + 2 + cch * 2 > own.fc + own.lcb) break;
            let name = "";
            for (let k = 0; k < cch; k++) name += String.fromCharCode(tdv.getUint16(q + 2 + k * 2, true));
            owners.push(name);
            q += 2 + cch * 2;
          }
        }
        const tagToBk = new Map<number, number>();
        const sttb = pair(37);
        if (sttb.lcb >= 6 && sttb.fc + sttb.lcb <= table.length && tdv.getUint16(sttb.fc, true) === 0xffff) {
          const cData = tdv.getUint16(sttb.fc + 2, true);
          const cbExtra = tdv.getUint16(sttb.fc + 4, true);
          let q = sttb.fc + 6;
          for (let k = 0; k < cData && k < DOC_LIMITS.comments; k++) {
            if (q + 2 > sttb.fc + sttb.lcb) break;
            q += 2 + tdv.getUint16(q, true) * 2;
            if (q + cbExtra > sttb.fc + sttb.lcb) break;
            if (cbExtra >= 6 && !tagToBk.has(tdv.getInt32(q + 2, true))) tagToBk.set(tdv.getInt32(q + 2, true), k);
            q += cbExtra;
          }
        }
        const bkf = pair(42);
        const bkl = pair(43);
        const nBkf = (bkf.lcb - 4) / 8;
        const nBkl = bkl.lcb / 4 - 1;
        const bkOk = Number.isInteger(nBkf) && nBkf > 0 && Number.isInteger(nBkl) && nBkl > 0 && bkf.fc + bkf.lcb <= table.length && bkl.fc + bkl.lcb <= table.length;
        const marks = (cp: number, m: CommentMarkRun) => {
          const list = cmtAt.get(cp) ?? [];
          cmtAt.set(cp, list);
          if (m.mark === "end") list.unshift(m);
          else list.push(m);
        };
        for (let i = 0; i < n && i < DOC_LIMITS.comments; i++) {
          const cp = tdv.getInt32(ref.fc + i * 4, true);
          const a = tdv.getInt32(txt.fc + i * 4, true);
          const b = tdv.getInt32(txt.fc + (i + 1) * 4, true);
          if (cp < 0 || cp >= ccpText || cmtRef.has(cp) || !(a >= 0 && b > a && b <= ccpAtn)) continue;
          const q = ref.fc + (n + 1) * 4 + i * 30;
          const il = Math.min(tdv.getUint16(q, true), 9);
          let initials = "";
          for (let k = 0; k < il; k++) initials += String.fromCharCode(tdv.getUint16(q + 2 + k * 2, true));
          const ibst = tdv.getUint16(q + 20, true);
          const lTag = tdv.getInt32(q + 26, true);
          let paras: DocPara[];
          try {
            paras = parseRange(atnStart + a, atnStart + b, "note").flatMap((bl) => (bl.type === "p" ? [bl] : bl.rows.flat(2)));
          } catch {
            base.extraStories = true;
            continue;
          }
          const id = base.comments.size;
          const author = (owners[ibst] ?? "").replace(/\0/g, "").trim();
          initials = initials.replace(/\0/g, "").trim();
          base.comments.set(id, { author, ...(initials ? { initials } : {}), paras: paras.length ? paras : [{ type: "p", text: "", runs: [] }] });
          cmtRef.set(cp, id);
          const k = lTag !== -1 && bkOk ? tagToBk.get(lTag) : undefined;
          if (k !== undefined && k < nBkf) {
            const s0 = tdv.getInt32(bkf.fc + k * 4, true);
            const ibkl = tdv.getUint16(bkf.fc + (nBkf + 1) * 4 + k * 4, true);
            const e0 = ibkl < nBkl ? tdv.getInt32(bkl.fc + ibkl * 4, true) : -1;
            // Phạm vi hợp lệ: trong phần chính, không rỗng, kết thúc không sau dấu tham chiếu.
            if (s0 >= 0 && e0 > s0 && e0 <= cp) {
              marks(s0, { comment: id, mark: "start" });
              marks(e0, { comment: id, mark: "end" });
            }
          }
        }
      }
    } catch {
      base.extraStories = true;
    }
  }

  // Phần: PlcfSed (cp + SED 12 byte: fcSepx tại byte 2) → SEPX trong WordDocument (cb 2 byte + grpprl).
  const sedPlc = pair(6);
  const secs: { cpEnd: number; sepx: number }[] = [];
  try {
    const ns = (sedPlc.lcb - 4) / 16;
    if (Number.isInteger(ns) && ns >= 1 && sedPlc.fc + sedPlc.lcb <= table.length) {
      let prev = 0;
      for (let i = 0; i < ns && i < 1000; i++) {
        const cpEnd = tdv.getInt32(sedPlc.fc + (i + 1) * 4, true);
        if (cpEnd <= prev || prev >= ccpText) break;
        secs.push({ cpEnd: Math.min(cpEnd, ccpText), sepx: tdv.getUint32(sedPlc.fc + (ns + 1) * 4 + i * 12 + 2, true) });
        prev = cpEnd;
      }
    }
  } catch {
    secs.length = 0;
  }
  if (!secs.length || secs[secs.length - 1].cpEnd < ccpText) secs.push({ cpEnd: ccpText, sepx: 0xffffffff });
  // Đầu/chân trang: PlcfHdd — 6 mạch phân cách, rồi mỗi phần 6 mạch: chẵn-đầu, lẻ-đầu, chẵn-chân, lẻ-chân, đầu trang 1, chân trang 1.
  const hddPlc = pair(11);
  const hdd: number[] = [];
  if (ccpHdd > 0 && hddPlc.lcb >= 8 && hddPlc.fc + hddPlc.lcb <= table.length && hddPlc.lcb % 4 === 0) {
    for (let i = 0; i < Math.min(hddPlc.lcb / 4, 6 + 6 * 1000 + 2); i++) hdd.push(tdv.getInt32(hddPlc.fc + i * 4, true));
  }
  const hddMemo = new Map<string, DocBlock[]>();
  const story = (k: number): DocBlock[] | null | undefined => {
    // undefined = không có (kế thừa phần trước); null = PLC không đủ.
    if (k + 1 >= hdd.length) return null;
    const a = hdd[k];
    const b = hdd[k + 1];
    if (!(a >= 0 && b >= a && b <= ccpHdd)) return null;
    if (b === a) return undefined;
    const key = `${a}:${b}`;
    let bl = hddMemo.get(key);
    if (!bl) {
      bl = parseRange(hddStart + a, hddStart + b, "hdr");
      hddMemo.set(key, bl);
    }
    return bl;
  };
  try {
    const dop = pair(31);
    if (dop.lcb >= 2 && dop.fc + 2 <= table.length) base.evenAndOdd = (table[dop.fc] & 1) === 1;
  } catch {
    /* Dop hỏng */
  }
  const blocks: DocBlock[] = [];
  let secStart = 0;
  let hddMissing = false;
  secs.forEach((sec, si) => {
    for (const b of parseRange(secStart, sec.cpEnd, "main")) blocks.push(b); // không dùng push(...mảng lớn): RangeError
    secStart = sec.cpEnd;
    const sep = readSepx(wd, sec.sepx);
    // Chỉ ghi mạch phần này tự định nghĩa; mạch rỗng = kế thừa phần trước — để OOXML tự kế thừa
    // (không chép lại cùng nội dung/ảnh cho mỗi phần: N phần × ảnh lớn trong đầu trang làm phình tệp).
    const pick = (k: number): DocBlock[] | undefined => {
      const v = story(6 + si * 6 + k);
      if (v === null) {
        if (ccpHdd > 0) hddMissing = true;
        return undefined;
      }
      return v;
    };
    const set = (h: DocHeaderSet): DocHeaderSet => Object.fromEntries(Object.entries(h).filter(([, v]) => v)) as DocHeaderSet;
    base.sections.push({ blockEnd: blocks.length, ...sep, headers: set({ even: pick(0), default: pick(1), first: pick(4) }), footers: set({ even: pick(2), default: pick(3), first: pick(5) }) });
  });
  if (hddMissing) base.extraStories = true;
  // Bỏ đoạn rỗng ở cuối phần cuối (như trước).
  while (blocks.length && blocks[blocks.length - 1].type === "p" && !(blocks[blocks.length - 1] as DocPara).runs.length) blocks.pop();
  for (const s of base.sections) s.blockEnd = Math.min(s.blockEnd, blocks.length);
  return { ...base, blocks };
}

/** SEPX → khổ giấy, lề, trang đầu riêng, kiểu ngắt phần ([MS-DOC] Sprm nhóm S). Mặc định theo SEP. */
function readSepx(wd: Uint8Array, fc: number): Omit<DocSection, "blockEnd" | "headers" | "footers"> {
  const s = { widthTw: 12240, heightTw: 15840, orient: 1, left: 1800, right: 1800, top: 1440, bottom: 1440, header: 720, footer: 720, titlePage: false, bkc: 2 };
  if (fc !== 0xffffffff && fc + 2 <= wd.length) {
    const cb = wd[fc] | (wd[fc + 1] << 8);
    const i16 = (q: number) => ((wd[q] | (wd[q + 1] << 8)) << 16) >> 16;
    const u16 = (q: number) => wd[q] | (wd[q + 1] << 8);
    eachSprm(wd, fc + 2, Math.min(wd.length, fc + 2 + cb), (op, q) => {
      switch (op) {
        case 0xb01f: s.widthTw = u16(q); break;
        case 0xb020: s.heightTw = u16(q); break;
        case 0x301d: s.orient = wd[q]; break;
        case 0xb021: s.left = u16(q); break;
        case 0xb022: s.right = u16(q); break;
        case 0x9023: s.top = Math.abs(i16(q)); break;
        case 0x9024: s.bottom = Math.abs(i16(q)); break;
        case 0xb017: s.header = u16(q); break;
        case 0xb018: s.footer = u16(q); break;
        case 0x300a: s.titlePage = wd[q] !== 0; break;
        case 0x3009: s.bkc = wd[q]; break;
      }
    });
  }
  const tw = (v: number, lo: number, hi: number, d: number) => (Number.isFinite(v) && v >= lo && v <= hi ? v : d);
  const widthTw = tw(s.widthTw, 1440, 31680, 12240);
  const heightTw = tw(s.heightTw, 1440, 31680, 15840);
  const m = (v: number, d: number) => tw(v, 0, 15840, d);
  return {
    page: { widthTw, heightTw, landscape: s.orient === 2 || widthTw > heightTw, margin: { top: m(s.top, 1440), right: m(s.right, 1800), bottom: m(s.bottom, 1440), left: m(s.left, 1800), header: m(s.header, 720), footer: m(s.footer, 720) } },
    titlePage: s.titlePage,
    start: (["continuous", "nextPage", "nextPage", "evenPage", "oddPage"] as const)[s.bkc] ?? "nextPage",
  };
}

/** Đọc PlcfBtePapx → FKP → thuộc tính từng đoạn (kiểu + sprm). null nếu không đọc được. */
function readPapxRuns(wd: Uint8Array, table: Uint8Array, plc: { fc: number; lcb: number }, styleOf: (istd: number) => ParaProps): { start: number; end: number; props: ParaProps }[] | null {
  try {
    if (plc.lcb < 12 || plc.fc + plc.lcb > table.length) return null;
    const tdv = new DataView(table.buffer, table.byteOffset, table.byteLength);
    const n = (plc.lcb - 4) / 8;
    if (!Number.isInteger(n)) return null;
    const runs: { start: number; end: number; props: ParaProps }[] = [];
    const seenPages = new Set<number>();
    for (let i = 0; i < n && i < 100000; i++) {
      const pn = tdv.getUint32(plc.fc + (n + 1) * 4 + i * 4, true) & 0x3fffff;
      if (seenPages.has(pn)) continue; // cùng một FKP được trỏ nhiều lần: chỉ đọc một lần
      seenPages.add(pn);
      const fkp = pn * 512;
      if (fkp + 512 > wd.length) return null;
      const fdv = new DataView(wd.buffer, wd.byteOffset + fkp, 512);
      const crun = Math.min(wd[fkp + 511], 0x1d);
      for (let k = 0; k < crun; k++) {
        const start = fdv.getUint32(k * 4, true);
        const end = fdv.getUint32((k + 1) * 4, true);
        const bOff = wd[fkp + (crun + 1) * 4 + k * 13] * 2;
        let props: ParaProps = styleOf(0);
        if (bOff) {
          let q = bOff;
          let cb = wd[fkp + q++];
          let size: number;
          if (cb === 0) {
            cb = wd[fkp + q++];
            size = cb * 2;
          } else size = cb * 2 - 1;
          const endQ = Math.min(q + size, 511);
          if (q + 2 <= endQ) {
            const istd = fdv.getUint16(q, true);
            props = applyPap(wd, fkp + q + 2, fkp + endQ, styleOf(istd));
          }
        }
        if (end > start) runs.push({ start, end, props });
        if (runs.length > 500_000) return null; // quá nhiều đoạn: bỏ định dạng đoạn
      }
    }
    runs.sort((a, b) => a.start - b.start);
    return runs;
  } catch {
    return null;
  }
}

/** Đọc PlcfBteChpx → FKP → vùng grpprl của từng đoạn ký tự. null nếu không đọc được. */
function readChpxRuns(wd: Uint8Array, table: Uint8Array, plc: { fc: number; lcb: number }): { start: number; end: number; grpprl: [number, number] | null }[] | null {
  try {
    if (plc.lcb < 12 || plc.fc + plc.lcb > table.length) return null;
    const tdv = new DataView(table.buffer, table.byteOffset, table.byteLength);
    const n = (plc.lcb - 4) / 8;
    if (!Number.isInteger(n)) return null;
    const runs: { start: number; end: number; grpprl: [number, number] | null }[] = [];
    const seenPages = new Set<number>();
    for (let i = 0; i < n && i < 100000; i++) {
      const pn = tdv.getUint32(plc.fc + (n + 1) * 4 + i * 4, true) & 0x3fffff;
      if (seenPages.has(pn)) continue;
      seenPages.add(pn);
      const fkp = pn * 512;
      if (fkp + 512 > wd.length) return null;
      const fdv = new DataView(wd.buffer, wd.byteOffset + fkp, 512);
      const crun = Math.min(wd[fkp + 511], 0x65);
      for (let k = 0; k < crun; k++) {
        const start = fdv.getUint32(k * 4, true);
        const end = fdv.getUint32((k + 1) * 4, true);
        const bOff = wd[fkp + (crun + 1) * 4 + k] * 2;
        let grpprl: [number, number] | null = null;
        if (bOff && bOff < 511) {
          const cb = wd[fkp + bOff];
          if (bOff + 1 + cb <= 511) grpprl = [fkp + bOff + 1, fkp + bOff + 1 + cb];
        }
        if (end > start) runs.push({ start, end, grpprl });
        if (runs.length > 1_000_000) return null;
      }
    }
    runs.sort((a, b) => a.start - b.start);
    return runs;
  } catch {
    return null;
  }
}

/**
 * Lưới cột chung từ mép ô của các hàng: hợp các mép (gộp mép cách nhau < 30 twip), tối đa 63 cột.
 * Ô trải qua nhiều cột lưới → colSpan. Hàng thiếu mép hoặc lưới không hợp lệ → bỏ (chia đều như cũ).
 */
export function tableGrid(rows: unknown[][], rowEdges: (number[] | null)[]): { colWidthsTw?: number[]; spans?: number[][] } {
  if (!rows.length || rowEdges.length !== rows.length || rowEdges.some((e) => !e)) return {};
  const all = [...new Set(rowEdges.flatMap((e) => e!))].sort((a, b) => a - b);
  const grid: number[] = [];
  for (const e of all) if (!grid.length || e - grid[grid.length - 1] >= 30) grid.push(e);
  if (grid.length < 2 || grid.length > 64) return {};
  const idx = (e: number) => {
    let best = 0;
    for (let i = 1; i < grid.length; i++) if (Math.abs(grid[i] - e) < Math.abs(grid[best] - e)) best = i;
    return best;
  };
  const spans: number[][] = [];
  for (const edges of rowEdges) {
    const s: number[] = [];
    for (let i = 1; i < edges!.length; i++) s.push(Math.max(1, idx(edges![i]) - idx(edges![i - 1])));
    spans.push(s);
  }
  const colWidthsTw = grid.slice(1).map((e, i) => e - grid[i]);
  // Mọi hàng phải phủ cùng số cột lưới; nếu không, chỉ giữ độ rộng khi không có gộp.
  const widths = spans.map((s) => s.reduce((a, x) => a + x, 0));
  if (widths.some((w) => w !== colWidthsTw.length)) return {};
  return spans.some((s) => s.some((x) => x > 1)) ? { colWidthsTw, spans } : { colWidthsTw };
}
