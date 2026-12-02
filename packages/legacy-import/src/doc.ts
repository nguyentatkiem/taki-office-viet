/**
 * Word 97–2003 (.doc/.dot) → mô hình trung gian: bảng mảnh (piece table), định dạng ký tự (CHPX), đoạn (PAPX), kiểu (STSH),
 * danh sách, bảng (độ rộng cột), ảnh nội dòng PNG/JPEG/DIB (luồng Data) — [MS-DOC].
 * Không chuyển: đầu/chân trang, chú thích, hình vẽ nổi (Office Art), ảnh EMF/WMF.
 */
import { Cfb } from "./cfb";
import { applyChp, applyPap, readInlineImage, readLists, readStyles, type CharProps, type ParaProps } from "./docfmt";
import type { Run } from "./model";

export class DocError extends Error {}

export type DocRunOut = Run | { image: Uint8Array; ext: "png" | "jpg" | "bmp"; widthPx: number; heightPx: number };
export interface DocPara {
  type: "p";
  /** Chữ thuần của đoạn (để tương thích/kiểm thử). */
  text: string;
  runs: DocRunOut[];
  align?: "left" | "center" | "right" | "justify";
  heading?: 1 | 2 | 3 | 4 | 5 | 6;
  list?: { level: number; ordered: boolean };
  indent?: { left?: number; right?: number; firstLine?: number; hanging?: number };
  spacing?: { before?: number; after?: number; line?: number; lineRule?: "auto" | "exact" | "atLeast" };
}
export type DocBlock = DocPara | { type: "table"; rows: DocPara[][][]; colWidthsTw?: number[]; spans?: number[][] };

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
  /** Có header/footer/chú thích không được chuyển. */
  extraStories: boolean;
}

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
  const base = { fonts: [] as string[], encrypted, macros, objects: 0, images: 0, tables: false, extraStories: false };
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
  off = lwOff + cslw * 4;
  const cbRgFcLcb = dv.getUint16(off, true);
  const fcLcb = off + 2;
  const pair = (i: number) => (i < cbRgFcLcb ? { fc: dv.getUint32(fcLcb + i * 8, true), lcb: dv.getUint32(fcLcb + i * 8 + 4, true) } : { fc: 0, lcb: 0 });
  const clx = pair(33);
  const ffn = pair(15);
  base.extraStories = ccpFtn > 0 || ccpHdd > 0;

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
  for (let i = 0; i < n && text.length < ccpText; i++) {
    const fcRaw = tdv.getUint32(pcdOff + i * 8 + 2, true);
    const compressed = (fcRaw & 0x40000000) !== 0;
    const fc = fcRaw & 0x3fffffff;
    const len = Math.max(0, Math.min(cps[i + 1] - cps[i], ccpText - text.length, MAX_CHARS));
    pieces.push({ cp: text.length, len, off: compressed ? fc / 2 : fc, step: compressed ? 1 : 2 });
    if (compressed) {
      const start = fc / 2;
      if (start + len > wd.length) throw new DocError("pieceOutOfRange");
      let s = "";
      for (let k = 0; k < len; k++) {
        const b = wd[start + k];
        s += String.fromCharCode(CP1252[b] ?? b);
      }
      text += s;
    } else {
      if (fc + len * 2 > wd.length) throw new DocError("pieceOutOfRange");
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
  let imageBytes = 0;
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

  // Đoạn đang dựng.
  let runs: DocRunOut[] = [];
  let curText = "";
  let curRun: Run | null = null;
  let paraStartCp = 0;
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
      if (pp.ilfo && pp.ilfo > 0 && pp.ilfo < 2047) para.list = { level: Math.min(pp.ilvl ?? 0, 8), ordered: listOrdered(pp.ilfo, pp.ilvl ?? 0) ?? false };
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
  const flushTable = () => {
    if (row.length) {
      rows.push(row);
      rowEdges.push(null);
    }
    if (rows.length) blocks.push({ type: "table", rows, ...tableGrid(rows, rowEdges) });
    rows = [];
    row = [];
    cellParas = [];
    rowEdges = [];
    expectedCols = null;
  };
  // Trường lồng nhau: ngăn xếp cờ "đang ở phần mã" + bộ đếm số tầng đang ở phần mã (O(1) mỗi ký tự).
  const stack: boolean[] = [];
  let codeDepth = 0;
  const MAX_FIELD_DEPTH = 10_000;
  let istd = 0;
  for (let cp = 0; cp < text.length; cp++) {
    const ch = text[cp];
    const c = ch.charCodeAt(0);
    if (cp === paraStartCp) istd = paraAt(cp)?.istd ?? 0;
    if (c === 0x13) {
      if (stack.length >= MAX_FIELD_DEPTH) throw new DocError("tooManyFields");
      stack.push(true);
      codeDepth++;
      continue;
    }
    if (c === 0x14) {
      if (stack.length && stack[stack.length - 1]) {
        stack[stack.length - 1] = false;
        codeDepth--;
      }
      continue;
    }
    if (c === 0x15) {
      if (stack.length && stack.pop()) codeDepth--;
      continue;
    }
    if (codeDepth > 0) continue;
    if (c === 0x01 || c === 0x08) {
      const chp = c === 0x01 ? chpAt(cp, istd) : null;
      const img = chp?.picLocation !== undefined && dataStream && imageBytes < IMAGE_BUDGET ? readInlineImage(dataStream, chp.picLocation, MAX_IMAGE) : null;
      if (img && imageBytes + img.data.length <= IMAGE_BUDGET) {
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
  if (curText || runs.length) cellParas.push(finishPara(text.length - 1));
  if (rows.length || row.length) flushTable();
  else for (const p of cellParas) blocks.push(p);
  while (blocks.length && blocks[blocks.length - 1].type === "p" && !(blocks[blocks.length - 1] as DocPara).runs.length) blocks.pop();
  return { ...base, blocks };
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
