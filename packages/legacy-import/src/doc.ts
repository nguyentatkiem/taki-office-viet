/**
 * Word 97–2003 (.doc/.dot): trích chữ theo bảng mảnh (piece table) — [MS-DOC] FIB, Clx, Pcd, SttbfFfn.
 * Chỉ chuyển được CHỮ và ngắt đoạn (định dạng ký tự/đoạn, ảnh, header/footer không được chuyển).
 */
import { Cfb } from "./cfb";

export class DocError extends Error {}

export type DocBlock = { type: "p"; text: string } | { type: "table"; rows: string[][] };

export interface DocText {
  /** Đoạn văn và bảng theo thứ tự (bảng dựng lại từ dấu kết thúc ô/hàng; ô nhiều đoạn có thể bị tách). */
  blocks: DocBlock[];
  fonts: string[];
  encrypted: boolean;
  macros: boolean;
  /** Số ảnh/đối tượng nhúng bị bỏ qua. */
  objects: number;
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
  const base = { fonts: [] as string[], encrypted, macros, objects: 0, tables: false, extraStories: false };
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

  // Phông chữ (SttbfFfn).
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

  const papx = readTtpRuns(wd, table, pair(13));
  // Tra cứu nhị phân (mảnh theo cp tăng dần; PAPX đã sắp theo fc) — tránh O(ô × mảnh/đoạn).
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
  const isRowEnd = (cp: number): boolean | null => {
    if (!papx) return null;
    const fc = fcOf(cp);
    let lo = 0;
    let hi = papx.length - 1;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      const r = papx[mid];
      if (fc < r.start) hi = mid - 1;
      else if (fc >= r.end) lo = mid + 1;
      else return r.ttp;
    }
    return false;
  };

  // Trường: \x13 mã \x14 kết quả \x15 → giữ kết quả (lồng nhau được).
  const blocks: DocBlock[] = [];
  let buf = "";
  let cellParas: string[] = [];
  let row: string[] = [];
  let rows: string[][] = [];
  let expectedCols: number | null = null;
  const flushTable = () => {
    if (row.length) rows.push(row);
    if (rows.length) blocks.push({ type: "table", rows });
    rows = [];
    row = [];
    cellParas = [];
    expectedCols = null;
  };
  // Trường lồng nhau: ngăn xếp cờ "đang ở phần mã" + bộ đếm số tầng đang ở phần mã (O(1) mỗi ký tự).
  const stack: boolean[] = [];
  let codeDepth = 0;
  const MAX_FIELD_DEPTH = 10_000;
  for (let cp = 0; cp < text.length; cp++) {
    const ch = text[cp];
    const c = ch.charCodeAt(0);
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
      base.objects++;
      continue;
    }
    if (c === 0x07) {
      base.tables = true;
      const cell = [...cellParas, buf].join("\n");
      buf = "";
      cellParas = [];
      // Dấu kết thúc hàng: đoạn có thuộc tính fTtp (đọc từ PAPX); không đọc được thì đoán theo số cột.
      const ttp = isRowEnd(cp);
      if (ttp === true || (ttp === null && cell === "" && row.length > 0 && (expectedCols === null || row.length >= expectedCols))) {
        rows.push(row);
        expectedCols ??= row.length;
        row = [];
      } else row.push(cell);
      continue;
    }
    if (c === 0x0d || c === 0x0c || c === 0x0e) {
      if (row.length > 0 || cellParas.length > 0) {
        cellParas.push(buf);
      } else {
        if (rows.length) flushTable();
        blocks.push({ type: "p", text: buf });
      }
      buf = "";
      continue;
    }
    if (c === 0x0b) buf += "\n";
    else if (c === 0x1e) buf += "\u2011";
    else if (c === 0x1f || c < 0x09 || (c >= 0x10 && c <= 0x1d) || c === 0xfffe || c === 0xffff) continue;
    else buf += ch;
  }
  if (buf) cellParas.push(buf);
  if (rows.length || row.length) flushTable();
  else if (cellParas.length) blocks.push({ type: "p", text: cellParas.join("\n") });
  while (blocks.length && blocks[blocks.length - 1].type === "p" && (blocks[blocks.length - 1] as { text: string }).text === "") blocks.pop();
  return { ...base, blocks };
}

/** Đọc PlcfBtePapx → FKP → các đoạn có sprmPFTtp/sprmPFInnerTtp (đoạn "kết thúc hàng bảng"). null nếu không đọc được. */
function readTtpRuns(wd: Uint8Array, table: Uint8Array, plc: { fc: number; lcb: number }): { start: number; end: number; ttp: boolean }[] | null {
  try {
    if (plc.lcb < 12 || plc.fc + plc.lcb > table.length) return null;
    const tdv = new DataView(table.buffer, table.byteOffset, table.byteLength);
    const n = (plc.lcb - 4) / 8;
    if (!Number.isInteger(n)) return null;
    const runs: { start: number; end: number; ttp: boolean }[] = [];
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
        let ttp = false;
        if (bOff) {
          let q = bOff;
          let cb = wd[fkp + q++];
          let size: number;
          if (cb === 0) {
            cb = wd[fkp + q++];
            size = cb * 2;
          } else size = cb * 2 - 1;
          const endQ = Math.min(q + size, 511);
          q += 2; // istd
          while (q + 2 <= endQ) {
            const op = fdv.getUint16(q, true);
            q += 2;
            const spra = op >> 13;
            let len = [1, 1, 2, 4, 2, 2, -1, 3][spra];
            if (len === -1) len = op === 0xd608 ? fdv.getUint16(q, true) + 1 : wd[fkp + q] + 1;
            if ((op === 0x2417 || op === 0x244b) && wd[fkp + q]) ttp = true;
            q += len;
          }
        }
        if (end > start) runs.push({ start, end, ttp });
        if (runs.length > 500_000) return null; // quá nhiều đoạn: bỏ dựng bảng theo PAPX, đoán theo số cột
      }
    }
    runs.sort((a, b) => a.start - b.start);
    return runs;
  } catch {
    return null;
  }
}
