/**
 * Excel 97–2003 (.xls/.xlt, BIFF8): đọc giá trị, chuỗi dùng chung, định dạng số, ô gộp, độ rộng cột,
 * chữ đậm/nghiêng và công thức (dịch token RPN sang A1 cho tập hàm thông dụng — còn lại giữ giá trị đã tính).
 * [MS-XLS]. Chỉ đọc; không thực thi macro.
 */
import { Cfb } from "./cfb";
import { cellKey, LIMITS, type Sheet, type SheetCell, type Workbook } from "./model";

export class XlsError extends Error {}

export interface XlsResult {
  workbook: Workbook;
  encrypted: boolean;
  macros: boolean;
  /** Ghi chú cho người dùng (tiếng Việt). */
  notes: string[];
  fonts: string[];
}

const ERR: Record<number, string> = { 0x00: "#NULL!", 0x07: "#DIV/0!", 0x0f: "#VALUE!", 0x17: "#REF!", 0x1d: "#NAME?", 0x24: "#NUM!", 0x2a: "#N/A" };

const BUILTIN_FMT: Record<number, string> = {
  1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00", 5: "#,##0", 6: "#,##0", 7: "#,##0.00", 8: "#,##0.00", 9: "0%", 10: "0.00%", 11: "0.00E+00", 12: "# ?/?", 13: "# ??/??",
  14: "dd/mm/yyyy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy", 18: "h:mm AM/PM", 19: "h:mm:ss AM/PM", 20: "h:mm", 21: "h:mm:ss", 22: "dd/mm/yyyy hh:mm",
  37: "#,##0 ;(#,##0)", 38: "#,##0 ;[Red](#,##0)", 39: "#,##0.00;(#,##0.00)", 40: "#,##0.00;[Red](#,##0.00)", 41: "#,##0", 42: "#,##0", 43: "#,##0.00", 44: "#,##0.00",
  45: "mm:ss", 46: "[h]:mm:ss", 47: "mmss.0", 48: "##0.0E+0", 49: "@",
};

/** iftab → [tên, số đối cố định (−1 = biến)]. Tập hàm thông dụng; hàm khác → giữ giá trị đã tính. */
const FUNCS: Record<number, [string, number]> = {
  0: ["COUNT", -1], 1: ["IF", -1], 2: ["ISNA", 1], 3: ["ISERROR", 1], 4: ["SUM", -1], 5: ["AVERAGE", -1], 6: ["MIN", -1], 7: ["MAX", -1], 8: ["ROW", -1], 9: ["COLUMN", -1],
  10: ["NA", 0], 11: ["NPV", -1], 12: ["STDEV", -1], 13: ["DOLLAR", -1], 14: ["FIXED", -1], 15: ["SIN", 1], 16: ["COS", 1], 17: ["TAN", 1], 18: ["ATAN", 1], 19: ["PI", 0],
  20: ["SQRT", 1], 21: ["EXP", 1], 22: ["LN", 1], 23: ["LOG10", 1], 24: ["ABS", 1], 25: ["INT", 1], 26: ["SIGN", 1], 27: ["ROUND", 2], 28: ["LOOKUP", -1], 29: ["INDEX", -1],
  30: ["REPT", 2], 31: ["MID", 3], 32: ["LEN", 1], 33: ["VALUE", 1], 34: ["TRUE", 0], 35: ["FALSE", 0], 36: ["AND", -1], 37: ["OR", -1], 38: ["NOT", 1], 39: ["MOD", 2],
  46: ["VAR", -1], 48: ["TEXT", 2], 56: ["PV", -1], 57: ["FV", -1], 58: ["NPER", -1], 59: ["PMT", -1], 60: ["RATE", -1], 63: ["RAND", 0], 64: ["MATCH", -1], 65: ["DATE", 3],
  66: ["TIME", 3], 67: ["DAY", 1], 68: ["MONTH", 1], 69: ["YEAR", 1], 70: ["WEEKDAY", -1], 71: ["HOUR", 1], 72: ["MINUTE", 1], 73: ["SECOND", 1], 74: ["NOW", 0], 76: ["ROWS", 1],
  77: ["COLUMNS", 1], 82: ["SEARCH", -1], 83: ["TRANSPOSE", 1], 86: ["TYPE", 1], 97: ["ATAN2", 2], 98: ["ASIN", 1], 99: ["ACOS", 1], 100: ["CHOOSE", -1], 101: ["HLOOKUP", -1],
  102: ["VLOOKUP", -1], 105: ["ISREF", 1], 109: ["LOG", -1], 111: ["CHAR", 1], 112: ["LOWER", 1], 113: ["UPPER", 1], 114: ["PROPER", 1], 115: ["LEFT", -1], 116: ["RIGHT", -1],
  117: ["EXACT", 2], 118: ["TRIM", 1], 119: ["REPLACE", 4], 120: ["SUBSTITUTE", -1], 121: ["CODE", 1], 124: ["FIND", -1], 126: ["ISERR", 1], 127: ["ISTEXT", 1], 128: ["ISNUMBER", 1],
  129: ["ISBLANK", 1], 130: ["T", 1], 131: ["N", 1], 140: ["DATEVALUE", 1], 141: ["TIMEVALUE", 1], 142: ["SLN", 3], 162: ["CLEAN", 1], 165: ["MMULT", 2], 168: ["IPMT", -1],
  169: ["COUNTA", -1], 183: ["PRODUCT", -1], 184: ["FACT", 1], 190: ["ISNONTEXT", 1], 197: ["TRUNC", -1], 198: ["ISLOGICAL", 1], 212: ["ROUNDUP", 2], 213: ["ROUNDDOWN", 2],
  216: ["RANK", -1], 219: ["ADDRESS", -1], 220: ["DAYS360", -1], 221: ["TODAY", 0], 227: ["MEDIAN", -1], 228: ["SUMPRODUCT", -1], 269: ["AVEDEV", -1], 276: ["COMBIN", 2],
  279: ["EVEN", 1], 285: ["FLOOR", 2], 288: ["CEILING", 2], 298: ["ODD", 1], 336: ["CONCATENATE", -1], 337: ["POWER", 2], 342: ["RADIANS", 1], 343: ["DEGREES", 1],
  344: ["SUBTOTAL", -1], 345: ["SUMIF", -1], 346: ["COUNTIF", 2], 347: ["COUNTBLANK", 1],
};

/** Tên hàm mà bộ dịch BIFF biết (dùng làm danh sách cho phép cho công thức ODS). */
export const FUNCTION_NAMES: string[] = Object.values(FUNCS).map(([n]) => n);

const BINOP: Record<number, string> = { 0x03: "+", 0x04: "-", 0x05: "*", 0x06: "/", 0x07: "^", 0x08: "&", 0x09: "<", 0x0a: "<=", 0x0b: "=", 0x0c: ">=", 0x0d: ">", 0x0e: "<>", 0x0f: " ", 0x10: ",", 0x11: ":" };

class Unsupported extends Error {}

function colName(c: number): string {
  let s = "";
  c += 1;
  while (c > 0) {
    const m = (c - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    c = Math.floor((c - 1) / 26);
  }
  return s;
}

export function quoteSheet(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
}

/** Đọc chuỗi trong các bản ghi SST/CONTINUE: mỗi khi qua ranh giới bản ghi, phần ký tự còn lại có byte cờ mới. */
class ChunkReader {
  ci = 0;
  pos = 0;
  constructor(private chunks: Uint8Array[]) {}
  private ensure() {
    while (this.ci < this.chunks.length && this.pos >= this.chunks[this.ci].length) {
      this.ci++;
      this.pos = 0;
    }
    if (this.ci >= this.chunks.length) throw new XlsError("sstOverflow");
  }
  u8(): number {
    this.ensure();
    return this.chunks[this.ci][this.pos++];
  }
  u16(): number {
    return this.u8() | (this.u8() << 8);
  }
  u32(): number {
    return (this.u16() | (this.u16() << 16)) >>> 0;
  }
  skip(n: number) {
    for (let i = 0; i < n; i++) this.u8();
  }
  chars(n: number, high: boolean): string {
    let s = "";
    let wide = high;
    for (let i = 0; i < n; i++) {
      if (this.pos >= this.chunks[this.ci]?.length) {
        this.ci++;
        this.pos = 0;
        if (this.ci >= this.chunks.length) throw new XlsError("sstOverflow");
        wide = (this.chunks[this.ci][this.pos++] & 1) === 1;
      }
      s += String.fromCharCode(wide ? this.u16() : this.u8());
    }
    return s;
  }
}

function readXLUnicode(d: Uint8Array, off: number, cchBytes: 1 | 2): { s: string; next: number } {
  const dv = new DataView(d.buffer, d.byteOffset, d.byteLength);
  const cch = cchBytes === 1 ? d[off] : dv.getUint16(off, true);
  const flags = d[off + cchBytes];
  let p = off + cchBytes + 1;
  const high = (flags & 1) === 1;
  let s = "";
  for (let i = 0; i < cch && p < d.length; i++) {
    s += String.fromCharCode(high ? dv.getUint16(p, true) : d[p]);
    p += high ? 2 : 1;
  }
  return { s, next: p };
}

interface Rec {
  type: number;
  data: Uint8Array;
  off: number;
}

function* records(ws: Uint8Array, start = 0): Generator<Rec> {
  const dv = new DataView(ws.buffer, ws.byteOffset, ws.byteLength);
  let p = start;
  while (p + 4 <= ws.length) {
    const type = dv.getUint16(p, true);
    const len = dv.getUint16(p + 2, true);
    if (p + 4 + len > ws.length) throw new XlsError("truncatedRecord");
    yield { type, data: ws.subarray(p + 4, p + 4 + len), off: p };
    p += 4 + len;
  }
}

function rk(v: number): number {
  let n: number;
  if (v & 2) n = v >> 2;
  else {
    const buf = new DataView(new ArrayBuffer(8));
    buf.setUint32(4, v & 0xfffffffc, true);
    buf.setUint32(0, 0, true);
    n = buf.getFloat64(0, true);
  }
  return v & 1 ? n / 100 : n;
}

export function readXls(bytes: Uint8Array, cfb = new Cfb(bytes)): XlsResult {
  const notes: string[] = [];
  const macros = cfb.has("_VBA_PROJECT_CUR") || cfb.has("_VBA_PROJECT");
  let ws = cfb.read("Workbook");
  if (!ws) {
    if (cfb.read("Book")) throw new XlsError("biff5");
    throw new XlsError("noWorkbook");
  }
  ws = ws.slice();
  const dv = (d: Uint8Array) => new DataView(d.buffer, d.byteOffset, d.byteLength);

  // Globals.
  const it = records(ws);
  const first = it.next();
  if (first.done || first.value.type !== 0x0809) throw new XlsError("noBof");
  const ver = dv(first.value.data).getUint16(0, true);
  if (ver !== 0x0600) throw new XlsError("biff5");
  const bound: { name: string; pos: number; type: number; hidden: boolean }[] = [];
  const formats = new Map<number, string>();
  const xfFmt: number[] = [];
  const xfFont: number[] = [];
  const fonts: { bold: boolean; italic: boolean; name: string }[] = [];
  let sstChunks: Uint8Array[] | null = null;
  let cstUnique = 0;
  let date1904 = false;
  let encrypted = false;
  const supbookSelf: number[] = [];
  let supIdx = 0;
  const xti: { sup: number; first: number; last: number }[] = [];
  let prevType = 0;
  for (const r of it) {
    const d = dv(r.data);
    if (r.type === 0x000a) break;
    if (r.type === 0x002f) encrypted = true;
    else if (r.type === 0x0085) {
      const pos = d.getUint32(0, true);
      const hs = r.data[4] & 0x03;
      const dt = r.data[5];
      bound.push({ name: readXLUnicode(r.data, 6, 1).s, pos, type: dt, hidden: hs !== 0 });
    } else if (r.type === 0x041e) formats.set(d.getUint16(0, true), readXLUnicode(r.data, 2, 2).s);
    else if (r.type === 0x00e0) {
      xfFont.push(d.getUint16(0, true));
      xfFmt.push(d.getUint16(2, true));
    } else if (r.type === 0x0031) {
      const weight = d.getUint16(6, true);
      fonts.push({ bold: weight >= 700, italic: (d.getUint16(2, true) & 0x02) !== 0, name: readXLUnicode(r.data, 14, 1).s });
    } else if (r.type === 0x0022) date1904 = d.getUint16(0, true) === 1;
    else if (r.type === 0x00fc && r.data.length >= 8) {
      cstUnique = d.getUint32(4, true);
      sstChunks = [r.data.subarray(8)];
    }
    else if (r.type === 0x003c && prevType === 0x00fc && sstChunks) {
      sstChunks.push(r.data);
      continue; // giữ prevType = SST cho chuỗi CONTINUE
    } else if (r.type === 0x01ae) {
      // SUPBOOK: cch = 0x0401 → chính sổ này.
      if (r.data.length >= 4 && d.getUint16(2, true) === 0x0401) supbookSelf.push(supIdx);
      supIdx++;
    } else if (r.type === 0x0017) {
      const n = d.getUint16(0, true);
      for (let i = 0; i < n && 2 + i * 6 + 6 <= r.data.length; i++) xti.push({ sup: d.getUint16(2 + i * 6, true), first: d.getInt16(4 + i * 6, true), last: d.getInt16(6 + i * 6, true) });
    }
    prevType = r.type;
  }
  if (encrypted) return { workbook: { sheets: [] }, encrypted, macros, notes, fonts: [] };

  // Bảng chuỗi dùng chung.
  const sst: string[] = [];
  if (sstChunks) {
    const rd = new ChunkReader(sstChunks);
    for (let i = 0; i < cstUnique && i < 5_000_000; i++) {
      try {
        const cch = rd.u16();
        const flags = rd.u8();
        const rich = flags & 0x08 ? rd.u16() : 0;
        const ext = flags & 0x04 ? rd.u32() : 0;
        sst.push(rd.chars(cch, (flags & 1) === 1));
        rd.skip(rich * 4 + ext);
      } catch {
        notes.push("Bảng chuỗi bị cắt ngắn — một số ô chữ có thể trống.");
        break;
      }
    }
  }

  const fmtOf = (xf: number): string | undefined => {
    const id = xfFmt[xf];
    if (id === undefined || id === 0) return undefined;
    const f = formats.get(id) ?? BUILTIN_FMT[id];
    return f && f.toLowerCase() !== "general" ? f : undefined;
  };
  const styleOf = (xf: number): Pick<SheetCell, "bold" | "italic" | "numFmt"> => {
    let fi = xfFont[xf] ?? 0;
    if (fi >= 4) fi -= 1; // chỉ số phông 4 bị bỏ qua trong BIFF
    const f = fonts[fi];
    const out: Pick<SheetCell, "bold" | "italic" | "numFmt"> = {};
    const nf = fmtOf(xf);
    if (nf) out.numFmt = nf;
    if (f?.bold) out.bold = true;
    if (f?.italic) out.italic = true;
    return out;
  };
  const sheetNameOfXti = (i: number): string => {
    const x = xti[i];
    if (!x || !supbookSelf.includes(x.sup)) throw new Unsupported("externalRef");
    const wf = worksheets[x.first];
    const wl = worksheets[x.last];
    if (!wf || !wl) throw new Unsupported("badRef");
    return x.first === x.last ? quoteSheet(wf) : `${quoteSheet(wf)}:${quoteSheet(wl)}`;
  };
  const worksheets = bound.map((b) => b.name);

  /** base: ô đang chứa công thức — cần cho ptgRefN/ptgAreaN của công thức dùng chung. */
  const decode = (rgce: Uint8Array, base0?: { row: number; col: number }): string => {
    const d = dv(rgce);
    const st: string[] = [];
    let p = 0;
    const ref = (row: number, colField: number) => {
      const col = colField & 0x3fff;
      const colRel = (colField & 0x4000) !== 0;
      const rowRel = (colField & 0x8000) !== 0;
      return `${colRel ? "" : "$"}${colName(col)}${rowRel ? "" : "$"}${row + 1}`;
    };
    while (p < rgce.length) {
      const ptg = rgce[p++];
      // Token có lớp (tham chiếu/giá trị/mảng: 0x2X, 0x4X, 0x6X) quy về một mã gốc 0x2X/0x3X.
      const base = (ptg & 0x1f) | (ptg >= 0x20 ? 0x20 : 0);
      if (BINOP[ptg]) {
        const b = st.pop();
        const a = st.pop();
        if (a === undefined || b === undefined) throw new Unsupported("stack");
        st.push(ptg === 0x10 ? `${a},${b}` : `${a}${BINOP[ptg]}${b}`);
        continue;
      }
      switch (ptg) {
        case 0x12:
          st.push("+" + st.pop());
          continue;
        case 0x13:
          st.push("-" + st.pop());
          continue;
        case 0x14:
          st.push(st.pop() + "%");
          continue;
        case 0x15:
          st.push(`(${st.pop()})`);
          continue;
        case 0x16:
          st.push("");
          continue;
        case 0x17: {
          const { s, next } = readXLUnicode(rgce, p, 1);
          st.push(`"${s.replace(/"/g, '""')}"`);
          p = next;
          continue;
        }
        case 0x19: {
          const grbit = rgce[p];
          const w = d.getUint16(p + 1, true);
          p += 3;
          if (grbit & 0x04) p += (w + 1) * 2; // attrChoose
          if (grbit & 0x10) st.push(`SUM(${st.pop()})`); // attrSum
          continue;
        }
        case 0x1c:
          st.push(ERR[rgce[p++]] ?? "#N/A");
          continue;
        case 0x1d:
          st.push(rgce[p++] ? "TRUE" : "FALSE");
          continue;
        case 0x1e:
          st.push(String(d.getUint16(p, true)));
          p += 2;
          continue;
        case 0x1f:
          st.push(String(d.getFloat64(p, true)));
          p += 8;
          continue;
      }
      switch (base) {
        case 0x21: {
          const f = FUNCS[d.getUint16(p, true)];
          p += 2;
          if (!f || f[1] < 0) throw new Unsupported("func");
          const args = st.splice(st.length - f[1], f[1]);
          st.push(`${f[0]}(${args.join(",")})`);
          continue;
        }
        case 0x22: {
          const argc = rgce[p] & 0x7f;
          const f = FUNCS[d.getUint16(p + 1, true) & 0x7fff];
          p += 3;
          if (!f || argc > st.length) throw new Unsupported("func");
          const args = st.splice(st.length - argc, argc);
          st.push(`${f[0]}(${args.join(",")})`);
          continue;
        }
        case 0x24:
          st.push(ref(d.getUint16(p, true), d.getUint16(p + 2, true)));
          p += 4;
          continue;
        case 0x25:
          st.push(`${ref(d.getUint16(p, true), d.getUint16(p + 4, true))}:${ref(d.getUint16(p + 2, true), d.getUint16(p + 6, true))}`);
          p += 8;
          continue;
        case 0x26:
        case 0x27:
        case 0x28:
          p += 6; // ptgMemArea/MemErr/MemNoMem: phần biểu thức con nằm ngay sau
          continue;
        case 0x29:
          p += 2; // ptgMemFunc
          continue;
        case 0x2a:
          st.push("#REF!");
          p += 4;
          continue;
        case 0x2b:
          st.push("#REF!");
          p += 8;
          continue;
        case 0x2c:
        case 0x2d: {
          if (!base0) throw new Unsupported("relNoBase");
          const relRef = (rw: number, colField: number) => {
            const rowRel = (colField & 0x8000) !== 0;
            const colRel = (colField & 0x4000) !== 0;
            const row = rowRel ? (base0.row + ((rw << 16) >> 16) + 65536) % 65536 : rw;
            const col = colRel ? (base0.col + (((colField & 0xff) << 24) >> 24) + 256) % 256 : colField & 0x3fff;
            return ref(row, (colField & 0xc000) | col);
          };
          if (base === 0x2c) {
            st.push(relRef(d.getUint16(p, true), d.getUint16(p + 2, true)));
            p += 4;
          } else {
            st.push(`${relRef(d.getUint16(p, true), d.getUint16(p + 4, true))}:${relRef(d.getUint16(p + 2, true), d.getUint16(p + 6, true))}`);
            p += 8;
          }
          continue;
        }
        case 0x3a: {
          const sh = sheetNameOfXti(d.getUint16(p, true));
          st.push(`${sh}!${ref(d.getUint16(p + 2, true), d.getUint16(p + 4, true))}`);
          p += 6;
          continue;
        }
        case 0x3b: {
          const sh = sheetNameOfXti(d.getUint16(p, true));
          st.push(`${sh}!${ref(d.getUint16(p + 2, true), d.getUint16(p + 6, true))}:${ref(d.getUint16(p + 4, true), d.getUint16(p + 8, true))}`);
          p += 10;
          continue;
        }
        case 0x3c:
          st.push("#REF!");
          p += 6;
          continue;
        case 0x3d:
          st.push("#REF!");
          p += 10;
          continue;
      }
      throw new Unsupported("ptg" + ptg.toString(16)); // ptgExp (công thức dùng chung), mảng, tên, hàm bổ trợ…
    }
    if (st.length !== 1) throw new Unsupported("stack");
    return st[0];
  };

  const sheets: Sheet[] = [];
  let cellCount = 0;
  let formulaFallback = 0;
  let skippedSheets = 0;
  for (const b of bound.slice(0, LIMITS.maxSheets)) {
    if (b.type !== 0x00) {
      skippedSheets++;
      continue;
    }
    if (b.pos >= ws.length) throw new XlsError("badSheetOffset");
    const sheet: Sheet = { name: b.name, hidden: b.hidden || undefined, cells: new Map(), merges: [], colWidths: new Map() };
    let pendingString: SheetCell | null = null;
    /** Công thức dùng chung: mã token theo ô neo; ô tham chiếu bằng ptgExp được dịch ở cuối sheet. */
    const shared = new Map<string, Uint8Array>();
    const expCells: { cell: SheetCell; row: number; col: number; anchor: string }[] = [];
    const put = (r: number, c: number, cell: SheetCell) => {
      if (r >= LIMITS.maxRows || c >= LIMITS.maxCols) return;
      if (++cellCount > LIMITS.maxCells) throw new XlsError("tooManyCells");
      sheet.cells.set(cellKey(r, c), cell);
    };
    let firstRec = true;
    /** Độ sâu luồng con lồng (biểu đồ nhúng có BOF/EOF riêng): bản ghi bên trong bị bỏ qua. */
    let depth = 0;
    for (const r of records(ws, b.pos)) {
      const d = dv(r.data);
      if (firstRec) {
        firstRec = false;
        if (r.type !== 0x0809) throw new XlsError("noSheetBof");
        continue;
      }
      if (r.type === 0x0809) {
        if (++depth > 32) throw new XlsError("nestingTooDeep");
        continue;
      }
      if (r.type === 0x000a) {
        if (depth > 0) {
          depth--;
          continue;
        }
        break;
      }
      if (depth > 0) continue;
      if (r.data.length < 6 && ![0x0207, 0x00e5, 0x007d].includes(r.type)) continue;
      switch (r.type) {
        case 0x00fd: {
          const s = sst[d.getUint32(6, true)];
          put(d.getUint16(0, true), d.getUint16(2, true), { v: s ?? "", ...styleOf(d.getUint16(4, true)) });
          break;
        }
        case 0x0203:
          put(d.getUint16(0, true), d.getUint16(2, true), { v: d.getFloat64(6, true), ...styleOf(d.getUint16(4, true)) });
          break;
        case 0x027e:
          put(d.getUint16(0, true), d.getUint16(2, true), { v: rk(d.getUint32(6, true)), ...styleOf(d.getUint16(4, true)) });
          break;
        case 0x00bd: {
          const row = d.getUint16(0, true);
          let col = d.getUint16(2, true);
          for (let q = 4; q + 6 <= r.data.length - 2; q += 6, col++) put(row, col, { v: rk(d.getUint32(q + 2, true)), ...styleOf(d.getUint16(q, true)) });
          break;
        }
        case 0x0204:
          put(d.getUint16(0, true), d.getUint16(2, true), { v: readXLUnicode(r.data, 6, 2).s, ...styleOf(d.getUint16(4, true)) });
          break;
        case 0x0205: {
          const val = r.data[6];
          const isErr = r.data[7] === 1;
          put(d.getUint16(0, true), d.getUint16(2, true), isErr ? { v: ERR[val] ?? "#N/A", error: true } : { v: val === 1, ...styleOf(d.getUint16(4, true)) });
          break;
        }
        case 0x0006: {
          const row = d.getUint16(0, true);
          const col = d.getUint16(2, true);
          const style = styleOf(d.getUint16(4, true));
          let v: SheetCell["v"] = null;
          let error = false;
          let expectString = false;
          if (d.getUint16(12, true) === 0xffff) {
            const t = r.data[6];
            if (t === 0) expectString = true;
            else if (t === 1) v = r.data[8] === 1;
            else if (t === 2) {
              v = ERR[r.data[8]] ?? "#N/A";
              error = true;
            } else v = "";
          } else v = d.getFloat64(6, true);
          const cce = d.getUint16(20, true);
          const rgce = r.data.subarray(22, 22 + cce);
          let f: string | undefined;
          const isExp = rgce[0] === 0x01 && rgce.length >= 5;
          if (!isExp) {
            try {
              f = decode(rgce, { row, col });
            } catch {
              formulaFallback++;
            }
          }
          const cell: SheetCell = { v, ...style, ...(f !== undefined ? { f } : {}), ...(error ? { error } : {}) };
          put(row, col, cell);
          if (isExp) {
            const ad = dv(rgce);
            expCells.push({ cell, row, col, anchor: cellKey(ad.getUint16(1, true), ad.getUint16(3, true)) });
          }
          pendingString = expectString ? cell : null;
          break;
        }
        case 0x04bc: {
          // SHRFMLA: RefU (rwFirst, rwLast, colFirst, colLast) + reserved + cUse + cce + rgce.
          const cce = d.getUint16(8, true);
          shared.set(cellKey(d.getUint16(0, true), r.data[4]), r.data.subarray(10, 10 + cce));
          break;
        }
        case 0x0207:
          if (pendingString) pendingString.v = readXLUnicode(r.data, 0, 2).s;
          pendingString = null;
          break;
        case 0x00e5: {
          const n = d.getUint16(0, true);
          for (let i = 0; i < n && 2 + i * 8 + 8 <= r.data.length; i++) {
            const o = 2 + i * 8;
            // BIFF8: tối đa 65536 hàng × 256 cột; bỏ vùng ngược.
            const m = { r1: d.getUint16(o, true), r2: d.getUint16(o + 2, true), c1: d.getUint16(o + 4, true), c2: Math.min(d.getUint16(o + 6, true), 255) };
            if (m.r2 >= m.r1 && m.c2 >= m.c1 && sheet.merges.length < 100_000) sheet.merges.push(m);
          }
          break;
        }
        case 0x007d: {
          const c1 = d.getUint16(0, true);
          const c2 = Math.min(d.getUint16(2, true), c1 + 256);
          const w = d.getUint16(4, true) / 256;
          for (let c = c1; c <= c2; c++) sheet.colWidths.set(c, w);
          break;
        }
      }
    }
    for (const e of expCells) {
      const rg = shared.get(e.anchor);
      try {
        if (!rg) throw new Unsupported("noShared");
        e.cell.f = decode(rg, { row: e.row, col: e.col });
      } catch {
        formulaFallback++; // công thức mảng (ARRAY) hoặc bảng dữ liệu (TABLE): giữ giá trị
      }
    }
    sheets.push(sheet);
  }
  if (formulaFallback) notes.push(`${formulaFallback} công thức dùng hàm/tham chiếu chưa dịch được (công thức mảng, tên vùng, liên kết ngoài, hàm bổ trợ…) — chỉ giữ giá trị đã tính.`);
  if (skippedSheets) notes.push(`${skippedSheets} sheet biểu đồ/macro không được chuyển.`);
  // Hình vẽ, biểu đồ, chú thích ô, định dạng có điều kiện, xác thực dữ liệu không đọc ở bản này.
  notes.push("Biểu đồ, hình vẽ, chú thích ô, định dạng có điều kiện và xác thực dữ liệu (nếu có) không được chuyển.");
  return { workbook: { sheets, date1904 }, encrypted, macros, notes, fonts: [...new Set(fonts.map((f) => f.name).filter(Boolean))] };
}
