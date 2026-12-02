/**
 * Đọc/ghi luồng nội dung trang PDF (content stream) ở mức toán tử — nền cho sửa nội dung thật (PDF-04)
 * và nhận biết trang chỉ là một ảnh scan.
 *
 * - Không bao giờ ném lỗi khi gặp luồng hỏng: byte không hiểu được bỏ qua, chuỗi/mảng thiếu đóng kết thúc ở cuối luồng.
 * - Mỗi toán tử giữ khoảng byte gốc `[start, end)` → ghi lại NGUYÊN VĂN mọi toán tử không bị sửa.
 * - Ảnh nội tuyến (BI … ID <dữ liệu> EI) được giữ nguyên byte.
 */

export type Operand =
  | { t: "num"; v: number; raw?: string }
  | { t: "name"; v: string }
  | { t: "str"; bytes: Uint8Array; hex: boolean }
  | { t: "arr"; items: Operand[] }
  | { t: "dict"; entries: [string, Operand][] }
  | { t: "bool"; v: boolean }
  | { t: "null" };

export interface ContentOp {
  op: string;
  operands: Operand[];
  /** Khoảng byte trong luồng gốc (gồm toán hạng và toán tử). */
  start: number;
  end: number;
  /** Ảnh nội tuyến: dữ liệu thô giữa ID và EI. */
  inlineData?: Uint8Array;
}

/** Giới hạn chống luồng độc hại (mảng/chuỗi lồng sâu, quá nhiều toán tử). */
export const MAX_OPS = 2_000_000;
const MAX_DEPTH = 64;

const WS = new Set([0, 9, 10, 12, 13, 32]);
const DELIM = new Set([0x28, 0x29, 0x3c, 0x3e, 0x5b, 0x5d, 0x7b, 0x7d, 0x2f, 0x25]);
const isRegular = (c: number) => !WS.has(c) && !DELIM.has(c);

class Lexer {
  i = 0;
  constructor(readonly b: Uint8Array) {}
  skipWs() {
    const b = this.b;
    while (this.i < b.length) {
      const c = b[this.i];
      if (WS.has(c)) this.i++;
      else if (c === 0x25) {
        while (this.i < b.length && b[this.i] !== 10 && b[this.i] !== 13) this.i++;
      } else break;
    }
  }
  /** Đọc một đối tượng (toán hạng) hoặc một từ khóa. `null` khi hết luồng. */
  next(depth = 0): Operand | { t: "kw"; v: string } | { t: "close"; v: string } | null {
    const b = this.b;
    // Vòng lặp (không đệ quy) qua byte lạc chỗ: ")", "{", "}", byte không phải ký tự thường.
    for (;;) {
      this.skipWs();
      if (this.i >= b.length) return null;
      const c = b[this.i];
      if (c === 0x29 || c === 0x7b || c === 0x7d || !(isRegular(c) || DELIM.has(c))) {
        this.i++;
        continue;
      }
      return this.token(depth, c);
    }
  }
  private token(depth: number, c: number): Operand | { t: "kw"; v: string } | { t: "close"; v: string } | null {
    const b = this.b;
    if (c === 0x2f) {
      // Tên: /Abc#20d
      let j = this.i + 1;
      while (j < b.length && isRegular(b[j])) j++;
      const raw = latin1(b.subarray(this.i + 1, j));
      this.i = j;
      return { t: "name", v: raw.replace(/#([0-9a-fA-F]{2})/g, (_, h: string) => String.fromCharCode(parseInt(h, 16))) };
    }
    if (c === 0x28) return this.literal();
    if (c === 0x3c) {
      if (b[this.i + 1] === 0x3c) {
        this.i += 2;
        return this.dict(depth + 1);
      }
      return this.hexString();
    }
    if (c === 0x5b) {
      this.i++;
      return this.array(depth + 1);
    }
    if (c === 0x5d) {
      this.i++;
      return { t: "close", v: "]" };
    }
    if (c === 0x3e) {
      this.i += b[this.i + 1] === 0x3e ? 2 : 1;
      return { t: "close", v: ">>" };
    }
    // Số hoặc từ khóa (c là ký tự thường — xem next()).
    let j = this.i;
    while (j < b.length && isRegular(b[j])) j++;
    const word = latin1(b.subarray(this.i, j));
    this.i = j;
    if (/^[+-]?(\d+\.?\d*|\.\d+)$/.test(word)) return { t: "num", v: Number(word), raw: word };
    if (word === "true" || word === "false") return { t: "bool", v: word === "true" };
    if (word === "null") return { t: "null" };
    return { t: "kw", v: word };
  }
  private literal(): Operand {
    const b = this.b;
    let i = this.i + 1;
    let depth = 1;
    const out: number[] = [];
    while (i < b.length) {
      const c = b[i];
      if (c === 0x5c) {
        const n = b[i + 1];
        i += 2;
        if (n === undefined) break;
        if (n === 0x6e) out.push(10);
        else if (n === 0x72) out.push(13);
        else if (n === 0x74) out.push(9);
        else if (n === 0x62) out.push(8);
        else if (n === 0x66) out.push(12);
        else if (n === 13) {
          if (b[i] === 10) i++;
        } else if (n === 10) {
          /* nối dòng */
        } else if (n >= 0x30 && n <= 0x37) {
          let v = n - 0x30;
          for (let k = 0; k < 2 && b[i] >= 0x30 && b[i] <= 0x37; k++) v = v * 8 + (b[i++] - 0x30);
          out.push(v & 0xff);
        } else out.push(n);
        continue;
      }
      if (c === 0x28) depth++;
      else if (c === 0x29) {
        depth--;
        if (depth === 0) {
          i++;
          break;
        }
      }
      out.push(c);
      i++;
    }
    this.i = i;
    return { t: "str", bytes: Uint8Array.from(out), hex: false };
  }
  private hexString(): Operand {
    const b = this.b;
    let i = this.i + 1;
    const digits: number[] = [];
    while (i < b.length && b[i] !== 0x3e) {
      const v = hexVal(b[i]);
      if (v >= 0) digits.push(v);
      i++;
    }
    this.i = Math.min(b.length, i + 1);
    if (digits.length % 2) digits.push(0);
    const out = new Uint8Array(digits.length / 2);
    for (let k = 0; k < out.length; k++) out[k] = (digits[2 * k] << 4) | digits[2 * k + 1];
    return { t: "str", bytes: out, hex: true };
  }
  private array(depth: number): Operand {
    const items: Operand[] = [];
    if (depth > MAX_DEPTH) return { t: "arr", items };
    for (;;) {
      const x = this.next(depth);
      if (!x || (x.t === "close" && x.v === "]")) break;
      if (x.t === "close" || x.t === "kw") continue;
      items.push(x);
    }
    return { t: "arr", items };
  }
  private dict(depth: number): Operand {
    const entries: [string, Operand][] = [];
    if (depth > MAX_DEPTH) return { t: "dict", entries };
    let key: string | null = null;
    for (;;) {
      const x = this.next(depth);
      if (!x || (x.t === "close" && x.v === ">>")) break;
      if (x.t === "close" || x.t === "kw") continue;
      if (key === null) {
        if (x.t === "name") key = x.v;
      } else {
        entries.push([key, x]);
        key = null;
      }
    }
    return { t: "dict", entries };
  }
}

/** Tách luồng nội dung thành danh sách toán tử. Không ném lỗi. */
export function parseContent(b: Uint8Array): ContentOp[] {
  const ops: ContentOp[] = [];
  try {
    parseInto(b, ops);
  } catch {
    /* không bao giờ ném: giữ các toán tử đã đọc được */
  }
  return ops;
}

function parseInto(b: Uint8Array, ops: ContentOp[]) {
  const lx = new Lexer(b);
  let operands: Operand[] = [];
  let start = -1;
  while (ops.length < MAX_OPS) {
    lx.skipWs();
    if (lx.i >= b.length) break;
    const at = lx.i;
    const x = lx.next();
    if (!x) break;
    if (start < 0) start = at;
    if (x.t === "close") continue;
    if (x.t !== "kw") {
      operands.push(x);
      // Toán hạng thừa (luồng hỏng): chỉ giữ 4096 cái cuối, cắt theo lô để tổng chi phí tuyến tính.
      if (operands.length >= 8192) operands = operands.slice(-4096);
      continue;
    }
    if (x.v === "BI") {
      // Ảnh nội tuyến: từ điển ngắn rồi ID, dữ liệu thô, EI.
      const dict: [string, Operand][] = [];
      let key: string | null = null;
      for (;;) {
        const y = lx.next();
        if (!y) break;
        if (y.t === "kw" && y.v === "ID") break;
        if (y.t === "close" || y.t === "kw") continue;
        if (key === null) {
          if (y.t === "name") key = y.v;
        } else {
          dict.push([key, y]);
          key = null;
        }
      }
      // Một ký tự khoảng trắng sau ID, rồi dữ liệu đến "EI" đứng riêng.
      let d0 = lx.i;
      if (WS.has(b[d0])) d0++;
      const len = inlineLength(dict);
      let d1 = -1;
      if (len !== null && d0 + len <= b.length) {
        let k = d0 + len;
        while (k < b.length && WS.has(b[k])) k++;
        if (b[k] === 0x45 && b[k + 1] === 0x49) d1 = d0 + len;
      }
      if (d1 < 0) d1 = findEI(b, d0);
      let k = d1;
      while (k < b.length && WS.has(b[k])) k++;
      lx.i = Math.min(b.length, k + 2);
      ops.push({ op: "BI", operands: [{ t: "dict", entries: dict }], start, end: lx.i, inlineData: b.subarray(d0, d1) });
      operands = [];
      start = -1;
      continue;
    }
    ops.push({ op: x.v, operands, start, end: lx.i });
    operands = [];
    start = -1;
  }
}

function inlineLength(dict: [string, Operand][]): number | null {
  for (const [k, v] of dict) if ((k === "L" || k === "Length") && v.t === "num" && v.v >= 0) return Math.floor(v.v);
  return null;
}

/** Toán tử luồng nội dung hợp lệ (để kiểm phần sau một "EI" ứng viên). */
const OPERATORS = new Set(
  "b b* B B* BDC BI BMC BT BX c cm CS cs d d0 d1 Do DP EI EMC ET EX f F f* G g gs h i ID j J K k l m M MP n q Q re RG rg ri s S SC sc SCN scn sh T* Tc Td TD Tf TJ Tj TL Tm Tr Ts Tw Tz v w W W* y ' \"".split(" "),
);

/**
 * Sau "EI" ứng viên, phần tiếp theo phải giống luồng nội dung: các byte kế là ASCII in được và từ khóa đầu tiên
 * (bỏ qua số/tên/chuỗi ngắn) là một toán tử thật — như pdf.js, để dữ liệu ảnh nhị phân tình cờ chứa " EI " không
 * làm cắt ảnh sớm.
 */
function looksLikeContent(b: Uint8Array, at: number): boolean {
  const end = Math.min(b.length, at + 96);
  for (let k = at; k < end; k++) {
    const c = b[k];
    if (!(WS.has(c) || (c >= 0x20 && c < 0x7f))) return false;
  }
  if (end - at < 2) return true; // cuối luồng
  const lx = new Lexer(b.subarray(at, end));
  for (let n = 0; n < 12; n++) {
    const x = lx.next();
    if (!x) return true;
    if (x.t === "kw") return OPERATORS.has(x.v) && (lx.i < end - at || end === b.length);
  }
  return false;
}

/** Vị trí "EI" đứng riêng (khoảng trắng trước và sau) có phần sau là luồng nội dung. */
function findEI(b: Uint8Array, from: number): number {
  for (let i = from; i + 1 < b.length; i++) {
    if (b[i] === 0x45 && b[i + 1] === 0x49 && (i === from || WS.has(b[i - 1])) && (i + 2 >= b.length || WS.has(b[i + 2]) || DELIM.has(b[i + 2])) && looksLikeContent(b, i + 2)) {
      return i > from && WS.has(b[i - 1]) ? i - 1 : i;
    }
  }
  return b.length;
}

const hexVal = (c: number) => (c >= 48 && c <= 57 ? c - 48 : c >= 65 && c <= 70 ? c - 55 : c >= 97 && c <= 102 ? c - 87 : -1);
function latin1(b: Uint8Array): string {
  let s = "";
  for (let i = 0; i < b.length; i++) s += String.fromCharCode(b[i]);
  return s;
}

// ---------- Ghi ----------

const enc = new TextEncoder();

function fmtNum(n: number): string {
  if (!Number.isFinite(n)) return "0";
  if (Number.isInteger(n)) return String(n);
  const s = n.toFixed(5).replace(/0+$/, "").replace(/\.$/, "");
  return s === "-0" ? "0" : s;
}

function nameOut(v: string): string {
  let s = "/";
  for (const ch of v) {
    const c = ch.charCodeAt(0);
    s += c < 0x21 || c > 0x7e || DELIM.has(c) || c === 0x23 ? `#${c.toString(16).padStart(2, "0")}` : ch;
  }
  return s;
}

export function serializeOperand(o: Operand): string {
  switch (o.t) {
    case "num":
      return o.raw ?? fmtNum(o.v);
    case "name":
      return nameOut(o.v);
    case "str":
      return `<${Array.from(o.bytes, (x) => x.toString(16).padStart(2, "0")).join("")}>`;
    case "arr":
      return `[${o.items.map(serializeOperand).join(" ")}]`;
    case "dict":
      return `<<${o.entries.map(([k, v]) => `${nameOut(k)} ${serializeOperand(v)}`).join(" ")}>>`;
    case "bool":
      return o.v ? "true" : "false";
    case "null":
      return "null";
  }
}

/** Một toán tử mới (hoặc đã sửa) → byte. */
export function serializeOp(op: Pick<ContentOp, "op" | "operands" | "inlineData">): Uint8Array {
  if (op.op === "BI") {
    const d = op.operands[0];
    const head = enc.encode(`BI ${d && d.t === "dict" ? d.entries.map(([k, v]) => `${nameOut(k)} ${serializeOperand(v)}`).join(" ") : ""} ID `);
    const data = op.inlineData ?? new Uint8Array();
    const tail = enc.encode("\nEI");
    const out = new Uint8Array(head.length + data.length + tail.length);
    out.set(head, 0);
    out.set(data, head.length);
    out.set(tail, head.length + data.length);
    return out;
  }
  return enc.encode([...op.operands.map(serializeOperand), op.op].join(" "));
}

/**
 * Dựng lại luồng nội dung: toán tử có trong `replaced` dùng nội dung mới (mảng rỗng = xóa),
 * mọi toán tử khác chép NGUYÊN VĂN byte gốc (kể cả khoảng trắng/chú thích phía trước).
 */
export function rebuildContent(src: Uint8Array, ops: ContentOp[], replaced: Map<number, Array<Pick<ContentOp, "op" | "operands" | "inlineData">>>): Uint8Array {
  const parts: Uint8Array[] = [];
  let at = 0;
  const nl = enc.encode("\n");
  ops.forEach((op, i) => {
    const rep = replaced.get(i);
    if (!rep) return;
    parts.push(src.subarray(at, op.start));
    for (const r of rep) {
      parts.push(nl, serializeOp(r));
    }
    if (rep.length) parts.push(nl);
    at = op.end;
  });
  parts.push(src.subarray(at));
  let n = 0;
  for (const p of parts) n += p.length;
  const out = new Uint8Array(n);
  let o = 0;
  for (const p of parts) {
    out.set(p, o);
    o += p.length;
  }
  return out;
}

// ---------- Ma trận (quy ước PDF: vector hàng, p' = p × M) ----------

export type Mat = [number, number, number, number, number, number];
export const IDENTITY: Mat = [1, 0, 0, 1, 0, 0];

/** m1 × m2: áp m1 trước rồi m2. */
export function mul(m1: Mat, m2: Mat): Mat {
  const [a, b, c, d, e, f] = m1;
  const [A, B, C, D, E, F] = m2;
  return [a * A + b * C, a * B + b * D, c * A + d * C, c * B + d * D, e * A + f * C + E, e * B + f * D + F];
}

export function apply(m: Mat, x: number, y: number): [number, number] {
  return [x * m[0] + y * m[2] + m[4], x * m[1] + y * m[3] + m[5]];
}

export function invert(m: Mat): Mat | null {
  const [a, b, c, d, e, f] = m;
  const det = a * d - b * c;
  if (!Number.isFinite(det) || Math.abs(det) < 1e-12) return null;
  return [d / det, -b / det, -c / det, a / det, (c * f - d * e) / det, (b * e - a * f) / det];
}

export const nums = (ops: Operand[]): number[] => ops.map((o) => (o.t === "num" ? o.v : NaN));

export function matOf(operands: Operand[]): Mat | null {
  const n = nums(operands);
  if (n.length < 6) return null;
  const m = n.slice(-6) as Mat;
  return m.every(Number.isFinite) ? m : null;
}
