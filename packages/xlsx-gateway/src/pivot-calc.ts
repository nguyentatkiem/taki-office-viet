/* =====================================================================
 * Trường tính toán của PivotTable (calculated field): công thức trên TÊN trường nguồn, như Excel.
 * Excel áp công thức lên TỔNG của các trường được tham chiếu trong từng nhóm (vd. =Tiền/SL → tổng tiền / tổng SL).
 * Cú pháp: số, + - * / ^, ngoặc, dấu trừ một ngôi, tên trường (không dấu cách) hoặc 'Tên có dấu cách'.
 * ===================================================================== */

export type CalcNode =
  | { k: "num"; v: number }
  | { k: "field"; f: number }
  | { k: "neg"; a: CalcNode }
  | { k: "op"; op: "+" | "-" | "*" | "/" | "^"; a: CalcNode; b: CalcNode };

export type CalcParse = { ok: true; node: CalcNode; refs: number[] } | { ok: false; error: string };

const norm = (s: string) => s.normalize("NFC").trim().toLocaleLowerCase("vi");

/** Phân tích công thức theo danh sách tên trường nguồn (không phân biệt hoa thường). */
export function parseCalcFormula(formula: string, headers: string[]): CalcParse {
  // Chuẩn hóa NFC: tên trường gõ bằng bộ gõ tổ hợp (NFD) vẫn khớp tiêu đề.
  const src = formula.normalize("NFC").trim().replace(/^=/, "");
  if (!src) return { ok: false, error: "Công thức trống" };
  if (src.length > 2000) return { ok: false, error: "Công thức quá dài" };
  const byName = new Map<string, number>();
  headers.forEach((h, i) => {
    const k = norm(h);
    if (k && !byName.has(k)) byName.set(k, i);
  });
  let i = 0;
  const refs = new Set<number>();
  const ws = () => {
    while (i < src.length && /\s/.test(src[i])) i++;
  };
  const fail = (m: string): never => {
    throw new Error(m);
  };
  const primary = (depth: number): CalcNode => {
    if (depth > 100) fail("Công thức lồng quá sâu");
    ws();
    const ch = src[i];
    if (ch === "(") {
      i++;
      const n = expr(depth + 1);
      ws();
      if (src[i] !== ")") fail("Thiếu dấu )");
      i++;
      return n;
    }
    if (ch === "-" || ch === "+") {
      i++;
      const a = primary(depth + 1);
      return ch === "-" ? { k: "neg", a } : a;
    }
    if (ch === "'") {
      let j = i + 1;
      let name = "";
      for (;;) {
        if (j >= src.length) fail("Thiếu dấu ' đóng tên trường");
        if (src[j] === "'") {
          if (src[j + 1] === "'") {
            name += "'";
            j += 2;
            continue;
          }
          break;
        }
        name += src[j++];
      }
      i = j + 1;
      return field(name);
    }
    const num = /^(\d+(?:[.,]\d+)?|[.,]\d+)(?:[eE][+-]?\d+)?/.exec(src.slice(i));
    if (num && !/^[\p{L}\p{M}_]/u.test(src.slice(i + num[0].length))) {
      i += num[0].length;
      return { k: "num", v: Number(num[0].replace(",", ".")) };
    }
    const id = /^[\p{L}\p{M}\p{N}_.]+/u.exec(src.slice(i));
    if (id) {
      i += id[0].length;
      return field(id[0]);
    }
    return fail(ch === undefined ? "Công thức chưa kết thúc" : `Ký tự không hợp lệ: ${ch}`);
  };
  const field = (name: string): CalcNode => {
    const f = byName.get(norm(name));
    if (f === undefined) fail(`Không có trường “${name}” trong vùng nguồn`);
    refs.add(f!);
    return { k: "field", f: f! };
  };
  // Lũy thừa kết hợp trái như Excel: 2^3^2 = (2^3)^2 = 64.
  const power = (depth: number): CalcNode => {
    let a = primary(depth);
    for (;;) {
      ws();
      if (src[i] !== "^") return a;
      i++;
      a = { k: "op", op: "^", a, b: primary(depth + 1) };
    }
  };
  const term = (depth: number): CalcNode => {
    let a = power(depth);
    for (;;) {
      ws();
      const op = src[i];
      if (op !== "*" && op !== "/") return a;
      i++;
      a = { k: "op", op, a, b: power(depth) };
    }
  };
  const expr = (depth: number): CalcNode => {
    let a = term(depth);
    for (;;) {
      ws();
      const op = src[i];
      if (op !== "+" && op !== "-") return a;
      i++;
      a = { k: "op", op, a, b: term(depth) };
    }
  };
  try {
    const node = expr(0);
    ws();
    if (i < src.length) fail(`Thừa ký tự: ${src.slice(i, i + 10)}`);
    return { ok: true, node, refs: [...refs] };
  } catch (e) {
    return { ok: false, error: (e as Error).message };
  }
}

/** Tính công thức; trả về số hoặc mã lỗi Excel. */
export function evalCalc(n: CalcNode, valueOf: (f: number) => number): number | "#DIV/0!" | "#NUM!" {
  const go = (x: CalcNode): number => {
    switch (x.k) {
      case "num":
        return x.v;
      case "field":
        return valueOf(x.f);
      case "neg":
        return -go(x.a);
      case "op": {
        const a = go(x.a);
        const b = go(x.b);
        if (x.op === "/" && b === 0) throw new Error("#DIV/0!");
        const r = x.op === "+" ? a + b : x.op === "-" ? a - b : x.op === "*" ? a * b : x.op === "/" ? a / b : Math.pow(a, b);
        if (!Number.isFinite(r)) throw new Error("#NUM!");
        return r;
      }
    }
  };
  try {
    return go(n);
  } catch (e) {
    return (e as Error).message === "#DIV/0!" ? "#DIV/0!" : "#NUM!";
  }
}

/** Tên trường theo cú pháp công thức Excel: trích nháy đơn khi có ký tự ngoài chữ/số/_/. */
export function calcFieldName(name: string): string {
  // Tên giống địa chỉ ô (A1, R1C1), giá trị logic hoặc có ký tự đặc biệt → đặt trong nháy đơn để Excel không hiểu nhầm.
  const plain = /^[\p{L}_][\p{L}\p{M}\p{N}_.]*$/u.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name) && !/^R\d*C\d*$/i.test(name) && !/^(TRUE|FALSE)$/i.test(name);
  return plain ? name : `'${name.replace(/'/g, "''")}'`;
}

/** Viết lại công thức theo tên trường hiện tại (chuẩn hóa để ghi vào tệp). */
export function calcToString(n: CalcNode, headers: string[]): string {
  const prec = (x: CalcNode) => (x.k === "op" ? (x.op === "+" || x.op === "-" ? 1 : x.op === "^" ? 3 : 2) : 4);
  const go = (x: CalcNode): string => {
    switch (x.k) {
      case "num":
        return String(x.v);
      case "field":
        return calcFieldName(headers[x.f] ?? `#${x.f}`);
      case "neg":
        return `-${prec(x.a) < 4 ? `(${go(x.a)})` : go(x.a)}`;
      case "op": {
        const p = prec(x);
        const l = prec(x.a) < p ? `(${go(x.a)})` : go(x.a);
        const r = prec(x.b) < p || (prec(x.b) === p && x.op !== "+" && x.op !== "*") ? `(${go(x.b)})` : go(x.b);
        // Dấu trừ một ngôi bên trái lũy thừa: Excel tính -2^2 = 4 nên giữ ngoặc rõ ràng.
        return `${l}${x.op}${r}`;
      }
    }
  };
  return go(n);
}
