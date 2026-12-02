/**
 * Bảng mã tiếng Việt cũ → Unicode.
 * Văn bản cũ thường được đọc như windows-1252/latin1, nên ta làm việc theo "byte" 0x00–0xFF:
 * mỗi ký tự JS được quy về byte gốc (kể cả các ký tự cp1252 0x80–0x9F như ’ “ …).
 */

/** Ký tự cp1252 ở vùng 0x80–0x9F → byte. */
const CP1252_EXTRA: Record<number, number> = {
  0x20ac: 0x80, 0x201a: 0x82, 0x0192: 0x83, 0x201e: 0x84, 0x2026: 0x85, 0x2020: 0x86, 0x2021: 0x87, 0x02c6: 0x88,
  0x2030: 0x89, 0x0160: 0x8a, 0x2039: 0x8b, 0x0152: 0x8c, 0x017d: 0x8e, 0x2018: 0x91, 0x2019: 0x92, 0x201c: 0x93,
  0x201d: 0x94, 0x2022: 0x95, 0x2013: 0x96, 0x2014: 0x97, 0x02dc: 0x98, 0x2122: 0x99, 0x0161: 0x9a, 0x203a: 0x9b,
  0x0153: 0x9c, 0x017e: 0x9e, 0x0178: 0x9f,
};
const BYTE_TO_CP1252: Record<number, number> = Object.fromEntries(Object.entries(CP1252_EXTRA).map(([u, b]) => [b, Number(u)]));

/** Byte gốc của một ký tự (hoặc -1 nếu không thuộc cp1252/latin1). */
export function byteOf(cp: number): number {
  if (cp <= 0xff) return cp;
  return CP1252_EXTRA[cp] ?? -1;
}

/** Ký tự hiển thị khi một byte được đọc theo windows-1252. */
export function charOfByte(b: number): string {
  return String.fromCodePoint(b >= 0x80 && b <= 0x9f ? BYTE_TO_CP1252[b] ?? b : b);
}

/** Nguyên âm gốc và chỉ số dấu thanh: 0 không dấu, 1 sắc, 2 huyền, 3 hỏi, 4 ngã, 5 nặng. */
export const BASES = ["a", "ă", "â", "e", "ê", "i", "o", "ô", "ơ", "u", "ư", "y"] as const;
export type Base = (typeof BASES)[number];
const TONE_MARKS = ["", "́", "̀", "̉", "̃", "̣"];

/** Chữ Unicode NFC từ nguyên âm gốc + dấu thanh. */
export function toned(base: string, tone: number): string {
  return (base + TONE_MARKS[tone]).normalize("NFC");
}

/** Tách chữ có dấu thành { base (giữ mũ/móc/trăng), tone }. */
export function splitTone(ch: string): { base: string; tone: number } {
  const d = ch.normalize("NFD");
  let tone = 0;
  let rest = "";
  for (const c of d) {
    const i = TONE_MARKS.indexOf(c);
    if (i > 0) tone = i;
    else rest += c;
  }
  return { base: rest.normalize("NFC"), tone };
}

// ---------- TCVN3 (ABC) ----------
/** Bảng TCVN 5712:1993 (VN3): mỗi nguyên âm gốc → [không dấu, sắc, huyền, hỏi, ngã, nặng]. */
const TCVN3_VOWELS: Record<Base, (number | string)[]> = {
  a: ["a", 0xb8, 0xb5, 0xb6, 0xb7, 0xb9],
  ă: [0xa8, 0xbe, 0xbb, 0xbc, 0xbd, 0xc6],
  â: [0xa9, 0xca, 0xc7, 0xc8, 0xc9, 0xcb],
  e: ["e", 0xd0, 0xcc, 0xce, 0xcf, 0xd1],
  ê: [0xaa, 0xd5, 0xd2, 0xd3, 0xd4, 0xd6],
  i: ["i", 0xdd, 0xd7, 0xd8, 0xdc, 0xde],
  o: ["o", 0xe3, 0xdf, 0xe1, 0xe2, 0xe4],
  ô: [0xab, 0xe8, 0xe5, 0xe6, 0xe7, 0xe9],
  ơ: [0xac, 0xed, 0xea, 0xeb, 0xec, 0xee],
  u: ["u", 0xf3, 0xef, 0xf1, 0xf2, 0xf4],
  ư: [0xad, 0xf8, 0xf5, 0xf6, 0xf7, 0xf9],
  y: ["y", 0xfd, 0xfa, 0xfb, 0xfc, 0xfe],
};
const TCVN3_UPPER: Record<number, string> = { 0xa1: "Ă", 0xa2: "Â", 0xa3: "Ê", 0xa4: "Ô", 0xa5: "Ơ", 0xa6: "Ư", 0xa7: "Đ" };

/** byte TCVN3 → chữ Unicode. */
export const TCVN3_DECODE: Map<number, string> = (() => {
  const m = new Map<number, string>();
  for (const base of BASES) {
    TCVN3_VOWELS[base].forEach((v, tone) => {
      if (typeof v === "number") m.set(v, toned(base, tone));
    });
  }
  m.set(0xae, "đ");
  for (const [b, c] of Object.entries(TCVN3_UPPER)) m.set(Number(b), c);
  return m;
})();

/** chữ Unicode → byte TCVN3 (chữ hoa có dấu thanh không có trong VN3 → mã chữ thường). */
export const TCVN3_ENCODE: Map<string, number> = (() => {
  const m = new Map<string, number>();
  for (const [b, c] of TCVN3_DECODE) m.set(c, b);
  return m;
})();

// ---------- VNI (VNI-Windows / VNI-Times) ----------
/** Ký tự bổ trợ VNI (sau nguyên âm gốc). Mỗi mục: [thường, HOA]. */
export const VNI_TONE: [string, string][] = [
  ["", ""],
  ["ù", "Ù"], // sắc
  ["ø", "Ø"], // huyền
  ["û", "Û"], // hỏi
  ["õ", "Õ"], // ngã
  ["ï", "Ï"], // nặng
];
/** Mũ (â ê ô) kèm dấu: [không, sắc, huyền, hỏi, ngã, nặng]. */
export const VNI_CIRC: [string, string][] = [
  ["â", "Â"],
  ["á", "Á"],
  ["à", "À"],
  ["å", "Å"],
  ["ã", "Ã"],
  ["ä", "Ä"],
];
/** Trăng (ă) kèm dấu. */
export const VNI_BREVE: [string, string][] = [
  ["ê", "Ê"],
  ["é", "É"],
  ["è", "È"],
  ["ú", "Ú"],
  ["ü", "Ü"],
  ["ë", "Ë"],
];
/** Chữ i có dấu là một ký tự riêng. */
export const VNI_I: [string, string][] = [
  ["i", "I"],
  ["í", "Í"],
  ["ì", "Ì"],
  ["æ", "Æ"],
  ["ó", "Ó"],
  ["ò", "Ò"],
];
export const VNI_SINGLE: Record<string, string> = { ô: "ơ", Ô: "Ơ", ö: "ư", Ö: "Ư", ñ: "đ", Ñ: "Đ", î: "ỵ", Î: "Ỵ" };

/** Bảng giải mã VNI: chuỗi (1–2 ký tự) → chữ Unicode. Chữ hoa/thường theo chữ gốc. */
export const VNI_DECODE: Map<string, string> = (() => {
  const m = new Map<string, string>();
  const put = (seq: string, out: string) => {
    if (!m.has(seq)) m.set(seq, out);
  };
  const addForBase = (lowerBase: string, upperBase: string, shape: "" | "circ" | "breve", target: string) => {
    for (let tone = 0; tone < 6; tone++) {
      const out = toned(target, tone);
      const table = shape === "circ" ? VNI_CIRC : shape === "breve" ? VNI_BREVE : VNI_TONE;
      if (shape === "" && tone === 0) continue;
      for (const mod of table[tone]) {
        put(lowerBase + mod, out);
        put(upperBase + mod, out.toUpperCase());
      }
    }
  };
  for (const v of ["a", "e", "o", "u", "y"]) addForBase(v, v.toUpperCase(), "", v);
  addForBase("a", "A", "circ", "â");
  addForBase("e", "E", "circ", "ê");
  addForBase("o", "O", "circ", "ô");
  addForBase("a", "A", "breve", "ă");
  // ơ ư là một ký tự, kèm dấu thanh bằng ký tự bổ trợ
  for (const [seqL, seqU, target] of [["ô", "Ô", "ơ"], ["ö", "Ö", "ư"]] as const) {
    for (let tone = 1; tone < 6; tone++) {
      for (const mod of VNI_TONE[tone]) {
        put(seqL + mod, toned(target, tone));
        put(seqU + mod, toned(target, tone).toUpperCase());
      }
    }
  }
  for (let tone = 1; tone < 6; tone++) {
    put(VNI_I[tone][0], toned("i", tone));
    put(VNI_I[tone][1], toned("i", tone).toUpperCase());
  }
  for (const [k, v] of Object.entries(VNI_SINGLE)) put(k, v);
  return m;
})();
