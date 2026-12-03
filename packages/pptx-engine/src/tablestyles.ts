/* =====================================================================
 * Kiểu bảng PowerPoint (a:tableStyleId): danh mục kiểu dựng sẵn (GUID của Office) và
 * định nghĩa đọc từ ppt/tableStyles.xml. Dùng để tính màu nền/chữ/viền hiển thị của từng ô
 * theo vị trí (hàng tiêu đề, hàng tổng, cột đầu/cuối, hàng/cột xen kẽ).
 * Màu theo theme (accentN, dk1…) được tính lại khi đổi theme.
 * ===================================================================== */

import { attr, child, els, type XEl } from "./xml";

/** Màu trong kiểu bảng: theo theme (s) hoặc hex, kèm biến đổi DrawingML (tint, shade, lumMod, lumOff, alpha). */
export interface StyleColor {
  s?: string;
  hex?: string;
  m?: [string, number][];
}

export type TableStyleSide = "left" | "right" | "top" | "bottom" | "insideH" | "insideV";

export interface TablePartStyle {
  /** undefined = không quy định; null = không tô. */
  fill?: StyleColor | null;
  text?: StyleColor;
  bold?: boolean;
  italic?: boolean;
  borders?: Partial<Record<TableStyleSide, { c: StyleColor; w: number } | null>>;
}

export type TableStylePart = "wholeTbl" | "band1H" | "band2H" | "band1V" | "band2V" | "lastCol" | "firstCol" | "lastRow" | "firstRow";

export interface TableStyleDef {
  id: string;
  name: string;
  parts: Partial<Record<TableStylePart, TablePartStyle>>;
}

export interface TableStyleFlags {
  firstRow: boolean;
  bandRow: boolean;
  firstCol?: boolean;
  lastRow?: boolean;
  lastCol?: boolean;
  bandCol?: boolean;
}

/* ---------- Danh mục kiểu dựng sẵn ---------- */

type Family = "themed1" | "themed2" | "light1" | "light2" | "light3" | "medium1" | "medium2" | "medium3" | "medium4" | "dark1" | "dark2";
const FAMILY_NAME: Record<Family, string> = {
  themed1: "Kiểu chủ đề 1",
  themed2: "Kiểu chủ đề 2",
  light1: "Kiểu nhạt 1",
  light2: "Kiểu nhạt 2",
  light3: "Kiểu nhạt 3",
  medium1: "Kiểu vừa 1",
  medium2: "Kiểu vừa 2",
  medium3: "Kiểu vừa 3",
  medium4: "Kiểu vừa 4",
  dark1: "Kiểu tối 1",
  dark2: "Kiểu tối 2",
};
/** GUID theo thứ tự: [không nhấn, nhấn 1..6] (kiểu chủ đề không có biến thể "không nhấn"). */
const FAMILY_IDS: Record<Family, (string | null)[]> = {
  themed1: ["2D5ABB26-0587-4C30-8999-92F81FD0307C", "3C2FFA5D-87B4-456A-9821-1D502468CF0F", "284E427A-3D55-4303-BF80-6455036E1DE7", "69C7853C-536D-4A76-A0AE-DD22124D55A5", "775DCB02-9BB8-47FD-8907-85C794F793BA", "35758FB7-9AC5-4552-8A53-C91805E547FA", "08FB837D-C827-4EFA-A057-4D05807E0F7C"],
  themed2: ["5940675A-B579-460E-94D1-54222C63F5DA", "D113A9D2-9D6B-4929-AA2D-F23B5EE8CBE7", "18603FDC-E32A-4AB5-989C-0864C3EAD2B8", "306799F8-075E-4A3A-A7F6-7FBC6576F1A4", "E269D01E-BC32-4049-B463-5C60D7B0CCD2", "327F97BB-C833-4FB7-BDE5-3F7075034690", "638B1855-1B75-4FBE-930C-398BA8C253C6"],
  light1: ["9D7B26C5-4107-4FEC-AEDC-1716B250A1EF", "3B4B98B0-60AC-42C2-AFA5-B58CD77FA1E5", "0E3FDE45-AF77-4B5C-9715-49D594BDF05E", "C083E6E3-FA7D-4D7B-A595-EF9225AFEA82", "D27102A9-8310-4765-A935-A1911B00CA55", "5FD0F851-EC5A-4D38-B0AD-8093EC10F338", "68D230F3-CF80-4859-8CE7-A43EE81993B5"],
  light2: ["7E9639D4-E3E2-4D34-9284-5A2195B3D0D7", "69012ECD-51FC-41F1-AA8D-1B2483CD663E", "72833802-FEF1-4C79-8D5D-14CF1EAF98D9", "F2DE63D5-997A-4646-A377-4702673A728D", "17292A2E-F333-43FB-9621-5CBBE7FDCDCB", "5A111915-BE36-4E01-A7E5-04B1672EAD32", "912C8C85-51F0-491E-9774-3900AFEF0FD7"],
  light3: ["616DA210-FB5B-4158-B5E0-FEB733F419BA", "BC89EF96-8CEA-46FF-86C4-4CE0E7609802", "5DA37D80-6434-44D0-A028-1B22A696006F", "8799B23B-EC83-4686-B30A-512413B5E67A", "ED083AE6-46FA-4A59-8FB0-9F97EB10719F", "BDBED569-4797-4DF1-A0F4-6AAB3CD982D8", "E8B1032C-EA38-4F05-BA0D-38AFFFC7BED3"],
  medium1: ["793D81CF-94F2-401A-BA57-92F5A7B2D0C5", "B301B821-A1FF-4177-AEE7-76D212191A09", "9DCAF9ED-07DC-4A11-8D7F-57B35C25682E", "1FECB4D8-DB02-4DC6-A0A2-4F2EBAE1DC90", "1E171933-4619-4E11-9A3F-F7608DF75F80", "FABFCF23-3B69-468F-B69F-88F6DE6A72F2", "10A1B5D5-9B99-4C35-A422-299274C87663"],
  medium2: ["073A0DAA-6AF3-43AB-8588-CEC1D06C72B9", "5C22544A-7EE6-4342-B048-85BDC9FD1C3A", "21E4AEA4-8DFA-4A89-87EB-49C32662AFE0", "F5AB1C69-6EDB-4FF4-983F-18BD219EF322", "00A15C55-8517-42AA-B614-E9B94910E393", "7DF18680-E054-41AD-8BC1-D1AEF772440D", "93296810-A885-4BE3-A3E7-6D5BEEA58F35"],
  medium3: ["8EC20E35-A176-4012-BC5E-935CFFF8708E", "6E25E649-3F16-4E02-A733-19D2CDBF48F0", "85BE263C-DBD7-4A20-BB59-AAB30ACAA65A", "EB344D84-9AFB-497E-A393-DC336BA19D2E", "EB9631B5-78F2-41C9-869B-9F39066F8104", "74C1A8A3-306A-4EB7-A6B1-4F7E0EB9C5D6", "2A488322-F2BA-4B5B-9748-0D474271808F"],
  medium4: ["D7AC3CCA-C797-4891-BE02-D94E43425B78", "69CF1AB2-1976-4502-BF36-3FF5EA218861", "8A107856-5554-42FB-B03E-39F5DBC370BA", "0505E3EF-67EA-436B-97B2-0124C06EBD24", "C4B1156A-380E-4F78-BDF5-A606A8083BF9", "22838BEF-8BB2-4498-84A7-C5851F593DF1", "16D9F66E-5EB9-4882-86FB-DCBF35E3C3E4"],
  dark2: ["5202B0CA-FC54-4496-8BCA-5EF66A818D29", "0660B408-B3CF-4A94-85FC-2B1E0A45F4A2", null, "91EBBBCC-DAD2-459C-BE2E-F6DE35CF9A28", null, "46F890A9-2807-4EBB-B81D-B2AA78EC7F39", null],
  dark1: ["E8034E78-7F5D-4C2E-B375-FC64B27BC917", "125E5076-3810-47DD-B79F-674D7AD40C01", "37CE84F3-28C3-443E-9E96-99CF82512B78", "D03447BB-5D67-496B-8E87-E561075AD55C", "E929F9F4-4A8F-4326-A1B4-22849713DDAB", "8FD4443E-F989-4FC4-A0C8-D5A2AF1F390B", "AF606853-7671-496A-8E4F-DF71F8EC918B"],
};
export const NO_STYLE_NO_GRID = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}";
export const NO_STYLE_TABLE_GRID = "{5940675A-B579-460E-94D1-54222C63F5DA}";
/** Kiểu mặc định của PowerPoint khi chèn bảng (Kiểu vừa 2 – Nhấn 1). */
export const DEFAULT_TABLE_STYLE = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}";

const C = (s: string, ...m: [string, number][]): StyleColor => (m.length ? { s, m } : { s });
const B = (c: StyleColor, w = 12700) => ({ c, w });
const all = (c: StyleColor, w = 12700) => ({ left: B(c, w), right: B(c, w), top: B(c, w), bottom: B(c, w), insideH: B(c, w), insideV: B(c, w) });
const LT = C("lt1");
const DK = C("dk1");

/**
 * Định nghĩa kiểu dựng sẵn theo bảng kiểu chuẩn của Office (presetTableStyles; đối chiếu với
 * predefined-table-styles.cxx của LibreOffice): màu theo theme + tint/shade/alpha, viền 1 pt.
 * `x` = "" cho biến thể không nhấn.
 */
function familyParts(f: Family, x: string): TableStyleDef["parts"] {
  const has = x !== "";
  const c = (k: string, m?: [string, number]) => (m ? C(k, m) : C(k));
  const edges = (k: StyleColor, sides: TableStyleSide[]) => Object.fromEntries(sides.map((sd) => [sd, B(k)])) as TablePartStyle["borders"];
  const box: TableStyleSide[] = ["left", "right", "top", "bottom"];
  const box6: TableStyleSide[] = ["left", "right", "top", "bottom", "insideH", "insideV"];
  switch (f) {
    case "themed1": {
      if (!has) return { wholeTbl: { text: C("tx1") }, band1H: { fill: C("tx1", ["alpha", 40000]) }, band1V: { fill: C("tx1", ["alpha", 40000]) } };
      const X = c(x);
      const side5 = edges(X, ["left", "right", "top", "bottom", "insideH"]);
      return {
        wholeTbl: { text: DK, borders: edges(X, box6) },
        band1H: { fill: C(x, ["alpha", 40000]) },
        band1V: { fill: C(x, ["alpha", 40000]) },
        firstRow: { text: LT, bold: true, fill: X, borders: { left: B(X), right: B(X), top: B(X), bottom: B(LT) } },
        lastRow: { bold: true, borders: edges(X, box) },
        firstCol: { bold: true, borders: side5 },
        lastCol: { bold: true, borders: side5 },
      };
    }
    case "themed2": {
      if (!has) {
        const t = C("tx1", ["tint", 50000]);
        return {
          wholeTbl: { borders: { left: B(t), right: B(t), top: B(t), bottom: B(t), insideH: B(C("tx1")), insideV: B(C("tx1")) } },
          band1H: { fill: C("tx1", ["alpha", 20000]) },
          band1V: { fill: C("tx1", ["alpha", 20000]) },
        };
      }
      const t = C(x, ["tint", 50000]);
      return {
        // Nền bảng (tblBg fillRef) = màu nhấn.
        wholeTbl: { fill: c(x), text: LT, borders: { left: B(t), right: B(t), top: B(t), bottom: B(t) } },
        band1H: { fill: C("lt1", ["alpha", 20000]) },
        band1V: { fill: C("lt1", ["alpha", 20000]) },
        firstRow: { text: LT, bold: true, borders: { bottom: B(LT) } },
        lastRow: { bold: true, borders: { top: B(LT) } },
        firstCol: { bold: true, borders: { right: B(LT) } },
        lastCol: { bold: true, borders: { left: B(LT) } },
      };
    }
    case "light1": {
      const n = has ? x : "tx1";
      const N = c(n);
      return {
        wholeTbl: { text: C("tx1"), borders: { top: B(N), bottom: B(N) } },
        band1H: { fill: C(n, ["alpha", 20000]) },
        band1V: { fill: C(n, ["alpha", 20000]) },
        firstRow: { text: C("tx1"), bold: true, borders: { bottom: B(N) } },
        lastRow: { bold: true, borders: { top: B(N) } },
        firstCol: { text: C("tx1"), bold: true },
        lastCol: { text: C("tx1"), bold: true },
      };
    }
    case "light2": {
      const n = has ? x : "tx1";
      const N = c(n);
      return {
        wholeTbl: { text: C("tx1"), borders: edges(N, box) },
        band1H: { borders: { top: B(N), bottom: B(N) } },
        band1V: { borders: { left: B(N), right: B(N) } },
        band2V: { borders: { left: B(N), right: B(N) } },
        firstRow: { text: C("bg1"), bold: true, fill: N },
        lastRow: { bold: true, borders: { top: B(N) } },
        firstCol: { bold: true },
        lastCol: { bold: true },
      };
    }
    case "light3": {
      const n = has ? x : "tx1";
      const N = c(n);
      return {
        wholeTbl: { text: C("tx1"), borders: edges(N, box6) },
        band1H: { fill: C(n, ["alpha", 20000]) },
        band1V: { fill: C(n, ["alpha", 20000]) },
        firstRow: { text: N, bold: true, borders: { bottom: B(N) } },
        lastRow: { bold: true, borders: { top: B(N) } },
        firstCol: { bold: true },
        lastCol: { bold: true },
      };
    }
    case "medium1": {
      const n = has ? x : "dk1";
      const N = c(n);
      return {
        wholeTbl: { text: DK, fill: LT, borders: edges(N, ["left", "right", "top", "bottom", "insideH"]) },
        band1H: { fill: C(n, ["tint", 20000]) },
        band1V: { fill: C(n, ["tint", 20000]) },
        firstRow: { text: LT, bold: true, fill: N },
        lastRow: { bold: true, fill: LT, borders: { top: B(N) } },
        firstCol: { bold: true },
        lastCol: { bold: true },
      };
    }
    case "medium2": {
      const n = has ? x : "dk1";
      const N = c(n);
      return {
        wholeTbl: { text: DK, fill: C(n, ["tint", 20000]), borders: edges(LT, box6) },
        band1H: { fill: C(n, ["tint", 40000]) },
        band1V: { fill: C(n, ["tint", 40000]) },
        firstRow: { text: LT, bold: true, fill: N, borders: { bottom: B(LT) } },
        lastRow: { text: LT, bold: true, fill: N, borders: { top: B(LT) } },
        firstCol: { text: LT, bold: true, fill: N },
        lastCol: { text: LT, bold: true, fill: N },
      };
    }
    case "medium3": {
      const n = has ? x : "dk1";
      const N = c(n);
      return {
        wholeTbl: { text: DK, fill: LT, borders: { top: B(DK), bottom: B(DK) } },
        band1H: { fill: C("dk1", ["tint", 20000]) },
        band1V: { fill: C("dk1", ["tint", 20000]) },
        firstRow: { text: LT, bold: true, fill: N, borders: { bottom: B(DK) } },
        lastRow: { bold: true, fill: LT, borders: { top: B(DK) } },
        firstCol: { text: LT, bold: true, fill: N },
        lastCol: { text: LT, bold: true, fill: N },
      };
    }
    case "medium4": {
      const n = has ? x : "dk1";
      const N = c(n);
      return {
        wholeTbl: { text: DK, fill: C(n, ["tint", 20000]), borders: edges(N, box6) },
        band1H: { fill: C(n, ["tint", 40000]) },
        band1V: { fill: C(n, ["tint", 40000]) },
        firstRow: { text: N, bold: true, fill: C(n, ["tint", 20000]) },
        lastRow: { bold: true, fill: C("dk1", ["tint", 20000]), borders: { top: B(DK) } },
        firstCol: { bold: true },
        lastCol: { bold: true },
      };
    }
    case "dark1": {
      // Nền tối: không nhấn = dk1 làm sáng (tint), có nhấn = màu nhấn làm tối (shade). Chữ sáng (lt1).
      const n = has ? x : "dk1";
      const m = has ? "shade" : "tint";
      return {
        wholeTbl: { text: LT, fill: C(n, [m, 20000]) },
        band1H: { fill: C(n, [m, 40000]) },
        band1V: { fill: C(n, [m, 40000]) },
        firstRow: { text: LT, bold: true, fill: DK, borders: { bottom: B(LT) } },
        lastRow: { bold: true, fill: c(n), borders: { top: B(LT) } },
        firstCol: { bold: true, fill: C(n, [m, 60000]), borders: { right: B(LT) } },
        lastCol: { bold: true, fill: C(n, [m, 60000]), borders: { left: B(LT) } },
      };
    }
    case "dark2": {
      const n = has ? x : "dk1";
      const head = ({ "": "dk1", accent1: "accent2", accent3: "accent4", accent5: "accent6" } as Record<string, string>)[x] ?? n;
      return {
        wholeTbl: { text: DK, fill: C(n, ["tint", 20000]) },
        band1H: { fill: C(n, ["tint", 40000]) },
        band1V: { fill: C(n, ["tint", 40000]) },
        firstRow: { text: LT, bold: true, fill: c(head) },
        lastRow: { bold: true, fill: C(n, ["tint", 20000]), borders: { top: B(DK) } },
        firstCol: { bold: true },
        lastCol: { bold: true },
      };
    }
  }
}

export interface BuiltinTableStyle {
  id: string;
  name: string;
  family: string;
  /** 0 = không nhấn (dk1), 1..6 = accent1..6. */
  accent: number;
}

/** Kiểu dựng sẵn theo thứ tự hiển thị trong thư viện (giống PowerPoint: Nhạt, Vừa, Tối, Chủ đề). */
export const BUILTIN_TABLE_STYLES: BuiltinTableStyle[] = (() => {
  const out: BuiltinTableStyle[] = [
    { id: NO_STYLE_NO_GRID, name: "Không kiểu, không lưới", family: "Không kiểu", accent: 0 },
    { id: NO_STYLE_TABLE_GRID, name: "Không kiểu, lưới bảng", family: "Không kiểu", accent: 0 },
  ];
  for (const f of ["light1", "light2", "light3", "medium1", "medium2", "medium3", "medium4", "dark1", "dark2", "themed1", "themed2"] as Family[]) {
    FAMILY_IDS[f].forEach((g, i) => {
      // “Không kiểu” (Themed-Style-1/2 không nhấn) đã có ở đầu danh sách.
      if (g && `{${g}}` !== NO_STYLE_NO_GRID && `{${g}}` !== NO_STYLE_TABLE_GRID) out.push({ id: `{${g}}`, name: i ? `${FAMILY_NAME[f]} – Nhấn ${i}` : FAMILY_NAME[f], family: FAMILY_NAME[f], accent: i });
    });
  }
  return out;
})();

const BUILTIN_INDEX = new Map<string, { family: Family | "none" | "grid"; accent: number }>();
for (const f of Object.keys(FAMILY_IDS) as Family[]) FAMILY_IDS[f].forEach((g, i) => g && BUILTIN_INDEX.set(`{${g}}`, { family: f, accent: i }));
// Đặt SAU vòng họ kiểu: hai GUID này trùng mục “không nhấn” của Chủ đề 1/2 trong bảng họ, nhưng theo ECMA-376
// (presetTableStyles.xml) chúng là “Không kiểu, không lưới” / “Không kiểu, lưới bảng”: chỉ wholeTbl, không xen kẽ.
BUILTIN_INDEX.set(NO_STYLE_NO_GRID, { family: "none", accent: 0 });
BUILTIN_INDEX.set(NO_STYLE_TABLE_GRID, { family: "grid", accent: 0 });

export function isBuiltinTableStyle(id: string | undefined): boolean {
  return !!id && BUILTIN_INDEX.has(id.toUpperCase());
}

/** Định nghĩa của kiểu dựng sẵn (theo GUID), undefined nếu không phải kiểu dựng sẵn. */
export function builtinTableStyle(id: string | undefined): TableStyleDef | undefined {
  if (!id) return undefined;
  const key = id.toUpperCase();
  const b = BUILTIN_INDEX.get(key);
  if (!b) return undefined;
  const name = BUILTIN_TABLE_STYLES.find((s) => s.id === key)?.name ?? key;
  if (b.family === "none") return { id: key, name, parts: { wholeTbl: { text: DK } } };
  if (b.family === "grid") return { id: key, name, parts: { wholeTbl: { text: DK, borders: all(DK) } } };
  return { id: key, name, parts: familyParts(b.family, b.accent ? `accent${b.accent}` : "") };
}

/* ---------- Đọc ppt/tableStyles.xml ---------- */

function readStyleColor(holder: XEl | undefined): StyleColor | undefined {
  if (!holder) return undefined;
  for (const c of els(holder)) {
    const m: [string, number][] = els(c)
      .map((e) => [e.name.replace(/^a:/, ""), Number(attr(e, "val") ?? 0)] as [string, number])
      .filter(([n]) => ["tint", "shade", "lumMod", "lumOff", "alpha"].includes(n));
    const out = (o: StyleColor): StyleColor => (m.length ? { ...o, m } : o);
    if (c.name === "a:schemeClr") return out({ s: attr(c, "val") ?? "dk1" });
    if (c.name === "a:srgbClr") return out({ hex: (attr(c, "val") ?? "000000").toUpperCase() });
    if (c.name === "a:sysClr") return out({ hex: (attr(c, "lastClr") ?? "000000").toUpperCase() });
    if (c.name === "a:prstClr") return out({ hex: ({ black: "000000", white: "FFFFFF", red: "FF0000", blue: "0000FF", green: "00FF00" } as Record<string, string>)[attr(c, "val") ?? ""] ?? "000000" });
  }
  return undefined;
}

function readPart(el: XEl | undefined): TablePartStyle | undefined {
  if (!el) return undefined;
  const out: TablePartStyle = {};
  const tx = child(el, "a:tcTxStyle");
  if (tx) {
    const b = attr(tx, "b");
    if (b === "on") out.bold = true;
    else if (b === "off") out.bold = false;
    const i = attr(tx, "i");
    if (i === "on") out.italic = true;
    const color = readStyleColor(tx) ?? readStyleColor(child(tx, "a:fontRef"));
    if (color) out.text = color;
  }
  const tc = child(el, "a:tcStyle");
  if (tc) {
    const fillEl = child(tc, "a:fill");
    if (fillEl) {
      if (child(fillEl, "a:noFill")) out.fill = null;
      else {
        const c = readStyleColor(child(fillEl, "a:solidFill"));
        if (c) out.fill = c;
      }
    } else {
      const ref = child(tc, "a:fillRef");
      const c = readStyleColor(ref);
      if (c) out.fill = c;
    }
    const bdr = child(tc, "a:tcBdr");
    if (bdr) {
      const borders: TablePartStyle["borders"] = {};
      for (const side of ["left", "right", "top", "bottom", "insideH", "insideV"] as TableStyleSide[]) {
        const s = child(bdr, `a:${side}`);
        if (!s) continue;
        const ln = child(s, "a:ln");
        if (ln) {
          if (child(ln, "a:noFill")) borders[side] = null;
          else {
            const c = readStyleColor(child(ln, "a:solidFill"));
            if (c) borders[side] = { c, w: Number(attr(ln, "w") ?? 12700) };
          }
        } else {
          const c = readStyleColor(child(s, "a:lnRef"));
          if (c) borders[side] = { c, w: 12700 };
        }
      }
      if (Object.keys(borders).length) out.borders = borders;
    }
  }
  return out;
}

/** Đọc các kiểu bảng định nghĩa trong ppt/tableStyles.xml (khóa: GUID viết hoa có ngoặc nhọn). */
export function parseTableStyles(root: XEl | undefined): Map<string, TableStyleDef> {
  const out = new Map<string, TableStyleDef>();
  if (!root) return out;
  for (const st of els(root).filter((e) => e.name === "a:tblStyle")) {
    const id = (attr(st, "styleId") ?? "").toUpperCase();
    if (!id) continue;
    const parts: TableStyleDef["parts"] = {};
    for (const p of ["wholeTbl", "band1H", "band2H", "band1V", "band2V", "lastCol", "firstCol", "lastRow", "firstRow"] as TableStylePart[]) {
      const ps = readPart(child(st, `a:${p}`));
      if (ps) parts[p] = ps;
    }
    out.set(id, { id, name: attr(st, "styleName") ?? id, parts });
  }
  return out;
}

/* ---------- Tính màu ---------- */

const toLin = (v: number) => (v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4);
const toSrgb = (v: number) => (v <= 0.0031308 ? v * 12.92 : 1.055 * v ** (1 / 2.4) - 0.055);
const clamp = (v: number) => Math.min(1, Math.max(0, v));
const hex2 = (v: number) => Math.round(clamp(v) * 255).toString(16).padStart(2, "0").toUpperCase();

function rgbToHsl(r: number, g: number, b: number): [number, number, number] {
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  let h = 0;
  let s = 0;
  const l = (max + min) / 2;
  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
    h /= 6;
  }
  return [h, s, l];
}
function hslToRgb(h: number, s: number, l: number): [number, number, number] {
  if (!s) return [l, l, l];
  const hue = (p: number, q: number, t: number) => {
    if (t < 0) t += 1;
    if (t > 1) t -= 1;
    if (t < 1 / 6) return p + (q - p) * 6 * t;
    if (t < 1 / 2) return q;
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
    return p;
  };
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  return [hue(p, q, h + 1 / 3), hue(p, q, h), hue(p, q, h - 1 / 3)];
}

/** Tính màu hex của StyleColor theo bảng màu theme (dk1, lt1, accent1…; tx1/bg1 được quy đổi). */
export function resolveStyleColor(c: StyleColor | undefined, colors: Record<string, string>): string | undefined {
  if (!c) return undefined;
  const key = c.s ? (({ tx1: "dk1", tx2: "dk2", bg1: "lt1", bg2: "lt2" } as Record<string, string>)[c.s] ?? c.s) : undefined;
  const base = c.hex ?? (key ? colors[key] : undefined);
  if (!base || !/^[0-9A-Fa-f]{6}$/.test(base)) return undefined;
  let [r, g, b] = [0, 2, 4].map((i) => parseInt(base.slice(i, i + 2), 16) / 255);
  let lumMod = 1;
  let lumOff = 0;
  let alpha = 1;
  for (const [n, v] of c.m ?? []) {
    const f = v / 100000;
    if (n === "tint") [r, g, b] = [r, g, b].map((x) => toSrgb(toLin(x) * f + (1 - f)));
    else if (n === "shade") [r, g, b] = [r, g, b].map((x) => toSrgb(toLin(x) * f));
    else if (n === "lumMod") lumMod *= f;
    else if (n === "lumOff") lumOff += f;
    else if (n === "alpha") alpha = f;
  }
  if (lumMod !== 1 || lumOff) {
    const [h, s, l] = rgbToHsl(r, g, b);
    [r, g, b] = hslToRgb(h, s, clamp(l * lumMod + lumOff));
  }
  // Độ trong suốt: hiển thị trên nền trắng của slide.
  if (alpha < 1) [r, g, b] = [r, g, b].map((x) => x * alpha + (1 - alpha));
  return hex2(r) + hex2(g) + hex2(b);
}

export interface ResolvedCellStyle {
  fill?: string;
  color?: string;
  bold?: boolean;
  italic?: boolean;
  borders: Partial<Record<"l" | "r" | "t" | "b", { color: string; width: number }>>;
}

/** Kiểu hiển thị của ô (r, c) trong bảng R×C theo định nghĩa kiểu và các cờ tblPr. */
export function resolveTableCell(def: TableStyleDef, flags: TableStyleFlags, r: number, c: number, R: number, C: number, colors: Record<string, string>): ResolvedCellStyle {
  const out: ResolvedCellStyle = { borders: {} };
  const apply = (p: TablePartStyle | undefined, r0: number, r1: number, c0: number, c1: number) => {
    if (!p) return;
    if (p.fill === null) delete out.fill;
    else if (p.fill) out.fill = resolveStyleColor(p.fill, colors) ?? out.fill;
    if (p.text) out.color = resolveStyleColor(p.text, colors) ?? out.color;
    if (p.bold !== undefined) out.bold = p.bold;
    if (p.italic !== undefined) out.italic = p.italic;
    if (p.borders) {
      const sides: [keyof ResolvedCellStyle["borders"], TableStyleSide][] = [
        ["l", c === c0 ? "left" : "insideV"],
        ["r", c === c1 ? "right" : "insideV"],
        ["t", r === r0 ? "top" : "insideH"],
        ["b", r === r1 ? "bottom" : "insideH"],
      ];
      for (const [k, side] of sides) {
        if (!(side in p.borders)) continue;
        const b = p.borders[side];
        const color = b ? resolveStyleColor(b.c, colors) : undefined;
        if (b && color) out.borders[k] = { color, width: b.w };
        else delete out.borders[k];
      }
    }
  };
  const P = def.parts;
  apply(P.wholeTbl, 0, R - 1, 0, C - 1);
  const rowStart = flags.firstRow ? 1 : 0;
  const rowEnd = flags.lastRow ? R - 2 : R - 1;
  const colStart = flags.firstCol ? 1 : 0;
  const colEnd = flags.lastCol ? C - 2 : C - 1;
  if (flags.bandCol && c >= colStart && c <= colEnd) apply((c - colStart) % 2 === 0 ? P.band1V : P.band2V, 0, R - 1, c, c);
  if (flags.bandRow && r >= rowStart && r <= rowEnd) apply((r - rowStart) % 2 === 0 ? P.band1H : P.band2H, r, r, 0, C - 1);
  if (flags.lastCol && C > 1 && c === C - 1) apply(P.lastCol, 0, R - 1, c, c);
  if (flags.firstCol && c === 0) apply(P.firstCol, 0, R - 1, 0, 0);
  if (flags.lastRow && R > 1 && r === R - 1) apply(P.lastRow, r, r, 0, C - 1);
  if (flags.firstRow && r === 0) apply(P.firstRow, 0, 0, 0, C - 1);
  return out;
}
